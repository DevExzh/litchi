//! Source context for the RTF cases in word_contexts.py. The parser already
//! visits the original tokens, including fallback controls omitted from runs.
use super::Rendering;
use crate::report::Category;
use crate::word::rtf::coverage::{Destination as D, Frame, Story, paragraph_control};
use litchi_rtf::read::SourceToken as Token;

// SourceToken delimits the integer from the following text. In particular,
// a period after a size or a plus after a toggle starts ordinary RTF text.
// Reject non-decimal spellings, oversized digit sequences and values that
// only fit after the native importer's overflow repair.
fn parameter(argument: &str) -> Option<i32> {
    let digits = argument.strip_prefix('-').unwrap_or(argument);
    if !(1..=10).contains(&digits.len()) || !digits.bytes().all(|b| b.is_ascii_digit()) {
        return None;
    }
    argument.parse().ok()
}

// Paragraph marks do not necessarily have a run in the native projection.
// Keep their source character state on the same stack as RTF groups.
#[derive(Clone, Copy, Default, PartialEq, Eq)]
pub(in crate::word) struct Mark {
    font: Option<u16>,
    size: Option<i32>,
    language: Option<i32>,
    color: Option<i32>,
    bold: bool,
    italic: bool,
    underline: bool,
    hidden: bool,
}

impl Mark {
    fn apply(&mut self, name: &str, value: Option<i32>) {
        match name {
            "plain" => *self = Self::default(),
            "f" => self.font = value.and_then(|n| n.try_into().ok()),
            "fs" => self.size = value.filter(|&v| v != 24),
            "lang" => self.language = value,
            "cf" => self.color = value,
            "b" => self.bold = value != Some(0),
            "i" => self.italic = value != Some(0),
            "ul" => self.underline = value != Some(0),
            "ulnone" => self.underline = false,
            "v" => self.hidden = value != Some(0),
            _ => {},
        }
    }

    fn ordinary(self) -> bool {
        let emphasis = u8::from(self.bold)
            + u8::from(self.italic)
            + u8::from(self.underline)
            + u8::from(self.color.is_some());
        !self.hidden
            && (emphasis == 0
                || (emphasis == 1
                    && self.font.is_none()
                    && self.size.is_none()
                    && self.language.is_none()))
    }
}

#[derive(Default)]
pub(in crate::word) struct Rtf {
    pub(super) active: bool,
    after_page: bool,
    pub(super) assigned_list: bool,
    page: bool,
    pub(super) japanese: bool,
    pub(super) counter: bool,
    fonts: bool,
    selected: bool,
    default_language: Option<u16>,
    pending_fallback: bool,
    last_text: Mark,
    marks: Vec<Mark>,
    source_gutter: u32,
    body: bool,
}

impl Rendering {
    pub(in crate::word) fn start_rtf(&mut self, bytes: &[u8]) {
        self.rtf.active = true;
        // Standalone counters have no switches, formatting, metadata,
        // surrounding text or stale results.
        self.rtf.counter = matches!(
            bytes,
            br"{\rtf1\ansi {\field{\*\fldinst PAGE}{\fldrslt 1}}}"
                | br"{\rtf1\ansi {\field{\*\fldinst NUMPAGES}{\fldrslt 1}}}"
        );
    }

    pub(in crate::word) fn rtf_token(&mut self, token: Token<'_>, scope: &mut Frame, depth: usize) {
        if !self.enabled {
            return;
        }
        let fallback = std::mem::take(&mut self.rtf.pending_fallback);
        // Only a literal fallback is unambiguous across the readers.
        // Escapes and prematurely terminated windows are not verified.
        if fallback && !matches!(token, Token::Text) {
            self.uncertain.insert(Category::CharacterFormatting);
        }
        let (name, arg) = match token {
            Token::Word { name, argument } => (name, argument),
            Token::Symbol(b'*') => return,
            Token::Text | Token::Symbol(_) => {
                if scope.story == Story::Body && scope.dest == D::Text {
                    self.visible(scope);
                }
                return;
            },
            Token::GroupStart | Token::GroupEnd => return,
        };
        self.explicit_kerning |= name == "kerning";
        if name == "uc" {
            scope.no_fallback = arg == Some("0");
        }
        if name == "u" {
            self.rtf.pending_fallback = !scope.no_fallback;
        }
        if name == "fonttbl" {
            self.rtf.fonts = true;
        }
        let v = arg.and_then(parameter);
        let root = depth == 1;
        if self.capture_source && root {
            match name {
                "sectd" => self.rtf.source_gutter = 0,
                "gutter" => {
                    self.rtf.source_gutter =
                        v.and_then(|n| u32::try_from(n).ok()).unwrap_or_default()
                },
                _ => {},
            }
        }
        if (scope.inserted || scope.deleted)
            && !matches!(
                name,
                "deleted" | "revised" | "revauth" | "revauthdel" | "revdttm" | "revdttmdel"
            )
        {
            self.uncertain.insert(Category::TrackedChanges);
        }
        if name == "page" {
            if self.rtf.page || !self.rtf.body || self.binary {
                self.uncertain.insert(Category::ParagraphFormatting);
            }
            self.rtf.page = true;
            self.rtf.after_page = true;
        }
        if scope.story == Story::Body && scope.dest == D::Text {
            if name == "par" {
                self.rtf_mark(scope);
                self.rtf.last_text = Mark::default();
                scope.content = false;
            } else if matches!(name, "row" | "cell" | "nestrow" | "nestcell") {
                self.rtf.last_text = Mark::default();
                scope.content = false;
            } else if name == "pard" || paragraph_control(name) {
                if scope.content {
                    self.uncertain.insert(Category::ParagraphFormatting);
                }
                scope.paragraph_controls = name != "pard";
                if name == "pard" {
                    scope.list = false;
                }
                if name == "ls" {
                    scope.list = true;
                }
            }
            // An explicit fs24 compares equal to the ordinary mark, but
            // is significant for Asian text. Frame copies restore the
            // declaration on group exit. A plain reset removes it.
            if self.capture_source {
                match name {
                    "fs" => scope.explicit_size = v.is_some(),
                    "plain" => scope.explicit_size = false,
                    _ => {},
                }
            }
            scope.mark.apply(name, v);
            if scope.cell && (scope.paragraph_controls || scope.mark != Mark::default()) {
                self.uncertain.insert(Category::Tables);
            }
        }
        let verified = match (scope.story, scope.dest) {
            (Story::Body, D::Text) if scope.cell => match name {
                "cellx" => matches!(v, Some(1..=31_680)),
                "intbl" => matches!(arg, None | Some("1")),
                "cell" | "trowd" => arg.is_none(),
                _ => false,
            },
            (Story::Body, D::Text) => match name {
                "rtf" => root && arg == Some("1"),
                "ansi" | "nouicompat" => root && !self.rtf.body && arg.is_none(),
                "ansicpg" => root && !self.rtf.body && matches!(v, Some(1250..=1253)),
                "viewkind" => root && !self.rtf.body && v == Some(4),
                "deflang" => {
                    self.rtf.default_language = v.and_then(|id| u16::try_from(id).ok());
                    root && !self.rtf.body
                        && self
                            .rtf
                            .default_language
                            .and_then(litchi_docx::compose::language_tag)
                            .is_some()
                },
                "deff" => {
                    self.rtf.fonts = true;
                    root && !self.rtf.body && matches!(v, Some(0..=32767))
                },
                // An explicit selection is inherited by formatting
                // groups and invalidated by a character reset.
                "f" => matches!(v, Some(0..=32767)),
                "plain" => arg.is_none(),
                "ls" => {
                    self.rtf.assigned_list = true;
                    root && v.is_some_and(|x| x > 0)
                },
                "ilvl" => root && v == Some(0),
                "fs" => matches!(v, Some(16..=48)),
                "cf" => matches!(v, Some(0..=255)),
                // Resolve primary IDs just like the run and mark readers.
                "lang" => v.and_then(|id| u16::try_from(id).ok()).is_some_and(|id| {
                    let language =
                        crate::word::rtf::format::language(id, self.rtf.default_language);
                    litchi_docx::compose::language_tag(language).is_some()
                }),
                "b" | "i" | "ul" => matches!(arg, None | Some("0" | "1")),
                "ulnone" => arg.is_none(),
                "uc" => matches!(arg, Some("0" | "1")),
                "emspace" | "enspace" | "qmspace" | "u" | "emdash" | "endash" | "lquote"
                | "rquote" | "ldblquote" | "rdblquote" | "bullet" | "tab" | "line" => {
                    self.visible(scope);
                    if name == "u" {
                        matches!(v, Some(-32768..=65535))
                    } else {
                        arg.is_none()
                    }
                },
                // No paragraph-affecting controls in child groups, even
                // if the surrounding paragraph ends after the group.
                "par" | "pard" | "ql" | "qr" | "qc" | "qj" | "ltrpar" | "page" | "row" => {
                    root && arg.is_none()
                },
                "li" | "ri" | "sb" | "sa" => root && matches!(v, Some(0..=2880)),
                "fi" => root && matches!(v, Some(-1440..=1440)),
                "sl" => root && matches!(v, Some(200..=720 | -720..=-200)),
                "slmult" => root && matches!(arg, Some("0" | "1")),
                "tx" => root && matches!(v, Some(240..=7200)),
                "sectd" => root && !self.rtf.body && arg.is_none(),
                "paperw" => root && !self.rtf.body && matches!(v, Some(11906 | 11907 | 12240)),
                "paperh" => root && !self.rtf.body && matches!(v, Some(15840 | 16838..=16840)),
                "margl" | "margr" | "margt" | "margb" => {
                    root && !self.rtf.body && matches!(v, Some(720..=2160))
                },
                "gutter" => root && !self.rtf.body && matches!(v, Some(0..=720)),
                "column" | "cols" => {
                    root && !self.binary
                        && ((name == "column" && arg.is_none()) || (name == "cols" && v == Some(2)))
                },
                "deleted" | "revised" => depth == 2 && !self.binary && arg.is_none(),
                "revauth" | "revauthdel" => {
                    depth == 2 && !self.binary && matches!(v, Some(0..=32767))
                },
                "revdttm" | "revdttmdel" => depth == 2 && !self.binary && v.is_some(),
                "cbpat" => root && v == Some(0),
                _ => false,
            },
            (Story::Body, D::Fonts) if !self.rtf.body => match name {
                "fonttbl" | "fnil" | "fswiss" | "fmodern" | "froman" => arg.is_none(),
                "f" => matches!(v, Some(0..=32767)),
                "fcharset" => v == Some(0) || (v == Some(128) && !self.binary),
                _ => false,
            },
            (Story::Body, D::Colors) if !self.rtf.body => match name {
                "colortbl" => arg.is_none(),
                "red" | "green" | "blue" => matches!(v, Some(0..=255)),
                _ => false,
            },
            // Only single-level, left-aligned lists with no overrides
            // to the start value. Validate the resolved label as well.
            (Story::Body, D::Overrides | D::Override) if !self.rtf.body => match name {
                "listoverridetable" | "listoverride" => arg.is_none(),
                "listoverridecount" => v == Some(0),
                "listid" | "ls" => v.is_some(),
                _ => false,
            },
            (Story::Body, D::Lists | D::List | D::Level | D::LevelText) if !self.rtf.body => {
                match name {
                    "listtable" | "list" | "listlevel" | "leveltext" | "levelnumbers"
                    | "listname" | "listsimple" => arg.is_none(),
                    "listtemplateid" | "listid" => v.is_some(),
                    "levelnfc" => v == Some(0) || (!self.binary && v == Some(23)),
                    "leveljc" | "levelfollow" => v == Some(0),
                    "levelstartat" => v == Some(1),
                    "li" => matches!(v, Some(360 | 720)),
                    "fi" => matches!(v, Some(-360 | -720)),
                    _ => false,
                }
            },
            (Story::Body, D::Generator) => {
                depth == 2 && name == "generator" && !self.rtf.body && arg.is_none()
            },
            (Story::Body, D::Picture) => match name {
                "pict" | "pngblip" => arg.is_none(),
                "picw" | "pich" | "picwgoal" | "pichgoal" => v.is_some_and(|x| x > 0),
                _ => false,
            },
            (Story::Body, D::Field | D::Instruction | D::Result) => {
                matches!(name, "field" | "fldinst" | "fldrslt") && arg.is_none()
            },
            (Story::Body, D::Bookmark) => matches!(name, "bkmkstart" | "bkmkend") && arg.is_none(),
            (Story::Body, D::Authors) => name == "revtbl" && !self.rtf.body && arg.is_none(),
            _ => false,
        };
        if !verified || (arg.is_some() && v.is_none()) {
            let feature = match scope.story {
                Story::Header | Story::Footer => Category::HeadersFooters,
                Story::Note => Category::FootnotesEndnotes,
                Story::Comment => Category::Comments,
                Story::Body => match scope.dest {
                    D::Picture => Category::Images,
                    D::Lists | D::List | D::Level | D::LevelText | D::Overrides | D::Override => {
                        Category::Numbering
                    },
                    D::Fonts | D::FontDetail => Category::Fonts,
                    D::Colors => Category::CharacterFormatting,
                    D::Styles | D::LatentStyles | D::LatentException => Category::Styles,
                    D::Field | D::Instruction | D::Result => Category::Fields,
                    _ if scope.cell => Category::Tables,
                    _ if matches!(
                        name,
                        "v" | "u"
                            | "uc"
                            | "ulc"
                            | "b"
                            | "i"
                            | "fs"
                            | "cf"
                            | "lang"
                            | "deflang"
                            | "super"
                            | "sub"
                    ) =>
                    {
                        Category::CharacterFormatting
                    },
                    _ if matches!(name, "f" | "deff") => Category::Fonts,
                    _ => Category::ParagraphFormatting,
                },
            };
            self.uncertain.insert(feature);
        }
    }

    pub(in crate::word) fn resources(&mut self, source: &litchi_rtf::Package) {
        if !self.enabled {
            return;
        }
        if self.rtf.after_page {
            self.uncertain.insert(Category::ParagraphFormatting);
        }
        self.rtf.japanese = !self.binary
            && source.fonts().iter().any(|f| {
                f.name() == "Arial Unicode MS" && f.charset().is_some_and(|v| v.id() == 128)
            });
        self.defaults.implicit_asian_size &= self.rtf.japanese;
        if source
            .pictures()
            .iter()
            .any(|pic| pic.goal_width.is_none() || pic.goal_height.is_none())
        {
            self.uncertain.insert(Category::Images);
        }
        // A failed lookup must not look like an ordinary default face or
        // an automatic color after lowering the source run.
        let raw = source.raw();
        // Keep empty entries in the native palette. Readers disagree on
        // indexing additional automatic entries, so a resolved RGB value
        // alone cannot establish the meaning of a later reference.
        let colors = raw.color_table();
        self.defaults.unterminated_color = colors.has_unterminated_entry();
        if (1..colors.colors().len()).any(|i| colors.is_automatic(i as u16)) {
            self.uncertain.insert(Category::CharacterFormatting);
        }
        for block in raw.blocks() {
            let f = &block.formatting;
            if self.rtf.selected && raw.font_table().get(f.font_ref).is_none() {
                self.uncertain.insert(Category::Fonts);
            }
            if f.color_ref != 0 && raw.color_table().get(f.color_ref).is_none() {
                self.uncertain.insert(Category::CharacterFormatting);
            }
        }
        // A run can inherit the default face even if the direct run
        // properties omit it after computing differences from defaults.
        if source.fonts().iter().any(|f| {
            !(super::face(f.name()) || (self.rtf.japanese && f.name() == "Arial Unicode MS"))
        }) {
            self.uncertain.insert(Category::Fonts);
        }
    }

    pub(in crate::word) fn rtf_mark(&mut self, scope: &Frame) {
        if !self.enabled {
            return;
        }
        // The pre-write limit bounds an eligible document to 1024 blocks.
        if self.capture_source {
            self.defaults.implicit_asian_size |= scope.mark.font.is_some() && !scope.explicit_size;
        }
        if (self.capture_source || !self.binary) && self.rtf.marks.len() <= 1024 {
            self.rtf.marks.push(scope.mark);
        }
        if !scope.mark.ordinary()
            || (scope.mark != Mark::default()
                && (!scope.content || self.rtf.last_text != scope.mark))
        {
            self.uncertain.insert(Category::ParagraphFormatting);
        }
        if scope.list && scope.mark != Mark::default() {
            self.uncertain.insert(Category::Numbering);
        }
    }

    fn visible(&mut self, scope: &Frame) {
        if self.capture_source && !scope.explicit_size {
            self.defaults.implicit_asian_size = true;
        }
        self.rtf.selected |= scope.mark.font.is_some();
        self.rtf.last_text = scope.mark;
        if scope.mark != Mark::default() {
            if scope.cell {
                self.uncertain.insert(Category::Tables);
            }
            if scope.list {
                self.uncertain.insert(Category::Numbering);
            }
        }
        self.rtf.body = true;
        self.rtf.after_page = false;
        if self.rtf.fonts && scope.mark.font.is_none() {
            self.uncertain.insert(Category::Fonts);
        }
    }
}

impl Rendering {
    /// Retain explicit colours on DOCX paragraph marks. A final text run
    /// can belong to a nested group whose colour ends before the mark.
    /// Only map marks when the body and source paragraphs align exactly.
    pub(in crate::word) fn apply_mark_colors(
        &self,
        doc: &mut super::Document,
        raw: &litchi_rtf::raw::Tree<'_>,
    ) {
        use crate::word::model::Block;
        let marks = &self.rtf.marks;
        if marks.len() != doc.body.len()
            || marks.len() > 1024
            || doc.body.iter().any(|b| !matches!(b, Block::Paragraph(_)))
        {
            return;
        }
        let table = raw.color_table();
        for (block, mark) in doc.body.iter_mut().zip(marks) {
            if let Block::Paragraph(p) = block
                && let Some(index) = mark.color.and_then(|n| u16::try_from(n).ok())
                && !table.is_automatic(index)
                && let Some(c) = table.get(index)
            {
                p.mark.color = Some(Some(litchi_core::RGBColor::new(c.red, c.green, c.blue)));
            }
        }
    }

    /// Recover the source mark before the target writer's paragraph
    /// conventions can alter it. A section reset clears the active gutter.
    pub(in crate::word) fn resolve_source(
        &self,
        doc: &mut super::Document,
        raw: &litchi_rtf::raw::Tree<'_>,
        rec: &mut crate::report::Recorder<'_>,
    ) -> crate::Result<()> {
        use crate::report::{Location, Reason};
        use crate::word::model::{Block, Underline};
        if let [section] = doc.sections.as_mut_slice() {
            section.props.gutter = self.rtf.source_gutter;
        }
        let mut marks = self.rtf.marks.iter();
        for block in &mut doc.body {
            let Block::Paragraph(p) = block else { continue };
            let Some(mark) = marks.next() else {
                return rec.degraded(
                    Category::ParagraphFormatting,
                    Location::Document,
                    Reason::UnverifiedRendering,
                );
            };
            let r = &mut p.mark;
            r.size = Some(mark.size.unwrap_or(24) as u16);
            r.bold = Some(mark.bold);
            r.italic = Some(mark.italic);
            r.underline = Some(if mark.underline {
                Underline::Single
            } else {
                Underline::None
            });
            r.hidden = Some(mark.hidden);
            if let Some(font) = mark.font.and_then(|id| raw.font_table().get(id)) {
                r.fonts.ascii = Some(font.name.to_string());
                r.fonts.high_ansi = r.fonts.ascii.clone();
            }
            if let Some(lang) = mark.language {
                r.language.latin = Some(super::super::rtf::format::language(
                    lang as u16,
                    doc.defaults.run.language.latin,
                ));
            }
            let table = raw.color_table();
            r.color = Some(mark.color.and_then(|idx| {
                let idx = u16::try_from(idx).ok()?;
                let c = table.get(idx)?;
                (!table.is_automatic(idx))
                    .then(|| litchi_core::RGBColor::new(c.red, c.green, c.blue))
            }));
        }
        if marks.next().is_some() {
            rec.degraded(
                Category::ParagraphFormatting,
                Location::Document,
                Reason::UnverifiedRendering,
            )?;
        }
        Ok(())
    }
}

#[cfg(test)]
mod tests {
    use super::parameter;

    #[test]
    fn parameters_are_bounded_decimal_integers() {
        for (arg, value) in [
            ("00", 0),
            ("-180", -180),
            ("2147483647", i32::MAX),
            ("-2147483648", i32::MIN),
        ] {
            assert_eq!(parameter(arg), Some(value));
        }
        for arg in [
            "",
            "-",
            "+1",
            " 1",
            "1 ",
            "1e2",
            "1.",
            ".5",
            "1pt",
            "1%",
            "NaN",
            "inf",
            "--1",
            "00000000001",
            "2147483648",
            "-2147483649",
            "１",
        ] {
            assert_eq!(parameter(arg), None, "{arg}");
        }
    }
}
