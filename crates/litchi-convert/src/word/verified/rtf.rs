//! Source context for the RTF cases in word_contexts.py. The parser already
//! visits the original tokens, including fallback controls omitted from runs.
use super::Rendering;
use crate::report::Category;
use crate::word::rtf::coverage::{Destination as D, Frame, Story};
use litchi_rtf::read::SourceToken as Token;

#[derive(Default)]
pub(in crate::word) struct Rtf {
    paragraph_text: bool,
    after_page: bool,
    pub(super) assigned_list: bool,
    page: bool,
    pub(super) japanese: bool,
    mark_format: bool,
    pub(super) counter: bool,
    fonts: bool,
    pending_fallback: bool,
    body: bool,
}

impl Rendering {
    pub(in crate::word) fn start_rtf(&mut self, bytes: &[u8]) {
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
        let root = depth == 1;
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
        let v = arg.and_then(|s| s.parse::<i32>().ok());
        if scope.story == Story::Body && scope.dest == D::Text {
            match name {
                "par" => {
                    if !self.rtf.paragraph_text && self.rtf.mark_format {
                        self.uncertain.insert(Category::ParagraphFormatting);
                    }
                    self.rtf.paragraph_text = false;
                },
                "plain" => self.rtf.mark_format = false,
                "fs" | "b" | "i" | "ul" | "cf" | "v" => self.rtf.mark_format = true,
                _ => {},
            }
        }
        let verified = match (scope.story, scope.dest) {
            (Story::Body, D::Text) if scope.cell => {
                matches!(name, "intbl" | "cellx" | "cell" | "trowd")
            },
            (Story::Body, D::Text) => match name {
                "rtf" => root && arg == Some("1"),
                "ansi" | "nouicompat" => root && !self.rtf.body && arg.is_none(),
                "ansicpg" => root && !self.rtf.body && matches!(v, Some(1250..=1253)),
                "viewkind" => root && !self.rtf.body && v == Some(4),
                "deflang" => root && !self.rtf.body && matches!(v, Some(1..=32767)),
                "deff" => {
                    self.rtf.fonts = true;
                    root && !self.rtf.body && v.is_some()
                },
                // An explicit selection is inherited by formatting
                // groups and invalidated by a character reset.
                "f" => {
                    scope.selected_font = v.and_then(|n| n.try_into().ok());
                    scope.selected_font.is_some()
                },
                "plain" => {
                    scope.selected_font = None;
                    arg.is_none()
                },
                "ls" => {
                    self.rtf.assigned_list = true;
                    root && v.is_some_and(|x| x > 0)
                },
                "ilvl" => root && v == Some(0),
                "fs" => matches!(v, Some(16..=48)),
                "cf" => matches!(v, Some(0..=255)),
                "lang" => matches!(v, Some(1..=32767)),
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
                "revauth" | "revauthdel" | "revdttm" | "revdttmdel" => depth == 2 && !self.binary,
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
            (Story::Body, D::Generator) => depth == 2 && name == "generator" && !self.rtf.body,
            (Story::Body, D::Picture) => match name {
                "pict" | "pngblip" => arg.is_none(),
                "picw" | "pich" | "picwgoal" | "pichgoal" => v.is_some_and(|x| x > 0),
                _ => false,
            },
            (Story::Body, D::Field | D::Instruction | D::Result) => {
                matches!(name, "field" | "fldinst" | "fldrslt") && arg.is_none()
            },
            (Story::Body, D::Bookmark) => matches!(name, "bkmkstart" | "bkmkend") && arg.is_none(),
            (Story::Body, D::Authors) => name == "revtbl" && !self.rtf.body,
            _ => false,
        };
        if !verified {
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
        if source
            .pictures()
            .iter()
            .any(|pic| pic.goal_width.is_none() || pic.goal_height.is_none())
        {
            self.uncertain.insert(Category::Images);
        }
        // A run can inherit the default face even if the direct run
        // properties omit it after computing differences from defaults.
        if source.fonts().iter().any(|f| {
            !(super::face(f.name(), self.binary)
                || (self.rtf.japanese && f.name() == "Arial Unicode MS"))
        }) {
            self.uncertain.insert(Category::Fonts);
        }
    }

    fn visible(&mut self, scope: &Frame) {
        self.rtf.body = true;
        self.rtf.after_page = false;
        self.rtf.paragraph_text = true;
        if self.rtf.fonts && scope.selected_font.is_none() {
            self.uncertain.insert(Category::Fonts);
        }
    }
}
