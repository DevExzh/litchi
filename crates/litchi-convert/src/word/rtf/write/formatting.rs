//! Character and paragraph formatting as RTF controls.

use super::super::decoration::{Pattern, pattern};
use super::super::format::PAGE_NUMBERS;
use super::{Writer, background, packed_date};
use crate::error::Result;
use crate::report::Category;
use crate::word::highlight;
use crate::word::model::*;
use litchi_core::RGBColor;

impl Writer<'_, '_, '_> {
    pub(super) fn run_props(&mut self, p: &RunProps) -> Result<()> {
        self.run_controls(p);
        self.flush()
    }

    pub(super) fn para_props(&mut self, p: &ParaProps) -> Result<()> {
        self.para_controls(p);
        self.flush()
    }

    /// The page layout of a section.
    pub(super) fn section_props(&mut self, p: &SectionProps) -> Result<()> {
        self.section_controls(p);
        self.flush()
    }

    /// The properties that act on right-to-left and complex text. RTF gives
    /// them before the direction of the run itself.
    fn complex_script(&mut self, p: &RunProps) {
        if p.right_to_left == Some(true) {
            // The run's own controls are those of its script.
            for (name, own, complex) in [
                ("complex script bold", p.bold, p.bold_cs),
                ("complex script italic", p.italic, p.italic_cs),
            ] {
                if complex.is_some_and(|complex| complex != own.unwrap_or(false)) {
                    self.lost.note(Category::CharacterFormatting, name);
                }
            }
            if p.size_cs.is_some_and(|size| Some(size) != p.size) {
                self.lost
                    .note(Category::CharacterFormatting, "complex script size");
            }
            self.put("\\rtlch");
            return;
        }
        let font = p
            .fonts
            .complex_script
            .as_ref()
            .and_then(|name| self.res.fonts.get(name).copied());
        let forced = p.complex_script == Some(true);
        if font.is_some()
            || p.size_cs.is_some()
            || p.bold_cs == Some(true)
            || p.italic_cs == Some(true)
            || p.language.bidi.is_some()
        {
            self.put("\\rtlch\\fcs1");
            if let Some(font) = font {
                self.number("\\af", font);
            }
            if let Some(size) = p.size_cs {
                self.number("\\afs", size.max(1));
            }
            for (key, on) in [("\\ab", p.bold_cs), ("\\ai", p.italic_cs)] {
                if let Some(on) = on {
                    self.number(key, on);
                }
            }
            if let Some(language) = p.language.bidi {
                self.number("\\alang", language);
            }
            self.number("\\ltrch\\fcs", u8::from(forced));
        } else if forced {
            self.put("\\fcs1");
        } else if p.right_to_left == Some(false) {
            self.put("\\ltrch");
        }
    }

    /// The fonts of Latin and East Asian text, the font of ASCII last.
    fn fonts(&mut self, p: &RunProps) {
        let id = |name: &Option<String>| {
            name.as_ref()
                .and_then(|name| self.res.fonts.get(name).copied())
        };
        let (ascii, high) = (id(&p.fonts.ascii), id(&p.fonts.high_ansi));
        let main = ascii.or(high);
        let east = id(&p.fonts.east_asia);
        let high = high.filter(|high| Some(*high) != main);
        let split = east.is_some() || high.is_some();
        if let Some(font) = east {
            self.number("\\dbch\\af", font);
        }
        if let Some(font) = high {
            self.number("\\hich\\af", font);
        }
        if split {
            self.put("\\loch");
        }
        if let Some(font) = main {
            self.number("\\f", font);
        }
    }

    fn run_controls(&mut self, p: &RunProps) {
        let category = Category::CharacterFormatting;
        self.complex_script(p);
        for (key, v) in [
            ("\\b", p.bold),
            ("\\i", p.italic),
            ("\\strike", p.strike),
            ("\\striked", p.double_strike),
            ("\\caps", p.caps),
            ("\\scaps", p.small_caps),
            ("\\v", p.hidden),
            ("\\outl", p.outline),
            ("\\shad", p.shadow),
            ("\\embo", p.emboss),
            ("\\impr", p.imprint),
            ("\\noproof", p.no_proof),
        ] {
            if let Some(v) = v {
                self.number(key, v);
            }
        }
        if let Some(style) = p.style {
            self.number("\\cs", style + 1);
        }
        self.fonts(p);
        if let Some(size) = p.size {
            if size == 0 {
                self.lost.note(category, "font size");
            }
            self.number("\\fs", size.max(1));
        }
        if let Some(v) = p.color {
            self.number("\\cf", v.map_or(0, |c| self.res.color_id(c)));
        }
        if let Some(c) = p.underline_color {
            self.number("\\ulc", self.res.color_id(c));
        }
        if let Some(shading) = p.shading {
            let controls = ["\\chcbpat", "\\chcfpat", "\\chshdng", "\\chbg"];
            self.shading(category, "text shading pattern", controls, shading);
        }
        if let Some(border) = p.border {
            self.put("\\chbrdr");
            self.border(category, "text border width", border);
        }
        if let Some(emphasis) = p.emphasis {
            self.put(match emphasis {
                Emphasis::None => "\\accnone",
                Emphasis::Dot => "\\accdot",
                Emphasis::Comma => "\\acccomma",
                Emphasis::Circle => "\\acccircle",
                Emphasis::UnderDot => "\\accunderdot",
            });
        }
        if let Some(c) = p.highlight {
            self.number(
                "\\highlight",
                highlight::color(c).map_or(0, |c| self.res.color_id(c)),
            );
        }
        if let Some(v) = p.underline {
            self.put(match v {
                Underline::None => "\\ulnone",
                Underline::Single => "\\ul",
                Underline::Words => "\\ulw",
                Underline::Double => "\\uldb",
                Underline::Dotted => "\\uld",
                Underline::Thick => "\\ulth",
                Underline::Dash => "\\uldash",
                Underline::DotDash => "\\uldashd",
                Underline::DotDotDash => "\\uldashdd",
                Underline::Wave => "\\ulwave",
                Underline::DottedHeavy => "\\ulthd",
                Underline::DashedHeavy => "\\ulthdash",
                Underline::DashDotHeavy => "\\ulthdashd",
                Underline::DashDotDotHeavy => "\\ulthdashdd",
                Underline::WavyHeavy => "\\ulhwave",
                Underline::DashLong => "\\ulldash",
                Underline::WavyDouble => "\\ululdbwave",
                Underline::DashLongHeavy => "\\ulthldash",
            });
        }
        if let Some(v) = p.vertical {
            self.put(match v {
                VerticalAlign::Baseline => "\\nosupersub",
                VerticalAlign::Superscript => "\\super",
                VerticalAlign::Subscript => "\\sub",
            });
        }
        if let Some(v) = p.position {
            if v < 0 {
                self.number("\\dn", v.unsigned_abs());
            } else {
                self.number("\\up", v);
            }
        }
        if let Some(v) = p.spacing {
            self.number("\\expndtw", v);
        }
        if let Some(v) = p.kerning {
            self.number("\\kerning", v);
        }
        if let Some(v) = p.scale {
            self.number("\\charscalex", v);
        }
        if let Some(v) = p.language.latin {
            self.number("\\lang", v);
        }
        if let Some(v) = p.language.east_asia {
            self.number("\\langfe", v);
        }
        if let Some(r) = &p.revision {
            self.put(match r.kind {
                RevisionKind::Inserted => "\\revised",
                RevisionKind::Deleted => "\\deleted",
            });
            let author = self.res.authors.get(&r.author).copied().unwrap_or(0);
            let (author_key, date_key) = match r.kind {
                RevisionKind::Inserted => ("\\revauth", "\\revdttm"),
                RevisionKind::Deleted => ("\\revauthdel", "\\revdttmdel"),
            };
            self.number(author_key, author);
            if let Some(d) = r.date {
                self.number(date_key, packed_date(d));
            }
        }
        self.lost.note_all(
            category,
            &[
                (p.special_vanish == Some(true), "special hidden text"),
                (
                    p.fonts.hint.is_some_and(|hint| hint != FontHint::Default),
                    "font hint",
                ),
            ],
        );
    }

    /// Shading by the controls of its background, its foreground, the amount
    /// of foreground and the start of a line pattern.
    pub(super) fn shading(
        &mut self,
        category: Category,
        lost: &'static str,
        [fill, color, amount, lines]: [&str; 4],
        shading: Shading,
    ) {
        let id = |color: Option<RGBColor>| color.map_or(0, |color| self.res.color_id(color));
        let (back, front) = (id(shading.fill), id(shading.color));
        match pattern(shading.pattern) {
            Pattern::Clear => {
                let back = id(background(shading));
                // RTF cannot keep a fill that is switched off.
                if shading.pattern == ShadingPattern::NIL {
                    self.lost.note(category, lost);
                }
                self.number(fill, back);
                return;
            },
            Pattern::Amount(value) => self.number(amount, value),
            Pattern::Lines(name) => {
                self.put(lines);
                // The control for cells shortens this one name.
                self.put(if (lines, name) == ("\\clbg", "dkhoriz") {
                    "dkhor"
                } else {
                    name
                });
            },
        }
        if shading.color.is_some() {
            self.number(color, front);
        }
        if shading.fill.is_some() {
            self.number(fill, back);
        }
    }

    fn para_controls(&mut self, p: &ParaProps) {
        let category = Category::ParagraphFormatting;
        if let Some(v) = p.style {
            self.number("\\s", v + 1);
        }
        if let Some(v) = p.alignment {
            let align = match v {
                Alignment::Left => "\\ql",
                Alignment::Right => "\\qr",
                Alignment::Center => "\\qc",
                Alignment::Justify => "\\qj",
                _ => {
                    self.lost.note(category, "alignment");
                    "\\qj"
                },
            };
            self.put(align);
        }
        self.put_numbers(&[
            ("\\li", p.indent_left),
            ("\\ri", p.indent_right),
            ("\\fi", p.indent_first_line),
            ("\\sb", p.space_before.map(i32::from)),
            ("\\sa", p.space_after.map(i32::from)),
            ("\\culi", p.indent_left_chars),
            ("\\curi", p.indent_right_chars),
            ("\\cufi", p.indent_first_line_chars),
            ("\\lisb", p.space_before_lines.map(i32::from)),
            ("\\lisa", p.space_after_lines.map(i32::from)),
            ("\\sbauto", p.space_before_auto.map(i32::from)),
            ("\\saauto", p.space_after_auto.map(i32::from)),
        ]);
        for (key, v) in [
            ("\\keep", p.keep_lines),
            ("\\keepn", p.keep_next),
            ("\\pagebb", p.page_break_before),
            ("\\noline", p.suppress_line_numbers),
            ("\\contextualspace", p.contextual_spacing),
            ("\\indmirror", p.mirror_indents),
            ("\\hyphpar0", p.suppress_auto_hyphens),
            ("\\aspalpha", p.auto_space_east_asian_latin),
            ("\\aspnum", p.auto_space_east_asian_numbers),
        ] {
            if let Some(true) = v {
                self.put(key);
            }
        }
        if let Some(v) = p.widow_control {
            self.put(if v { "\\widctlpar" } else { "\\nowidctlpar" });
        }
        if let Some(v) = p.outline_level {
            self.number("\\outlinelevel", v);
        }
        if let Some(v) = p.bidi {
            self.put(if v { "\\rtlpar" } else { "\\ltrpar" });
        }
        if let Some(n) = p.numbering {
            self.number("\\ls", n.instance.map_or(0, |v| v + 1));
            self.number("\\ilvl", n.level);
        }
        if let Some(v) = p.line_spacing {
            let (n, m) = match v {
                LineSpacing::Auto(v) => (i32::from(v), 1),
                LineSpacing::AtLeast(v) => (i32::from(v), 0),
                LineSpacing::Exact(v) => (-i32::from(v), 0),
            };
            self.number("\\sl", n);
            self.number("\\slmult", m);
        }
        for t in &p.tabs {
            self.put(match t.alignment {
                TabAlignment::Right => "\\tqr",
                TabAlignment::Center => "\\tqc",
                TabAlignment::Decimal => "\\tqdec",
                TabAlignment::Bar => "\\tb",
                TabAlignment::Left => "",
                TabAlignment::Clear => {
                    self.lost.note(category, "removed tab stops");
                    continue;
                },
            });
            self.put(match t.leader {
                TabLeader::None => "",
                TabLeader::Dot => "\\tldot",
                TabLeader::MiddleDot => "\\tlmdot",
                TabLeader::Hyphen => "\\tlhyph",
                TabLeader::Underscore => "\\tlul",
                TabLeader::Heavy => "\\tlth",
            });
            self.number("\\tx", t.position);
        }
        if let Some(shading) = p.shading {
            let controls = ["\\cbpat", "\\cfpat", "\\shading", "\\bg"];
            self.shading(category, "paragraph shading pattern", controls, shading);
        }
        self.borders(
            category,
            "paragraph border width",
            &[
                ("\\brdrt", p.borders.top),
                ("\\brdrl", p.borders.left),
                ("\\brdrb", p.borders.bottom),
                ("\\brdrr", p.borders.right),
                ("\\brdrbtw", p.borders.between),
                ("\\brdrbar", p.borders.bar),
            ],
        );
        // One control holds one of three wrapping rules.
        let mut wrapping = [
            (p.kinsoku, "\\nocwrap", "line breaking rules"),
            (p.word_wrap, "\\nowwrap", "word wrap"),
            (
                p.overflow_punctuation,
                "\\nooverflow",
                "hanging punctuation",
            ),
        ]
        .into_iter()
        .filter(|(on, ..)| *on == Some(false));
        if let Some((_, control, _)) = wrapping.next() {
            self.put(control);
        }
        for (_, _, name) in wrapping {
            self.lost.note(category, name);
        }
        self.lost.note_all(
            category,
            &[
                (
                    p.auto_space_east_asian_latin == Some(false),
                    "space between Asian and Latin text",
                ),
                (
                    p.auto_space_east_asian_numbers == Some(false),
                    "space between Asian text and numbers",
                ),
                (
                    p.top_line_punctuation == Some(true),
                    "compressed punctuation",
                ),
            ],
        );
    }

    fn section_controls(&mut self, p: &SectionProps) {
        let category = Category::Sections;
        self.put(match p.vertical_align {
            SectionVerticalAlign::Top => "",
            SectionVerticalAlign::Center => "\\vertalc",
            SectionVerticalAlign::Justify => "\\vertalj",
            SectionVerticalAlign::Bottom => "\\vertalb",
        });
        if let Some(lines) = p.line_numbering {
            self.number("\\linemod", lines.count_by);
            self.number("\\linex", lines.distance);
            self.number("\\linestarts", lines.start);
            self.put(match lines.restart {
                LineNumberRestart::EachPage => "\\lineppage",
                LineNumberRestart::EachSection => "\\linerestart",
                LineNumberRestart::Continuous => "\\linecont",
            });
        }
        if p.document_grid != DocumentGrid::None {
            if let Some(pitch) = p.line_pitch {
                self.number("\\sectlinegrid", pitch);
            }
            self.put(match p.document_grid {
                DocumentGrid::Lines => "\\sectspecifyl",
                DocumentGrid::LinesAndCharacters => "\\sectspecifycl",
                DocumentGrid::SnapToCharacters => "\\sectspecifygenN",
                DocumentGrid::None => "",
            });
        }
        if let Some(format) = p.page_number_format {
            match PAGE_NUMBERS.get(usize::from(format.0)) {
                Some((_, control)) => {
                    self.put("\\");
                    self.put(control);
                },
                None => self.lost.note(category, "page number format"),
            }
        }
        if p.text_direction.is_some() {
            self.lost.note(category, "section text direction");
        }
    }
}
