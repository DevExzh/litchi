//! Word paragraph and character properties shared by named and automatic styles.

use super::*;
use crate::shared::odf::units::{half_points_to_pt, twips_to_pt};
use crate::word::highlight;
use litchi_core::RGBColor;

pub(super) fn color(c: RGBColor) -> String {
    format!("#{:02X}{:02X}{:02X}", c.r, c.g, c.b)
}

/// Word's implied run size in half-points when no document default sets one;
/// an ODF consumer would otherwise fall back to its own 12pt.
const WORD_DEFAULT_SIZE: u16 = 20;

fn toggle(attrs: &mut String, key: &str, value: Option<bool>, on: &str, off: &str) {
    if let Some(value) = value {
        attr(attrs, key, if value { on } else { off });
    }
}

#[inline(never)]
fn toggle_all(attrs: &mut String, values: &[Option<bool>], names: &[(&str, &str, &str)]) {
    for (value, (key, on, off)) in values.iter().zip(names) {
        toggle(attrs, key, *value, on, off);
    }
}

/// Attributes of a run that are on or off, with both values.
static RUN_TOGGLES: [(&str, &str, &str); 11] = [
    ("fo:font-weight", "bold", "normal"),
    ("style:font-weight-asian", "bold", "normal"),
    ("style:font-weight-complex", "bold", "normal"),
    ("fo:font-style", "italic", "normal"),
    ("style:font-style-asian", "italic", "normal"),
    ("style:font-style-complex", "italic", "normal"),
    ("fo:text-transform", "uppercase", "none"),
    ("fo:font-variant", "small-caps", "normal"),
    ("text:display", "none", "true"),
    ("style:text-outline", "true", "false"),
    ("fo:text-shadow", "1pt 1pt", "none"),
];

/// Attributes of a paragraph that are on or off, with both values.
static PARAGRAPH_TOGGLES: [(&str, &str, &str); 11] = [
    ("fo:keep-with-next", "always", "auto"),
    ("fo:keep-together", "always", "auto"),
    ("fo:break-before", "page", "auto"),
    ("fo:widows", "2", "0"),
    ("fo:orphans", "2", "0"),
    ("style:contextual-spacing", "true", "false"),
    ("text:number-lines", "false", "true"),
    ("style:writing-mode", "rl-tb", "lr-tb"),
    ("style:line-break", "strict", "normal"),
    ("style:punctuation-wrap", "hanging", "simple"),
    ("style:text-autospace", "ideograph-alpha", "none"),
];

impl Writer<'_, '_, '_> {
    pub(super) fn shading(&mut self, attrs: &mut String, s: Shading, cat: Category) {
        let fill = match s.pattern.0 {
            0 => s.fill,
            1 => s.color,
            _ => {
                let name = match cat {
                    Category::CharacterFormatting => "text shading pattern",
                    Category::ParagraphFormatting => "paragraph shading pattern",
                    _ => "cell shading pattern",
                };
                self.lost.note(cat, name);
                s.fill.or(s.color)
            },
        };
        attr(
            attrs,
            "fo:background-color",
            &fill.map_or_else(|| "transparent".into(), color),
        );
    }

    pub(super) fn border(&mut self, attrs: &mut String, side: &str, b: Border, cat: Category) {
        use BorderStyle as B;
        let name = match cat {
            Category::CharacterFormatting => "text border",
            Category::ParagraphFormatting => "paragraph borders",
            _ => "cell borders",
        };
        let line = match b.style {
            B::None => "none",
            B::Single | B::Thick | B::Hairline => "solid",
            B::Double => "double",
            B::Dotted => "dotted",
            B::Dashed => "dashed",
            B::Outset => "outset",
            B::Inset => "inset",
            B::ThreeDEmboss => "ridge",
            B::ThreeDEngrave => "groove",
            other => {
                self.lost.note(cat, name);
                match other {
                    B::DotDash | B::DotDotDash | B::DashSmallGap | B::DashDotStroked => "dashed",
                    B::Wave => "solid",
                    _ => "double",
                }
            },
        };
        let value = if line == "none" {
            "none".into()
        } else {
            format!(
                "{}pt {line} {}",
                // ODF gives the width of the whole border: two lines and
                // the gap between them.
                f32::from(b.width.max(1)) / 8.0 * if line == "double" { 3.0 } else { 1.0 },
                b.color.map_or_else(|| "#000000".into(), color)
            )
        };
        attr(attrs, &format!("fo:border{side}"), &value);
        // Word keeps the line of the style as long as its padding stands.
        let off = line == "none" && cat == Category::ParagraphFormatting;
        if b.space > 0 || off {
            attr_format(
                attrs,
                &format!("fo:padding{side}"),
                format_args!("{}pt", b.space),
            );
        }
        if b.shadow {
            self.lost.note(cat, name);
        }
    }

    fn underline(attrs: &mut String, u: Underline) {
        use Underline as U;
        let line = match u {
            U::None => "none",
            U::Dotted | U::DottedHeavy => "dotted",
            U::Dash | U::DashedHeavy => "dash",
            U::DotDash | U::DashDotHeavy => "dot-dash",
            U::DotDotDash | U::DashDotDotHeavy => "dot-dot-dash",
            U::DashLong | U::DashLongHeavy => "long-dash",
            U::Wave | U::WavyDouble | U::WavyHeavy => "wave",
            _ => "solid",
        };
        attr(attrs, "style:text-underline-style", line);
        attr(
            attrs,
            "style:text-underline-type",
            match u {
                U::Double | U::WavyDouble => "double",
                U::None => "none",
                _ => "single",
            },
        );
        attr(
            attrs,
            "style:text-underline-width",
            if matches!(
                u,
                U::Thick
                    | U::DottedHeavy
                    | U::DashedHeavy
                    | U::DashDotHeavy
                    | U::DashDotDotHeavy
                    | U::WavyHeavy
                    | U::DashLongHeavy
            ) {
                "bold"
            } else {
                "auto"
            },
        );
        attr(
            attrs,
            "style:text-underline-mode",
            if u == U::Words {
                "skip-white-space"
            } else {
                "continuous"
            },
        );
    }

    pub(super) fn run_properties(&mut self, p: &RunProps) -> String {
        let mut a = String::new();
        let cat = Category::CharacterFormatting;
        let toggles = [
            p.bold,
            p.bold,
            p.bold_cs,
            p.italic,
            p.italic,
            p.italic_cs,
            p.caps,
            p.small_caps,
            p.hidden,
            p.outline,
            p.shadow,
        ];
        toggle_all(&mut a, &toggles, &RUN_TOGGLES);
        if let Some(u) = p.underline {
            Self::underline(&mut a, u);
        }
        if let Some(c) = p.underline_color {
            attr_string(&mut a, "style:text-underline-color", color(c));
        }
        if p.strike.is_some() || p.double_strike.is_some() {
            let (line, ty) = if p.double_strike == Some(true) {
                ("solid", "double")
            } else if p.strike == Some(true) {
                ("solid", "single")
            } else {
                ("none", "none")
            };
            attr(&mut a, "style:text-line-through-style", line);
            attr(&mut a, "style:text-line-through-type", ty);
        }
        if p.emboss.is_some() || p.imprint.is_some() {
            attr(
                &mut a,
                "style:font-relief",
                if p.emboss == Some(true) {
                    "embossed"
                } else if p.imprint == Some(true) {
                    "engraved"
                } else {
                    "none"
                },
            );
        }
        if let Some(c) = p.color {
            if let Some(c) = c {
                attr_string(&mut a, "fo:color", color(c));
            } else {
                attr(&mut a, "style:use-window-font-color", "true");
            }
        }
        if let Some(highlight) = p
            .highlight
            .filter(|v| *v != Highlight::None || p.shading.is_none())
        {
            let c = highlight::color(highlight).map_or_else(|| "transparent".into(), color);
            attr(&mut a, "fo:background-color", &c);
            if p.shading.is_some() {
                self.lost.note(cat, "text shading");
            }
        } else if let Some(s) = p.shading {
            self.shading(&mut a, s, cat);
        }
        if let Some(b) = p.border {
            // Only LibreOffice's extension of ODF has borders around text.
            let mut line = String::new();
            self.border(&mut line, "", b, cat);
            attr(&mut a, "xmlns:loext", litchi_odf_common::namespace::LOEXTNS);
            a.push_str(&line.replace(" fo:", " loext:"));
            if b.style != BorderStyle::None {
                self.lost.note(cat, "text border");
            }
        }
        if p.size == Some(0) || p.size_cs == Some(0) {
            self.lost.note(cat, "font size");
        }
        if let Some(size) = p.size.filter(|v| *v > 0) {
            let size = half_points_to_pt(i64::from(size));
            attr(&mut a, "fo:font-size", &size);
            attr(&mut a, "style:font-size-asian", &size);
        }
        if let Some(size) = p.size_cs.filter(|v| *v > 0) {
            attr_string(
                &mut a,
                "style:font-size-complex",
                half_points_to_pt(i64::from(size)),
            );
        }
        for (key, font) in [
            (
                "style:font-name",
                p.fonts.ascii.as_ref().or(p.fonts.high_ansi.as_ref()),
            ),
            ("style:font-name-asian", p.fonts.east_asia.as_ref()),
            ("style:font-name-complex", p.fonts.complex_script.as_ref()),
        ] {
            if let Some(font) = font {
                self.fonts.insert(font.clone());
                attr(&mut a, key, font);
            }
        }
        if let Some(v) = p.position.filter(|v| *v != 0) {
            let size = p
                .size
                .or(self.doc.defaults.run.size)
                .unwrap_or(WORD_DEFAULT_SIZE)
                .max(1);
            attr_format(
                &mut a,
                "style:text-position",
                format_args!("{}% 100%", i32::from(v) * 100 / i32::from(size)),
            );
            self.lost.note(cat, "baseline offset");
        } else if let Some(v) = p.vertical {
            attr(
                &mut a,
                "style:text-position",
                match v {
                    VerticalAlign::Baseline => "0% 100%",
                    VerticalAlign::Superscript => "super 58%",
                    VerticalAlign::Subscript => "sub 58%",
                },
            );
        } else if p.position.is_some() {
            attr(&mut a, "style:text-position", "0% 100%");
        }
        if let Some(v) = p.spacing {
            attr_string(&mut a, "fo:letter-spacing", twips_to_pt(v.into()));
        }
        if let Some(v) = p.scale {
            attr_format(&mut a, "style:text-scale", format_args!("{v}%"));
        }
        if let Some(v) = p.kerning {
            attr(
                &mut a,
                "style:letter-kerning",
                if v == 0 { "false" } else { "true" },
            );
            if v > 0 {
                self.lost.note(cat, "kerning");
            }
        }
        if let Some(e) = p.emphasis {
            attr(
                &mut a,
                "style:text-emphasize",
                match e {
                    Emphasis::None => "none",
                    Emphasis::Dot => "dot above",
                    Emphasis::Comma => "accent above",
                    Emphasis::Circle => "circle above",
                    Emphasis::UnderDot => "dot below",
                },
            );
        }
        for (lcid, lang, country) in [
            (p.language.latin, "fo:language", "fo:country"),
            (
                p.language.east_asia,
                "style:language-asian",
                "style:country-asian",
            ),
            (
                p.language.bidi,
                "style:language-complex",
                "style:country-complex",
            ),
        ] {
            if let Some(id) = lcid {
                if let Some(tag) = language_tag(id) {
                    let mut parts = tag.split('-');
                    attr(&mut a, lang, parts.next().unwrap_or("und"));
                    if let Some(region) = parts.next() {
                        if region.len() == 2 {
                            attr(&mut a, country, region);
                        } else {
                            self.lost.note(cat, "language");
                        }
                    }
                } else {
                    self.lost.note(cat, "language");
                }
            }
        }
        let two_fonts = p.fonts.ascii.is_some()
            && p.fonts.high_ansi.is_some()
            && p.fonts.ascii != p.fonts.high_ansi;
        self.lost.note_all(
            cat,
            &[
                (two_fonts, "high ANSI font"),
                (
                    p.fonts.hint.is_some_and(|h| h != FontHint::Default),
                    "font hint",
                ),
                (p.no_proof == Some(true), "no proofing"),
                (p.special_vanish == Some(true), "special hidden text"),
                (p.right_to_left == Some(true), "right-to-left text"),
                (p.complex_script == Some(true), "complex script text"),
            ],
        );
        properties("style:text-properties", &a, "")
    }

    pub(super) fn para_properties(&mut self, p: &ParaProps, mut a: String) -> String {
        let cat = Category::ParagraphFormatting;
        if let Some(v) = p.alignment {
            attr(
                &mut a,
                "fo:text-align",
                match v {
                    Alignment::Left => "left",
                    Alignment::Right => "right",
                    Alignment::Center => "center",
                    _ => "justify",
                },
            );
            if !matches!(
                v,
                Alignment::Left | Alignment::Right | Alignment::Center | Alignment::Justify
            ) {
                self.lost.note(cat, "alignment");
            }
        }
        for (key, value) in [
            ("fo:margin-left", p.indent_left),
            ("fo:margin-right", p.indent_right),
            ("fo:text-indent", p.indent_first_line),
            ("fo:margin-top", p.space_before.map(i32::from)),
            ("fo:margin-bottom", p.space_after.map(i32::from)),
        ] {
            if let Some(v) = value {
                attr_string(&mut a, key, twips_to_pt(v.into()));
            }
        }
        if let Some(v) = p.line_spacing {
            match v {
                LineSpacing::Auto(v) => attr_format(
                    &mut a,
                    "fo:line-height",
                    format_args!("{}%", f64::from(v) * 100.0 / 240.0),
                ),
                LineSpacing::AtLeast(v) => {
                    attr_string(&mut a, "style:line-height-at-least", twips_to_pt(v.into()))
                },
                LineSpacing::Exact(v) => {
                    attr_string(&mut a, "fo:line-height", twips_to_pt(v.into()))
                },
            }
        }
        let page_break = p
            .page_break_before
            .filter(|_| !a.contains(" fo:break-before="));
        let toggles = [
            p.keep_next,
            p.keep_lines,
            page_break,
            p.widow_control,
            p.widow_control,
            p.contextual_spacing,
            p.suppress_line_numbers,
            p.bidi,
            p.kinsoku,
            p.overflow_punctuation,
            p.auto_space_east_asian_latin,
        ];
        toggle_all(&mut a, &toggles, &PARAGRAPH_TOGGLES);
        if let Some(s) = p.shading {
            self.shading(&mut a, s, cat);
        }
        for (side, b) in [
            ("-top", p.borders.top),
            ("-left", p.borders.left),
            ("-bottom", p.borders.bottom),
            ("-right", p.borders.right),
        ] {
            if let Some(b) = b {
                self.border(&mut a, side, b, cat);
            }
        }
        // ODF has one switch for the space beside Latin text and numbers.
        let numbers = p.auto_space_east_asian_numbers;
        self.lost.note_all(
            cat,
            &[
                (p.indent_left_chars.is_some(), "left indent in characters"),
                (p.indent_right_chars.is_some(), "right indent in characters"),
                (
                    p.indent_first_line_chars.is_some(),
                    "first line indent in characters",
                ),
                (p.space_before_lines.is_some(), "space before in lines"),
                (p.space_after_lines.is_some(), "space after in lines"),
                (p.space_before_auto == Some(true), "automatic space before"),
                (p.space_after_auto == Some(true), "automatic space after"),
                (p.mirror_indents == Some(true), "mirrored indents"),
                (p.suppress_auto_hyphens == Some(true), "no hyphenation"),
                (p.word_wrap == Some(false), "word wrap"),
                (
                    p.top_line_punctuation == Some(true),
                    "compressed punctuation",
                ),
                (
                    numbers.is_some()
                        && numbers != Some(p.auto_space_east_asian_latin.unwrap_or(true)),
                    "space between Asian text and numbers",
                ),
                (p.borders.between.is_some(), "paragraph border between"),
                (p.borders.bar.is_some(), "paragraph border bar"),
            ],
        );
        let mut tabs = String::new();
        for tab in &p.tabs {
            let ty = match tab.alignment {
                TabAlignment::Left => "left",
                TabAlignment::Right => "right",
                TabAlignment::Center => "center",
                TabAlignment::Decimal => "char",
                TabAlignment::Bar | TabAlignment::Clear => {
                    self.lost.note(cat, "tab stops");
                    continue;
                },
            };
            let mut attrs = String::new();
            attr(&mut attrs, "style:type", ty);
            attr_string(
                &mut attrs,
                "style:position",
                twips_to_pt(tab.position.into()),
            );
            if ty == "char" {
                attr(&mut attrs, "style:char", ".");
            }
            if tab.leader != TabLeader::None {
                attr(
                    &mut attrs,
                    "style:leader-style",
                    match tab.leader {
                        TabLeader::Dot | TabLeader::MiddleDot => "dotted",
                        TabLeader::Hyphen => "dash",
                        _ => "solid",
                    },
                );
                attr(
                    &mut attrs,
                    "style:leader-text",
                    match tab.leader {
                        TabLeader::Dot => ".",
                        TabLeader::MiddleDot => "·",
                        TabLeader::Hyphen => "-",
                        _ => "_",
                    },
                );
                if tab.leader == TabLeader::Heavy {
                    attr(&mut attrs, "style:leader-width", "bold");
                }
            }
            tabs.push_str(&element("style:tab-stop", &attrs, ""));
        }
        let children = properties("style:tab-stops", "", &tabs);
        properties("style:paragraph-properties", &a, &children)
    }

    pub(super) fn named_styles(&mut self, out: &mut String) -> Result<()> {
        let loc = Location::Document;
        let mut attrs = String::new();
        if let Some(v) = self.doc.settings.default_tab_stop {
            attr_string(&mut attrs, "style:tab-stop-distance", twips_to_pt(v.into()));
        }
        let default_para = self.para_properties(&self.doc.defaults.paragraph, attrs);
        let mut run = self.doc.defaults.run.clone();
        run.size = run.size.or(Some(WORD_DEFAULT_SIZE));
        run.size_cs = run.size_cs.or(Some(WORD_DEFAULT_SIZE));
        let default_run = self.run_properties(&run);
        let _ = write!(
            out,
            "<style:default-style style:family=\"paragraph\">{default_para}{default_run}</style:default-style>"
        );
        for (i, style) in self.doc.styles.iter().enumerate() {
            let family = match style.kind {
                StyleKind::Paragraph => "paragraph",
                StyleKind::Character => "text",
                StyleKind::Table => "table",
                StyleKind::Numbering => {
                    self.rec
                        .dropped(Category::Styles, loc, Reason::NotYetSupported)?;
                    continue;
                },
            };
            let mut a = String::new();
            attr(&mut a, "style:name", &self.named[i]);
            attr(&mut a, "style:display-name", &style.name);
            attr(&mut a, "style:family", family);
            for (key, index) in [
                ("style:parent-style-name", style.based_on),
                ("style:next-style-name", style.next),
            ] {
                if let Some(index) = index {
                    if let Some(name) = self.named.get(index) {
                        attr(&mut a, key, name);
                    } else {
                        self.loss(Category::Styles, loc)?;
                    }
                }
            }
            let mut children = String::new();
            match style.kind {
                StyleKind::Paragraph => {
                    if let Some(level) = style
                        .paragraph
                        .outline_level
                        .or_else(|| match style.builtin {
                            Some(BuiltinStyle::Heading(n)) => n.checked_sub(1),
                            _ => None,
                        })
                        .filter(|v| *v < 9)
                    {
                        attr(
                            &mut a,
                            "style:default-outline-level",
                            &(level + 1).to_string(),
                        );
                    }
                    if let Some(n) = style
                        .paragraph
                        .numbering
                        .and_then(|r| r.instance)
                        .and_then(|i| self.list_names.get(i))
                    {
                        attr(&mut a, "style:list-style-name", n);
                    }
                    children.push_str(&self.para_properties(&style.paragraph, String::new()));
                    children.push_str(&self.run_properties(&style.run));
                },
                StyleKind::Character => children.push_str(&self.run_properties(&style.run)),
                StyleKind::Table => {
                    if let Some(t) = &style.table {
                        children.push_str(&self.table_properties(t, String::new()));
                    }
                    if style.run != RunProps::default() || style.paragraph != ParaProps::default() {
                        self.loss(Category::Styles, loc)?;
                    }
                },
                StyleKind::Numbering => unreachable!(),
            }
            if style.hidden
                || style.linked.is_some()
                || style.semi_hidden
                || style.unhide_when_used
                || style.quick_format
                || style.locked
                || style.priority.is_some()
            {
                self.loss(Category::Styles, loc)?;
            }
            out.push_str(&element("style:style", &a, &children));
        }
        Ok(())
    }

    pub(super) fn paragraph_parent(&self, p: &Paragraph) -> Option<usize> {
        p.props.style.or(self.default_paragraph)
    }

    pub(super) fn outline_and_list(&self, p: &Paragraph) -> (Option<u8>, Option<NumberingRef>) {
        let mut level = p.props.outline_level;
        let mut list = p.props.numbering;
        let mut parent = self.paragraph_parent(p);
        let mut seen = HashSet::new();
        while let Some(i) = parent
            && seen.insert(i)
            && let Some(s) = self.doc.styles.get(i)
        {
            level = level
                .or(s.paragraph.outline_level)
                .or_else(|| match s.builtin {
                    Some(BuiltinStyle::Heading(n)) => n.checked_sub(1),
                    _ => None,
                });
            list = list.or(s.paragraph.numbering);
            parent = s.based_on;
        }
        (
            level
                .or(self.doc.defaults.paragraph.outline_level)
                .filter(|v| *v < 9),
            list.or(self.doc.defaults.paragraph.numbering),
        )
    }
}
