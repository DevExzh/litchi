//! Named and automatic styles. Automatic styles are local to their XML part.

use super::*;
use crate::word::to_doc::{overlay_paragraph, overlay_run};
use litchi_core::RGBColor;

#[derive(Default)]
pub(super) struct Catalog<'a> {
    pub(super) fonts: HashMap<&'a str, &'a str>,
    entries: HashMap<(&'a str, &'a str, Part), Entry<'a>>,
    named: Vec<Element<'a>>,
}

struct Entry<'a> {
    node: Element<'a>,
    index: Option<usize>,
    run: RunProps,
    para: ParaProps,
}

#[derive(Clone, Copy, PartialEq, Eq, Hash)]
enum Part {
    Common,
    Content,
    Styles,
}

fn scope(n: Element<'_>) -> Part {
    if n.document()
        .root_element()
        .has_tag_name((OFFICENS, "document-styles"))
    {
        Part::Styles
    } else {
        Part::Content
    }
}

fn rgb(value: &str) -> Option<RGBColor> {
    value
        .is_ascii()
        .then(|| RGBColor::from_hex(value).ok())
        .flatten()
}

pub(super) fn shade(value: &str) -> Option<Shading> {
    Some(Shading {
        color: None,
        fill: Some(rgb(value)?),
        pattern: ShadingPattern(0),
    })
}

pub(super) fn border(value: &str) -> Option<Border> {
    let mut parts = value.split_whitespace();
    let width = parse_length(parts.next()?)?.emu()?.value;
    let style = match parts.next()? {
        "solid" => BorderStyle::Single,
        "dotted" => BorderStyle::Dotted,
        "dashed" => BorderStyle::Dashed,
        "double" => BorderStyle::Double,
        "groove" => BorderStyle::ThreeDEngrave,
        "ridge" => BorderStyle::ThreeDEmboss,
        "inset" => BorderStyle::Inset,
        "outset" => BorderStyle::Outset,
        _ => return None,
    };
    Some(Border {
        style,
        width: u8::try_from((width.saturating_mul(8).saturating_add(6350)) / 12700).ok()?,
        space: 0,
        color: parts.next().and_then(rgb),
        shadow: false,
    })
}

impl<'a> Catalog<'a> {
    pub(super) fn add(
        &mut self,
        n: Element<'a>,
        doc: &mut Document,
        rec: &mut Recorder<'_>,
    ) -> Result<()> {
        let family = n.attribute((STYLENS, "family")).unwrap_or("");
        let name = n.attribute((STYLENS, "name")).unwrap_or("");
        let mut run = RunProps::default();
        let mut para = ParaProps::default();
        for c in n.children().filter(Node::is_element) {
            match tag(c) {
                (STYLENS, "text-properties") => self.run_props(c, &mut run, rec)?,
                (STYLENS, "paragraph-properties") => paragraph_props(c, &mut para, rec)?,
                (
                    STYLENS,
                    "table-properties"
                    | "table-row-properties"
                    | "table-column-properties"
                    | "table-cell-properties"
                    | "graphic-properties"
                    | "section-properties",
                ) => {},
                _ => rec.degraded(
                    Category::Styles,
                    Location::Document,
                    Reason::NotYetSupported,
                )?,
            }
        }
        if n.has_tag_name((STYLENS, "default-style")) {
            if family == "paragraph" || family == "text" {
                overlay_run(&mut doc.defaults.run, &run);
                overlay_paragraph(&mut doc.defaults.paragraph, &para);
            } else {
                rec.degraded(
                    Category::Styles,
                    Location::Document,
                    Reason::NotYetSupported,
                )?;
            }
            return Ok(());
        }
        let common = n
            .parent()
            .is_some_and(|p| p.has_tag_name((OFFICENS, "styles")));
        let kind = match family {
            "paragraph" => Some(StyleKind::Paragraph),
            "text" => Some(StyleKind::Character),
            "table" => Some(StyleKind::Table),
            _ => None,
        };
        let index = if let Some(kind) = kind.filter(|_| common) {
            let index = doc.styles.len();
            let display = n.attribute((STYLENS, "display-name")).unwrap_or(name);
            doc.styles.push(Style {
                id: format!("ODF{index}"),
                name: display.to_owned(),
                kind,
                based_on: None,
                next: None,
                linked: None,
                builtin: match (kind, display) {
                    (StyleKind::Paragraph, "Standard" | "Normal") => Some(BuiltinStyle::Normal),
                    _ => None,
                },
                is_default: kind == StyleKind::Paragraph
                    && matches!(display, "Standard" | "Normal"),
                hidden: false,
                semi_hidden: false,
                unhide_when_used: false,
                quick_format: false,
                locked: false,
                priority: None,
                run: run.clone(),
                paragraph: para.clone(),
                table: None,
            });
            self.named.push(n);
            Some(index)
        } else {
            None
        };
        self.entries.insert(
            (family, name, if common { Part::Common } else { scope(n) }),
            Entry {
                node: n,
                index,
                run,
                para,
            },
        );
        Ok(())
    }

    pub(super) fn link(&self, doc: &mut Document, rec: &mut Recorder<'_>) -> Result<()> {
        for (index, n) in self.named.iter().copied().enumerate() {
            let family = n.attribute((STYLENS, "family")).unwrap_or("");
            let lookup = |attr| {
                n.attribute((STYLENS, attr))
                    .and_then(|name| self.entries.get(&(family, name, Part::Common))?.index)
            };
            doc.styles[index].based_on = lookup("parent-style-name");
            doc.styles[index].next = lookup("next-style-name");
            let mut parent = doc.styles[index].based_on;
            for _ in 0..128 {
                if parent == Some(index) {
                    break;
                }
                parent = parent.and_then(|p| doc.styles.get(p)?.based_on);
                if parent.is_none() {
                    break;
                }
            }
            if parent.is_some() {
                doc.styles[index].based_on = None;
                rec.degraded(
                    Category::Styles,
                    Location::Document,
                    Reason::UnreadableSource,
                )?;
            }
        }
        Ok(())
    }

    fn entry(&self, n: Element<'_>, family: &'a str, name: &'a str) -> Option<&Entry<'a>> {
        self.entries
            .get(&(family, name, scope(n)))
            .or_else(|| self.entries.get(&(family, name, Part::Common)))
    }

    pub(super) fn node(
        &self,
        n: Element<'_>,
        family: &'a str,
        name: &'a str,
    ) -> Option<Element<'a>> {
        self.entry(n, family, name).map(|s| s.node)
    }

    pub(super) fn apply(
        &self,
        n: Element<'_>,
        family: &'a str,
        name: &'a str,
        run: &mut RunProps,
        para: &mut ParaProps,
    ) -> bool {
        let mut entry = self.entry(n, family, name);
        if entry.is_none() {
            return false;
        }
        let mut chain: Vec<&Entry<'_>> = Vec::new();
        while let Some(e) = entry {
            if chain.len() >= 128 || chain.iter().any(|v| std::ptr::eq(*v, e)) {
                return false;
            }
            chain.push(e);
            entry = e
                .node
                .attribute((STYLENS, "parent-style-name"))
                .and_then(|v| self.entries.get(&(family, v, Part::Common)));
        }
        for e in chain.into_iter().rev() {
            // Named style properties are inherited in the target. Automatic
            // paragraph/run styles become direct properties on top of them.
            if let Some(i) = e.index {
                match family {
                    "paragraph" => para.style = Some(i),
                    "text" => run.style = Some(i),
                    _ => {},
                }
            } else {
                overlay_run(run, &e.run);
                overlay_paragraph(para, &e.para);
            }
        }
        true
    }

    fn run_props(&self, n: Element<'_>, p: &mut RunProps, rec: &mut Recorder<'_>) -> Result<()> {
        for a in n.attributes() {
            let v = a.value();
            let font = || {
                self.fonts
                    .get(v)
                    .copied()
                    .unwrap_or(v)
                    .trim_matches('\'')
                    .to_owned()
            };
            let size = || parse_length(v)?.half_points()?.value.try_into().ok();
            match (a.namespace().unwrap_or(""), a.name()) {
                (FONS, "font-weight") => p.bold = Some(matches!(v, "bold" | "700" | "800" | "900")),
                (STYLENS, "font-weight-complex") => p.bold_cs = Some(v == "bold"),
                (FONS, "font-style") => p.italic = Some(matches!(v, "italic" | "oblique")),
                (STYLENS, "font-style-complex") => p.italic_cs = Some(v == "italic"),
                (FONS, "font-size") => p.size = size(),
                (STYLENS, "font-size-complex") => p.size_cs = size(),
                (STYLENS, "font-name") | (FONS, "font-family") => {
                    p.fonts.ascii = Some(font());
                    p.fonts.high_ansi = Some(font());
                },
                (STYLENS, "font-name-asian") => p.fonts.east_asia = Some(font()),
                (STYLENS, "font-name-complex") => p.fonts.complex_script = Some(font()),
                (FONS, "color") => p.color = rgb(v).map(Some),
                (STYLENS, "use-window-font-color") if v == "true" && p.color.is_none() => {
                    p.color = Some(None)
                },
                (FONS, "background-color") => p.shading = shade(v),
                (STYLENS, "text-underline-style") => {
                    p.underline = Some(match v {
                        "none" => Underline::None,
                        "dotted" => Underline::Dotted,
                        "dash" => Underline::Dash,
                        "dot-dash" => Underline::DotDash,
                        "dot-dot-dash" => Underline::DotDotDash,
                        "wave" => Underline::Wave,
                        _ if n.attribute((STYLENS, "text-underline-type")) == Some("double") => {
                            Underline::Double
                        },
                        _ => Underline::Single,
                    })
                },
                (STYLENS, "text-underline-type") if v == "double" => {
                    p.underline = Some(Underline::Double)
                },
                (STYLENS, "text-underline-color") => p.underline_color = rgb(v),
                (STYLENS, "text-line-through-style") => p.strike = Some(v != "none"),
                (STYLENS, "text-line-through-type") => p.double_strike = Some(v == "double"),
                (FONS, "font-variant") => p.small_caps = Some(v == "small-caps"),
                (FONS, "text-transform") => p.caps = Some(v == "uppercase"),
                (TEXTNS, "display") => p.hidden = Some(v == "none"),
                (STYLENS, "text-outline") => p.outline = Some(v == "true"),
                (FONS, "text-shadow") => p.shadow = Some(v != "none"),
                (STYLENS, "text-position") => {
                    p.vertical = Some(match v.split_whitespace().next() {
                        Some("super") => VerticalAlign::Superscript,
                        Some("sub") => VerticalAlign::Subscript,
                        Some(offset) if offset.starts_with('-') => VerticalAlign::Subscript,
                        Some(offset) if offset != "0%" => VerticalAlign::Superscript,
                        _ => VerticalAlign::Baseline,
                    })
                },
                (FONS, "letter-spacing") => p.spacing = twips(v).and_then(|x| x.try_into().ok()),
                (STYLENS, "text-scale") => p.scale = v.trim_end_matches('%').parse().ok(),
                (FONS, "language" | "country") => {
                    if let Some(lang) = n.attribute((FONS, "language")) {
                        let tag = n
                            .attribute((FONS, "country"))
                            .map_or_else(|| lang.to_owned(), |c| format!("{lang}-{c}"));
                        p.language.latin = language_id(&tag);
                    }
                },
                _ => rec.degraded(
                    Category::CharacterFormatting,
                    Location::Document,
                    Reason::NotYetSupported,
                )?,
            }
        }
        Ok(())
    }
}

fn paragraph_props(n: Element<'_>, p: &mut ParaProps, rec: &mut Recorder<'_>) -> Result<()> {
    for a in n.attributes() {
        let v = a.value();
        let unsigned = || twips(v)?.try_into().ok();
        match (a.namespace().unwrap_or(""), a.name()) {
            (FONS, "text-align") => {
                p.alignment = Some(match v {
                    "right" | "end" => Alignment::Right,
                    "center" => Alignment::Center,
                    "justify" => Alignment::Justify,
                    _ => Alignment::Left,
                })
            },
            (FONS, "margin-left") => p.indent_left = twips(v),
            (FONS, "margin-right") => p.indent_right = twips(v),
            (FONS, "text-indent") => p.indent_first_line = twips(v),
            (FONS, "margin-top") => p.space_before = unsigned(),
            (FONS, "margin-bottom") => p.space_after = unsigned(),
            (FONS, "line-height") => {
                p.line_spacing = if let Some(v) = v.strip_suffix('%') {
                    v.parse::<u32>()
                        .ok()
                        .and_then(|v| u16::try_from(v.saturating_mul(240) / 100).ok())
                        .map(LineSpacing::Auto)
                } else {
                    unsigned().map(LineSpacing::Exact)
                }
            },
            (STYLENS, "line-height-at-least") => {
                p.line_spacing = unsigned().map(LineSpacing::AtLeast)
            },
            (FONS, "keep-with-next") => p.keep_next = Some(v == "always"),
            (FONS, "keep-together") => p.keep_lines = Some(v == "always"),
            (FONS, "break-before") if matches!(v, "page" | "auto") => {
                p.page_break_before = Some(v == "page")
            },
            (FONS, "orphans" | "widows") => p.widow_control = Some(v != "0" && v != "1"),
            (FONS, "background-color") => p.shading = shade(v),
            (STYLENS, "writing-mode") => p.bidi = Some(v == "rl-tb"),
            (TEXTNS, "number-lines") => p.suppress_line_numbers = Some(v == "false"),
            (FONS, "border") => {
                let b = border(v);
                p.borders.top = b;
                p.borders.bottom = b;
                p.borders.left = b;
                p.borders.right = b;
            },
            (FONS, "border-left") => p.borders.left = border(v),
            (FONS, "border-right") => p.borders.right = border(v),
            (FONS, "border-top") => p.borders.top = border(v),
            (FONS, "border-bottom") => p.borders.bottom = border(v),
            _ => rec.degraded(
                Category::ParagraphFormatting,
                Location::Document,
                Reason::NotYetSupported,
            )?,
        }
    }
    for c in n.children().filter(Node::is_element) {
        if !c.has_tag_name((STYLENS, "tab-stops")) {
            rec.degraded(
                Category::ParagraphFormatting,
                Location::Document,
                Reason::NotYetSupported,
            )?;
            continue;
        }
        for t in c.children().filter(Node::is_element) {
            if let Some(position) = t.attribute((STYLENS, "position")).and_then(twips) {
                p.tabs.push(TabStop {
                    position,
                    alignment: match t.attribute((STYLENS, "type")) {
                        Some("right") => TabAlignment::Right,
                        Some("center") => TabAlignment::Center,
                        Some("char") => TabAlignment::Decimal,
                        _ => TabAlignment::Left,
                    },
                    leader: match t.attribute((STYLENS, "leader-style")) {
                        Some("dotted") => TabLeader::Dot,
                        Some("dash") => TabLeader::Hyphen,
                        Some("solid") => TabLeader::Underscore,
                        _ => TabLeader::None,
                    },
                });
            }
        }
    }
    Ok(())
}
