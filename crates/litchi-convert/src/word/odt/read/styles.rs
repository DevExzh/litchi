//! Named and automatic styles. Automatic styles are local to their XML part.

use super::*;
use crate::word::cascade::{overlay_paragraph, overlay_run};
use crate::word::direction;
use crate::word::highlight;
use litchi_core::RGBColor;

#[derive(Default)]
pub(super) struct Catalog<'a> {
    pub(super) fonts: HashMap<&'a str, &'a str>,
    entries: HashMap<(&'a str, &'a str, Part), Entry<'a>>,
    named: Vec<Element<'a>>,
    default_bidi: bool,
    default_alignment: Option<&'a str>,
    relative_sizes: Vec<Element<'a>>,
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

const FONT_SIZES: [(&str, &str); 2] = [(FONS, "font-size"), (STYLENS, "font-size-complex")];

fn rounded_u16(value: f64) -> Option<(u16, bool)> {
    let rounded = value.round();
    (1.0..=f64::from(u16::MAX)).contains(&rounded).then(|| {
        (
            rounded as u16,
            (rounded - value).abs() > f64::EPSILON * value.abs() * 128.0,
        )
    })
}

pub(super) fn rgb(value: &str) -> Option<RGBColor> {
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
    // Absence inherits an edge. An explicit none removes it.
    if value.trim() == "none" {
        return Some(Border {
            style: BorderStyle::None,
            width: 0,
            space: 0,
            color: None,
            shadow: false,
        });
    }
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
    // ODF gives the width of the whole border, Word that of one line of it.
    let width = if style == BorderStyle::Double {
        width / 3
    } else {
        width
    };
    Some(Border {
        style,
        width: u8::try_from((width.saturating_mul(8).saturating_add(6350)) / 12700).ok()?,
        space: 0,
        color: parts.next().and_then(rgb),
        shadow: false,
    })
}

fn alignment_name(n: Element<'_>) -> Option<&str> {
    child(n, STYLENS, "paragraph-properties")?.attribute((FONS, "text-align"))
}

fn resolve(p: &mut ParaProps, side: Option<&str>, rtl: bool) {
    let physical = match side {
        Some("left") => Some(Alignment::Left),
        Some("right") => Some(Alignment::Right),
        _ => None,
    };
    direction::resolve(
        p,
        rtl,
        physical,
        direction::Source::Odt {
            implicit: side.is_none(),
        },
    );
}

impl<'a> Catalog<'a> {
    pub(super) fn add(
        &mut self,
        n: Element<'a>,
        doc: &mut Document,
        rec: &mut Recorder<'_>,
        budget: &mut Budget,
    ) -> Result<()> {
        n.consume();
        let family = n.attribute((STYLENS, "family")).unwrap_or("");
        let name = n.attribute((STYLENS, "name")).unwrap_or("");
        let mut run = RunProps::default();
        let mut para = ParaProps::default();
        for c in n.children().filter(Element::is_element) {
            match tag(c) {
                (STYLENS, "text-properties") => self.run_props(c, &mut run, rec)?,
                (STYLENS, "paragraph-properties") => {
                    let tab = (family == "paragraph" && n.has_tag_name((STYLENS, "default-style")))
                        .then_some(&mut doc.settings.default_tab_stop);
                    paragraph_props(c, &mut para, rec, budget, tab)?;
                },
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
        if child(n, STYLENS, "text-properties").is_some_and(|props| {
            FONT_SIZES.iter().any(|&key| {
                props
                    .attribute(key)
                    .is_some_and(|v| v.trim().ends_with('%'))
            })
        }) {
            budget.reserve(&mut self.relative_sizes, 1)?;
            self.relative_sizes.push(n);
        }
        budget.charge(retained::run_heap(&run))?;
        if n.has_tag_name((STYLENS, "default-style")) {
            if family == "text" {
                // Writer does not use the text family default as the base
                // for unstyled paragraphs. Word has no matching scope.
                rec.degraded(
                    Category::CharacterFormatting,
                    Location::Document,
                    Reason::NotRepresentable,
                )?;
            } else if family == "paragraph" {
                self.default_bidi = para.bidi.unwrap_or(false);
                self.default_alignment = alignment_name(n);
                resolve(&mut para, self.default_alignment, self.default_bidi);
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
            let style = Style {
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
            };
            budget.reserve(&mut doc.styles, 1)?;
            budget.charge(retained::style_bytes(&style) - size_of::<Style>())?;
            doc.styles.push(style);
            budget.reserve(&mut self.named, 1)?;
            self.named.push(n);
            Some(index)
        } else {
            None
        };
        insert_definition(
            budget,
            &mut self.entries,
            (family, name, if common { Part::Common } else { scope(n) }),
            Entry {
                node: n,
                index,
                run,
                para,
            },
            Category::Styles,
            rec,
        )?;
        Ok(())
    }

    pub(super) fn link(&mut self, doc: &mut Document, rec: &mut Recorder<'_>) -> Result<()> {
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
        for (index, node) in self.named.iter().copied().enumerate() {
            if doc.styles[index].kind != StyleKind::Paragraph {
                continue;
            }
            let mut rtl = doc.styles[index].paragraph.bidi;
            let mut side = alignment_name(node);
            let mut parent = doc.styles[index].based_on;
            for _ in 0..128 {
                let Some(i) = parent else { break };
                rtl = rtl.or(doc.styles[i].paragraph.bidi);
                side = side.or_else(|| alignment_name(self.named[i]));
                parent = doc.styles[i].based_on;
            }
            resolve(
                &mut doc.styles[index].paragraph,
                side.or(self.default_alignment),
                rtl.unwrap_or(self.default_bidi),
            );
        }
        for node in std::mem::take(&mut self.relative_sizes) {
            self.resolve_sizes(node, doc, rec)?;
        }
        Ok(())
    }

    fn resolve_sizes(
        &mut self,
        node: Element<'a>,
        doc: &mut Document,
        rec: &mut Recorder<'_>,
    ) -> Result<()> {
        let Some(props) = child(node, STYLENS, "text-properties") else {
            return Ok(());
        };
        let family = node.attribute((STYLENS, "family")).unwrap_or("");
        let name = node.attribute((STYLENS, "name")).unwrap_or("");
        let part = if node
            .parent()
            .is_some_and(|p| p.has_tag_name((OFFICENS, "styles")))
        {
            Part::Common
        } else {
            scope(node)
        };
        for key in FONT_SIZES {
            let Some(percent) = props
                .attribute(key)
                .and_then(|v| v.trim().strip_suffix('%'))
            else {
                continue;
            };
            if percent.parse::<f64>() == Ok(100.0) {
                continue;
            }
            let default = if key.0 == FONS {
                doc.defaults.run.size
            } else {
                doc.defaults.run.size_cs
            };
            let resolved = self.relative_size(node, family, key, default);
            let Some((value, rounded)) = resolved else {
                rec.degraded(
                    Category::CharacterFormatting,
                    Location::Document,
                    Reason::NotYetSupported,
                )?;
                continue;
            };
            if rounded {
                rec.degraded(
                    Category::CharacterFormatting,
                    Location::Document,
                    Reason::Rounded,
                )?;
            }
            if let Some(entry) = self.entries.get_mut(&(family, name, part)) {
                let assign = |run: &mut RunProps| {
                    if key.0 == FONS {
                        run.size = Some(value)
                    } else {
                        run.size_cs = Some(value)
                    }
                };
                assign(&mut entry.run);
                if let Some(i) = entry.index {
                    assign(&mut doc.styles[i].run);
                }
            }
        }
        Ok(())
    }

    fn relative_size(
        &self,
        mut node: Element<'a>,
        family: &'a str,
        key: (&str, &str),
        default: Option<u16>,
    ) -> Option<(u16, bool)> {
        // ODF percentages multiply the parent's computed size. Compound the
        // factors before the one rounding to Word's half-point resolution.
        let mut scale = 1.0;
        for _ in 0..128 {
            if let Some(value) =
                child(node, STYLENS, "text-properties").and_then(|p| p.attribute(key))
            {
                if let Some(percent) = value.trim().strip_suffix('%') {
                    let factor = percent.parse::<f64>().ok()? / 100.0;
                    if !factor.is_finite() || factor <= 0.0 {
                        return None;
                    }
                    scale *= factor;
                } else {
                    let emu = parse_length(value)?.emu()?;
                    return rounded_u16(scale * emu.value as f64 / 6350.0);
                }
            }
            let Some(parent) = node.attribute((STYLENS, "parent-style-name")) else {
                // An unbased character style inherits from the surrounding
                // paragraph. Its size may vary between uses of that style.
                if family != "paragraph" || node.has_tag_name((STYLENS, "default-style")) {
                    return None;
                }
                return rounded_u16(scale * f64::from(default?));
            };
            node = self.entries.get(&(family, parent, Part::Common))?.node;
        }
        None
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
        rec: &mut Recorder<'_>,
    ) -> Result<bool> {
        let mut entry = self.entry(n, family, name);
        if entry.is_none() {
            return Ok(false);
        }
        let mut chain: [Option<&Entry<'_>>; 128] = [None; 128];
        let mut len = 0;
        while let Some(e) = entry {
            if len == chain.len() || chain[..len].iter().flatten().any(|v| std::ptr::eq(*v, e)) {
                return Ok(false);
            }
            chain[len] = Some(e);
            len += 1;
            entry = e
                .node
                .attribute((STYLENS, "parent-style-name"))
                .and_then(|v| self.entries.get(&(family, v, Part::Common)));
        }
        let entries = &chain[..len];
        // Some consumers resolve display and justification in the declaring
        // style instead of the effective descendant. Keep the inherited
        // property, but flag the difference when it affects visibility or
        // changes the side on which a paragraph can appear.
        if family == "text"
            && entries
                .iter()
                .flatten()
                .enumerate()
                .find_map(|(level, entry)| entry.run.hidden.map(|hidden| (level, hidden)))
                .is_some_and(|(level, hidden)| level > 0 && hidden)
        {
            rec.degraded(
                Category::CharacterFormatting,
                Location::Document,
                Reason::Approximated,
            )?;
        }
        if family == "paragraph" && entries.iter().flatten().any(|e| e.para.bidi == Some(true)) {
            let direction = entries.iter().flatten().position(|e| e.para.bidi.is_some());
            let alignment = entries
                .iter()
                .flatten()
                .enumerate()
                .find_map(|(level, e)| e.para.alignment.map(|a| (level, a)));
            if alignment.is_some_and(|(level, side)| {
                Some(level) != direction && matches!(side, Alignment::Right | Alignment::Left)
            }) {
                rec.degraded(
                    Category::ParagraphFormatting,
                    Location::Document,
                    Reason::Approximated,
                )?;
            }
        }
        if family == "text"
            && run.style.is_some()
            && entries.iter().flatten().any(|e| e.index.is_some())
        {
            rec.degraded(
                Category::CharacterFormatting,
                Location::Document,
                Reason::Approximated,
            )?;
        }
        let mut rtl = self.default_bidi;
        let mut side = self.default_alignment;
        for e in chain[..len].iter().rev().flatten() {
            if family == "paragraph" {
                rtl = e.para.bidi.unwrap_or(rtl);
                if e.para.alignment.is_some() {
                    side = alignment_name(e.node);
                }
            }
            // Word has one character style slot per run. Materialize the
            // chain in cascade order so replacing that slot in a nested
            // span retains properties inherited from enclosing spans.
            if let Some(i) = e.index {
                match family {
                    "paragraph" => para.style = Some(i),
                    "text" => {
                        run.style = Some(i);
                        overlay_run(run, &e.run);
                    },
                    _ => {},
                }
            } else {
                overlay_run(run, &e.run);
                overlay_paragraph(para, &e.para);
            }
        }
        if family == "paragraph" && chain[0].is_some_and(|e| e.index.is_none()) {
            resolve(para, side, rtl);
        }
        Ok(true)
    }

    pub(super) fn run_props(
        &self,
        n: Element<'_>,
        p: &mut RunProps,
        rec: &mut Recorder<'_>,
    ) -> Result<()> {
        let style = n.attribute((STYLENS, "text-underline-style"));
        let kind = n.attribute((STYLENS, "text-underline-type"));
        if style.is_some() || kind.is_some() {
            p.underline = Some(match (style.unwrap_or("solid"), kind.unwrap_or("single")) {
                ("none", "single" | "none") => Underline::None,
                ("solid", "none") if style.is_none() => Underline::None,
                ("wave", "double") => Underline::WavyDouble,
                ("solid", "double") => Underline::Double,
                ("solid", "single") => Underline::Single,
                ("dotted", "single") => Underline::Dotted,
                ("dash", "single") => Underline::Dash,
                ("long-dash", "single") => Underline::DashLong,
                ("dot-dash", "single") => Underline::DotDash,
                ("dot-dot-dash", "single") => Underline::DotDotDash,
                ("wave", "single") => Underline::Wave,
                (_, ty) => {
                    rec.degraded(
                        Category::CharacterFormatting,
                        Location::Document,
                        Reason::NotRepresentable,
                    )?;
                    if ty == "double" {
                        Underline::Double
                    } else {
                        Underline::Single
                    }
                },
            });
        }
        for a in n.properties() {
            let v = a.value();
            // Only style:font-name references an identifier. A literal
            // fo:font-family may happen to equal a different face's ID.
            let named_font = |rec: &mut Recorder<'_>| -> Result<String> {
                let family = if let Some(family) = self.fonts.get(v) {
                    *family
                } else {
                    rec.degraded(Category::Fonts, Location::Document, Reason::NotYetSupported)?;
                    v
                };
                Ok(family.trim_matches('\'').to_owned())
            };
            let size = || parse_length(v)?.half_points()?.value.try_into().ok();
            let key = (a.namespace().unwrap_or(""), a.name());
            let approximated = match key {
                (FONS, "font-weight") | (STYLENS, "font-weight-complex") => {
                    !matches!(v, "normal" | "bold" | "400" | "700")
                },
                (FONS, "font-style") | (STYLENS, "font-style-complex") => v == "oblique",
                (STYLENS, "text-position") => {
                    let mut parts = v.split_whitespace();
                    !matches!(parts.next(), Some("super" | "sub" | "0%"))
                        || parts.next().is_some_and(|size| size != "100%")
                },
                (FONS, "country") => n.attribute((FONS, "language")).is_none() && v != "none",
                _ => false,
            };
            if approximated {
                rec.degraded(
                    Category::CharacterFormatting,
                    Location::Document,
                    Reason::Approximated,
                )?;
            }
            match key {
                (FONS, "font-weight") => p.bold = Some(matches!(v, "bold" | "700" | "800" | "900")),
                (STYLENS, "font-weight-complex") => {
                    p.bold_cs = Some(matches!(v, "bold" | "700" | "800" | "900"))
                },
                (FONS, "font-style") => p.italic = Some(matches!(v, "italic" | "oblique")),
                (STYLENS, "font-style-complex") => {
                    p.italic_cs = Some(matches!(v, "italic" | "oblique"))
                },
                (FONS, "font-size") | (STYLENS, "font-size-complex") => {
                    if !v.trim().ends_with('%') {
                        let size = size();
                        if size.is_none() {
                            rec.degraded(
                                Category::CharacterFormatting,
                                Location::Document,
                                Reason::NotYetSupported,
                            )?;
                        }
                        if a.name() == "font-size" {
                            p.size = size;
                        } else {
                            p.size_cs = size;
                        }
                    }
                },
                (STYLENS, "font-name") => {
                    let name = named_font(rec)?;
                    if let Some(literal) = n.attribute((FONS, "font-family")) {
                        if literal.trim_matches('\'') != name {
                            rec.degraded(
                                Category::Fonts,
                                Location::Document,
                                Reason::Approximated,
                            )?;
                        }
                    } else {
                        p.fonts.ascii = Some(name.clone());
                        p.fonts.high_ansi = Some(name);
                    }
                },
                (FONS, "font-family") => {
                    let family = v.trim_matches('\'').to_owned();
                    p.fonts.ascii = Some(family.clone());
                    p.fonts.high_ansi = Some(family);
                },
                (STYLENS, "font-name-asian") => p.fonts.east_asia = Some(named_font(rec)?),
                (STYLENS, "font-name-complex") => p.fonts.complex_script = Some(named_font(rec)?),
                (FONS, "color") => p.color = rgb(v).map(Some),
                (STYLENS, "use-window-font-color") if v == "true" && p.color.is_none() => {
                    p.color = Some(None)
                },
                (FONS, "background-color") => match rgb(v) {
                    Some(color) => {
                        p.highlight = highlight::named(color);
                        if p.highlight.is_none() {
                            p.shading = shade(v);
                        }
                    },
                    None if v == "transparent" => p.highlight = Some(Highlight::None),
                    None => {},
                },
                (STYLENS, "font-relief") => {
                    p.emboss = Some(v == "embossed");
                    p.imprint = Some(v == "engraved");
                },
                (STYLENS, "text-underline-style" | "text-underline-type") => {},
                (STYLENS, "text-underline-color") => p.underline_color = rgb(v),
                (STYLENS, "text-line-through-style") => p.strike = Some(v != "none"),
                (STYLENS, "text-line-through-type") => p.double_strike = Some(v == "double"),
                (FONS, "font-variant") => p.small_caps = Some(v == "small-caps"),
                (FONS, "text-transform") => match v {
                    "uppercase" | "none" => p.caps = Some(v == "uppercase"),
                    _ => rec.degraded(
                        Category::CharacterFormatting,
                        Location::Document,
                        Reason::NotRepresentable,
                    )?,
                },
                (TEXTNS, "display") => p.hidden = Some(v == "none"),
                // Inherited kerning can be overridden by spans. Only
                // direct automatic paragraph declarations establish
                // the uniform profile used for strict publication.
                (STYLENS, "letter-kerning")
                    if v == "true"
                        && n.raw.parent_element().is_some_and(|style| {
                            style.attribute((STYLENS, "family")) == Some("paragraph")
                                && style.attribute((STYLENS, "parent-style-name")).is_none()
                                && style.parent_element().is_some_and(|parent| {
                                    parent.has_tag_name((OFFICENS, "automatic-styles"))
                                })
                        }) =>
                {
                    p.kerning = Some(1)
                },
                (STYLENS, "text-outline") => p.outline = Some(v == "true"),
                (FONS, "text-shadow") => {
                    p.shadow = Some(v != "none");
                    if v != "none" {
                        rec.degraded(
                            Category::CharacterFormatting,
                            Location::Document,
                            Reason::NotRepresentable,
                        )?;
                    }
                },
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
                (
                    STYLENS,
                    "language-asian" | "country-asian" | "language-complex" | "country-complex",
                ) => {
                    let (lang, country, slot) = if a.name().ends_with("-asian") {
                        ("language-asian", "country-asian", &mut p.language.east_asia)
                    } else {
                        ("language-complex", "country-complex", &mut p.language.bidi)
                    };
                    if let Some(language) = n.attribute((STYLENS, lang)) {
                        let tag = n
                            .attribute((STYLENS, country))
                            .filter(|v| *v != "none")
                            .map_or_else(|| language.to_owned(), |c| format!("{language}-{c}"));
                        *slot = language_id(&tag);
                        if slot.is_none() && language != "none" {
                            rec.degraded(
                                Category::CharacterFormatting,
                                Location::Document,
                                Reason::NotRepresentable,
                            )?;
                        }
                    } else if v != "none" {
                        rec.degraded(
                            Category::CharacterFormatting,
                            Location::Document,
                            Reason::NotRepresentable,
                        )?;
                    }
                },
                (STYLENS, "font-size-asian" | "font-weight-asian" | "font-style-asian")
                    if n.attribute((FONS, a.name().trim_end_matches("-asian"))) == Some(v) => {},
                (FONS, "language" | "country") => {
                    if let Some(lang) = n.attribute((FONS, "language")) {
                        let tag = n
                            .attribute((FONS, "country"))
                            .map_or_else(|| lang.to_owned(), |c| format!("{lang}-{c}"));
                        p.language.latin = language_id(&tag);
                        if p.language.latin.is_none() && lang != "none" {
                            rec.degraded(
                                Category::CharacterFormatting,
                                Location::Document,
                                Reason::NotRepresentable,
                            )?;
                        }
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

fn paragraph_props(
    n: Element<'_>,
    p: &mut ParaProps,
    rec: &mut Recorder<'_>,
    budget: &mut Budget,
    mut default_tab: Option<&mut Option<u16>>,
) -> Result<()> {
    // Word has a single on/off switch for both margins of a page.
    let widows = n.attribute((FONS, "widows"));
    let orphans = n.attribute((FONS, "orphans"));
    if let Some(lines) = widows.or(orphans) {
        if widows.zip(orphans).is_some_and(|(w, o)| w != o) || !matches!(lines, "1" | "2") {
            rec.degraded(
                Category::ParagraphFormatting,
                Location::Document,
                Reason::NotRepresentable,
            )?;
        }
        p.widow_control = Some(!matches!(lines, "0" | "1"));
    }
    // Explicit edges override the shorthand in either XML order.
    if let Some(value) = n.attribute((FONS, "border")) {
        let common = border(value);
        p.borders.top = common;
        p.borders.bottom = common;
        p.borders.left = common;
        p.borders.right = common;
    }
    for a in n.properties() {
        let v = a.value();
        let unsigned = || twips(v)?.try_into().ok();
        let key = (a.namespace().unwrap_or(""), a.name());
        let unmapped_length = match key {
            (FONS, "margin-left" | "margin-right" | "text-indent") => twips(v).is_none(),
            (FONS, "margin-top" | "margin-bottom") | (STYLENS, "line-height-at-least") => {
                unsigned().is_none()
            },
            _ => false,
        };
        if unmapped_length {
            rec.degraded(
                Category::ParagraphFormatting,
                Location::Document,
                Reason::NotYetSupported,
            )?;
        }
        match key {
            (STYLENS, "tab-stop-distance") => {
                if let Some(slot) = default_tab.as_deref_mut()
                    && let Some(value) = unsigned().filter(|v| *v > 0)
                {
                    *slot = Some(value);
                } else {
                    rec.degraded(
                        Category::ParagraphFormatting,
                        Location::Document,
                        Reason::NotRepresentable,
                    )?;
                }
            },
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
                p.line_spacing = if v == "normal" {
                    Some(LineSpacing::Auto(240))
                } else if let Some(percent) = v.trim().strip_suffix('%') {
                    let value = percent
                        .parse::<f64>()
                        .ok()
                        .and_then(|n| rounded_u16(n * 2.4));
                    if value.is_some_and(|(_, rounded)| rounded) {
                        rec.degraded(
                            Category::ParagraphFormatting,
                            Location::Document,
                            Reason::Rounded,
                        )?;
                    }
                    value.map(|(scaled, _)| LineSpacing::Auto(scaled))
                } else {
                    unsigned().map(LineSpacing::Exact)
                };
                if p.line_spacing.is_none() {
                    rec.degraded(
                        Category::ParagraphFormatting,
                        Location::Document,
                        Reason::NotYetSupported,
                    )?;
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
            (FONS, "orphans" | "widows") => {},
            (FONS, "background-color") => p.shading = shade(v),
            (STYLENS, "writing-mode") => p.bidi = Some(v == "rl-tb"),
            (TEXTNS, "number-lines") => p.suppress_line_numbers = Some(v == "false"),
            (FONS, "border") => {},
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
    for c in n.children().filter(Element::is_element) {
        if !c.has_tag_name((STYLENS, "tab-stops")) {
            rec.degraded(
                Category::ParagraphFormatting,
                Location::Document,
                Reason::NotYetSupported,
            )?;
            continue;
        }
        c.consume();
        for t in c.children().filter(Element::is_element) {
            if t.has_tag_name((STYLENS, "tab-stop")) {
                t.consume();
            }
            if let Some(position) = t.attribute((STYLENS, "position")).and_then(twips) {
                budget.reserve(&mut p.tabs, 1)?;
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
