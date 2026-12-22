//! Direct shape paints and individual effect-list entries.
use super::{
    ChildChange, DrawingSibling, NamespaceResolver, Node, Result, Splices, child, drawing_children,
    element_scope, invalid_property_value, percent_lexical, rewrite_scoped_properties, root,
    sppr_rank, unsupported_property,
};
use crate::backgrounds::PatternType;
use litchi_drawingml::{
    chart::edit::formatting::{Color, Fill},
    fill, lexical,
};
use quick_xml::{NsReader, events::Event};

/// Gradient colors, optional positions in thousandths of a percent, and clockwise degrees.
pub type LinearGradient = (Vec<Color>, Vec<u32>, u16);

/// Direct shape style assignments. An absent field leaves the property alone.
/// An explicit inner `None` removes only that local property.
#[derive(Clone, Debug, Default, PartialEq, Eq)]
#[non_exhaustive]
pub struct ShapeStyle {
    /// Fill opacity in thousandths of a percent.
    pub opacity: Option<Option<u32>>,
    /// Outline opacity in thousandths of a percent.
    pub line_opacity: Option<Option<u32>>,
    /// Linear shape fill.
    pub gradient: Option<Option<LinearGradient>>,
    /// Linear stroke fill.
    pub line_gradient: Option<Option<LinearGradient>>,
    /// Preset, foreground and background.
    pub pattern: Option<Option<(PatternType, Color, Color)>>,
    /// Outer shadow.
    pub shadow: Option<Option<fill::Shadow>>,
    /// Inner shadow.
    pub inner_shadow: Option<Option<fill::Shadow>>,
    /// Glow color, radius in EMU and opacity in thousandths of a percent.
    pub glow: Option<Option<(Color, u32, u32)>>,
    /// Soft edge radius in EMU.
    pub soft_edge: Option<Option<u32>>,
    /// Reflection end position in thousandths of a percent.
    pub reflection: Option<Option<u32>>,
}

fn rank(name: &[u8]) -> u8 {
    fill::EFFECT_ORDER
        .split_ascii_whitespace()
        .position(|s| s.as_bytes() == name)
        .map_or(u8::MAX, |i| i as u8)
}

impl ShapeStyle {
    fn effects(&self, old: &Self, p: &[u8], strict: bool) -> Result<Vec<ChildChange>> {
        let mut edits = Vec::new();
        let mut push = |name: &str, value: Option<String>| {
            edits.push(ChildChange {
                rank: rank(name.as_bytes()),
                bytes: value.map(String::into_bytes),
            })
        };
        for (name, shadow, prior, inner) in [
            ("outerShdw", self.shadow, old.shadow, false),
            ("innerShdw", self.inner_shadow, old.inner_shadow, true),
        ] {
            if shadow == prior {
                continue;
            }
            if let Some(value) = shadow {
                push(
                    name,
                    value
                        .map(|v| fill::shadow_xml(p, v, inner, strict))
                        .transpose()?,
                );
            }
        }
        let prefix = std::str::from_utf8(p).unwrap_or_default();
        let a = if prefix.is_empty() {
            String::new()
        } else {
            format!("{prefix}:")
        };
        if let Some(value) = self.glow
            && self.glow != old.glow
        {
            let glow = match value {
                Some((c, r, n)) => Some(format!(
                    r#"<{a}glow rad="{r}">{}</{a}glow>"#,
                    fill::effect_color(p, c, n, strict)?
                )),
                None => None,
            };
            push("glow", glow);
        }
        if let Some(value) = self.soft_edge
            && self.soft_edge != old.soft_edge
        {
            push(
                "softEdge",
                value.map(|r| format!(r#"<{a}softEdge rad="{r}"/>"#)),
            );
        }
        if let Some(value) = self.reflection
            && self.reflection != old.reflection
        {
            if value.is_some_and(|n| n > 100_000) {
                return Err(invalid_property_value("invalid reflection length"));
            }
            let percent = |n| percent_lexical(n, strict);
            push("reflection", value.map(|n| {
                let start = percent(50_000);
                let end = percent(i64::from(n));
                let sy = percent(-100_000);
                format!(r#"<{a}reflection blurRad="6350" stA="{start}" endPos="{end}" dist="0" dir="5400000" sy="{sy}" algn="bl" rotWithShape="0"/>"#)
            }));
        }
        Ok(edits)
    }

    pub(super) fn apply(
        &self,
        xml: &[u8],
        inherited: &NamespaceResolver,
        strict: bool,
    ) -> Result<Vec<u8>> {
        let mut reader = NsReader::from_reader(xml);
        *reader.resolver_mut() = inherited.clone();
        let old = if matches!(reader.read_event()?, Event::Start(_)) {
            Self::read_sppr(&reader)
        } else {
            Self::default()
        };
        let sp = root(xml)?;
        let scope = element_scope(xml, &sp, inherited)?;
        let kids = drawing_children(xml, &sp, Some(inherited))?;
        let sibling = DrawingSibling::new(xml, kids.first(), strict);
        let mut changes = Vec::new();
        let mut edits = Splices::new();
        let linear = |g: &LinearGradient, p: &[u8]| {
            fill::linear_xml(p, &g.0, &g.1, g.2, strict, false).map(String::into_bytes)
        };
        if let Some(value) = &self.gradient
            && self.gradient != old.gradient
            && (value.is_some() || child(xml, &kids, b"gradFill").is_some())
        {
            let bytes = value
                .as_ref()
                .map(|g| linear(g, sibling.prefix))
                .transpose()?
                .map(|v| sibling.bind(v))
                .transpose()?;
            changes.push(ChildChange { rank: 2, bytes });
        }
        if let Some(value) = self.pattern
            && self.pattern != old.pattern
            && (value.is_some() || child(xml, &kids, b"pattFill").is_some())
        {
            let bytes = value.map(|(kind, fg, bg)| {
                let a = DrawingSibling::new(xml, None, strict);
                let fg = fill::color_xml(b"a", fg, false);
                let bg = fill::color_xml(b"a", bg, false);
                let preset = kind.token();
                let pattern = format!(r#"<a:pattFill prst="{preset}"><a:fgClr>{fg}</a:fgClr><a:bgClr>{bg}</a:bgClr></a:pattFill>"#);
                a.bind(pattern.into_bytes())
            }).transpose()?;
            changes.push(ChildChange { rank: 2, bytes });
        }
        if let Some(value) = &self.line_gradient
            && self.line_gradient != old.line_gradient
        {
            let empty = sibling.bind(super::drawing_format::empty(sibling.prefix, "ln"))?;
            let line = child(xml, &kids, b"ln").map_or(empty.as_slice(), |n| &xml[n.span.clone()]);
            let node = root(line)?;
            if value.is_some()
                || child(
                    line,
                    &drawing_children(line, &node, Some(&scope))?,
                    b"gradFill",
                )
                .is_some()
            {
                let bytes = value
                    .as_ref()
                    .map(|g| linear(g, node.prefix(line)))
                    .transpose()?;
                let line = rewrite_scoped_properties(
                    line,
                    &[],
                    &[ChildChange { rank: 0, bytes }],
                    super::drawing_format::line_rank,
                    Some(&scope),
                )?;
                changes.push(ChildChange {
                    rank: 3,
                    bytes: Some(line),
                });
            }
        }
        let list = child(xml, &kids, b"effectLst");
        let effects = self.effects(&old, list.map_or(sibling.prefix, |n| n.prefix(xml)), strict)?;
        if self.shadow.is_some()
            || self.inner_shadow.is_some()
            || self.glow.is_some()
            || self.reflection.is_some()
            || self.soft_edge.is_some()
        {
            if child(xml, &kids, b"effectDag").is_some()
                || kids.iter().filter(|n| n.local(xml) == b"effectLst").count() > 1
            {
                return Err(unsupported_property(
                    "shape effects require a single effect list without an effect graph",
                ));
            }
            if let Some(node) = list
                && !effects.is_empty()
            {
                let bytes = rewrite_scoped_properties(
                    &xml[node.span.clone()],
                    &[],
                    &effects,
                    rank,
                    Some(&scope),
                )?;
                // An empty local list suppresses inherited effects. Drop the
                // wrapper only when the edit emptied an otherwise bare list.
                let old_list = &xml[node.span.clone()];
                if bytes != old_list
                    && bytes == super::drawing_format::empty(node.prefix(xml), "effectLst")
                {
                    edits.replace(node.span.clone(), Vec::new());
                } else {
                    edits.replace(node.span.clone(), bytes);
                }
            } else if effects.iter().any(|c| c.bytes.is_some()) {
                let list =
                    sibling.bind(super::drawing_format::empty(sibling.prefix, "effectLst"))?;
                let bytes = rewrite_scoped_properties(&list, &[], &effects, rank, Some(&scope))?;
                changes.push(ChildChange {
                    rank: 4,
                    bytes: Some(bytes),
                });
            }
        }
        let mut edited = edits.apply(xml)?;
        if !changes.is_empty() {
            edited = rewrite_scoped_properties(&edited, &[], &changes, sppr_rank, Some(inherited))?;
        }
        if self.opacity.is_none() && self.line_opacity.is_none() {
            return Ok(edited);
        }
        let mut splices = Splices::new();
        let parent = root(&edited)?;
        let children = drawing_children(&edited, &parent, Some(inherited))?;
        for (line, value) in [(false, self.opacity), (true, self.line_opacity)] {
            let Some(alpha) = value else {
                continue;
            };
            if alpha.is_some_and(|v| v > 100_000) {
                return Err(invalid_property_value("invalid opacity"));
            }
            let before = splices.0.len();
            if !line {
                opacity(&edited, &parent, inherited, alpha, strict, &mut splices)?;
            } else if let Some(ln) = child(&edited, &children, b"ln") {
                opacity(&edited, ln, &scope, alpha, strict, &mut splices)?;
            }
            if before == splices.0.len() && alpha.is_some() {
                return Err(unsupported_property(
                    "opacity requires a directly colored fill or outline",
                ));
            }
        }
        splices.apply(&edited)
    }
}

// Follow only the fill grammar. Do not descend into extensions or other colors.
fn opacity(
    xml: &[u8],
    parent: &Node,
    inherited: &NamespaceResolver,
    alpha: Option<u32>,
    strict: bool,
    changes: &mut Splices,
) -> Result<()> {
    let scope = element_scope(xml, parent, inherited)?;
    for kid in drawing_children(xml, parent, Some(inherited))? {
        match (parent.local(xml), kid.local(xml)) {
            (b"spPr" | b"ln", b"solidFill" | b"pattFill" | b"gradFill")
            | (b"pattFill", b"fgClr" | b"bgClr")
            | (b"gradFill", b"gsLst")
            | (b"gsLst", b"gs") => opacity(xml, &kid, &scope, alpha, strict, changes)?,
            (
                b"solidFill" | b"fgClr" | b"bgClr" | b"gs",
                b"srgbClr" | b"schemeClr" | b"sysClr" | b"prstClr" | b"scrgbClr" | b"hslClr",
            ) => {
                let name = super::qualified(kid.prefix(xml), "alpha");
                let bytes = alpha.map(|n| {
                    [
                        b"<",
                        &name[..],
                        b" val=\"",
                        percent_lexical(i64::from(n), strict).as_bytes(),
                        b"\"/>",
                    ]
                    .concat()
                });
                let result = rewrite_scoped_properties(
                    &xml[kid.span.clone()],
                    &[],
                    &[ChildChange { rank: 1, bytes }],
                    |n| u8::from(n == b"alpha"),
                    Some(&scope),
                )?;
                changes.replace(kid.span, result);
            },
            _ => {},
        }
    }
    Ok(())
}

impl ShapeStyle {
    /// Inspect only direct values after an opening PresentationML shape properties
    /// tag. The reader retains the parent namespace bindings and its position.
    pub fn read_sppr(reader: &NsReader<&[u8]>) -> Self {
        let mut r = reader.clone();
        r.config_mut().expand_empty_elements = true;
        let mut result = Self::default();
        result.read_children(&mut r, b"spPr");
        result
    }

    fn read_children(&mut self, r: &mut NsReader<&[u8]>, owner: &[u8]) -> Option<()> {
        use litchi_ooxml_common::xml::is_drawingml_name;
        loop {
            let (ns, event) = r.read_resolved_event().ok()?;
            let tag = match event {
                Event::Start(tag) => tag,
                Event::End(_) | Event::Eof => return Some(()),
                _ => continue,
            };
            let name = tag.local_name();
            if is_drawingml_name(&ns, tag.name(), name.as_ref()) {
                let line = owner == b"ln";
                let get = |key: &[u8]| lexical::attribute(&tag, key, tag.decoder()).ok().flatten();
                let unit = |key: &[u8]| get(key).as_deref().unwrap_or("0").parse::<u32>().ok();
                match (owner, name.as_ref()) {
                    (b"spPr", b"ln" | b"effectLst") => {
                        self.read_children(r, name.as_ref())?;
                        continue;
                    },
                    (b"spPr" | b"ln", b"gradFill") => {
                        let mut stops = Vec::new();
                        if let Some(Fill::Linear(colors, angle)) =
                            Fill::read_linear(&mut r.clone(), Some(&mut stops))
                            && stops.len() >= 2
                        {
                            let alpha = stops[0]
                                .1
                                .filter(|n| stops.iter().all(|(_, v)| *v == Some(*n)));
                            let uniform = stops
                                .iter()
                                .enumerate()
                                .all(|(i, (p, _))| *p as usize == i * 100_000 / (stops.len() - 1));
                            let positions = if uniform {
                                Vec::new()
                            } else {
                                stops.into_iter().map(|(p, _)| p).collect()
                            };
                            let gradient = Some(Some((colors, positions, angle)));
                            if line {
                                self.line_gradient = gradient;
                                self.line_opacity = alpha.map(Some);
                            } else {
                                self.gradient = gradient;
                                self.opacity = alpha.map(Some);
                            }
                        }
                    },
                    (b"spPr", b"pattFill") => {
                        if let Some(kind) = get(b"prst").and_then(|s| PatternType::from_token(&s))
                            && let Some((fg, bg, a)) = fill::read_pattern(&mut r.clone())
                        {
                            self.pattern = Some(Some((kind, fg, bg)));
                            self.opacity = a.map(Some);
                        }
                    },
                    (b"spPr" | b"ln", b"solidFill") => {
                        if let Some(a) = fill::read_opacity(&mut r.clone()) {
                            if line {
                                self.line_opacity = Some(Some(a));
                            } else {
                                self.opacity = Some(Some(a));
                            }
                        }
                    },
                    (b"effectLst", b"softEdge") => self.soft_edge = unit(b"rad").map(Some),
                    (b"effectLst", b"reflection") => {
                        self.reflection = lexical::percentage_in(
                            get(b"endPos").as_deref().unwrap_or("100%"),
                            0,
                            100_000,
                        )
                        .ok()
                        .map(|n| {
                            Some(match n {
                                0..70_000 => 50_000,
                                70_000..95_000 => 75_000,
                                _ => 100_000,
                            })
                        });
                    },
                    (b"effectLst", kind @ (b"innerShdw" | b"outerShdw" | b"glow")) => {
                        if let Some((color, alpha)) = fill::read_color(&mut r.clone()) {
                            let n = alpha.unwrap_or(100_000);
                            if kind == b"glow" {
                                self.glow = Some(Some((color, unit(b"rad")?, n)));
                            } else {
                                let v = Some(Some((
                                    color,
                                    unit(b"blurRad")?,
                                    unit(b"dist")?,
                                    unit(b"dir")?,
                                    n,
                                )));
                                if kind == b"innerShdw" {
                                    self.inner_shadow = v;
                                } else {
                                    self.shadow = v;
                                }
                            }
                        }
                    },
                    _ => {},
                }
            }
            r.read_to_end(tag.name()).ok()?;
        }
    }
}
