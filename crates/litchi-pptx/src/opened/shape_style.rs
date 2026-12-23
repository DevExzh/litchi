//! Direct shape paints and individual effect-list entries.
use super::{
    ChildChange, DrawingSibling, NamespaceResolver, Node, Result, Splices, child, drawing_children,
    element_scope, invalid_property_value, percent_lexical, rewrite_scoped_properties, root,
    sppr_rank,
};
use crate::backgrounds::PatternType;
use litchi_drawingml::{chart::edit::formatting::Color, fill};

fn unsupported(key: &'static str, message: &'static str) -> crate::Error {
    crate::Error::refused(
        litchi_core::edit::RefusalKind::UnsupportedProperty,
        key,
        message,
    )
}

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

impl<'a> super::TextProperties<'a> {
    /// Set direct fills, opacity and individual effects on an automatic shape.
    #[must_use]
    pub const fn with_shape_style(mut self, style: &'a ShapeStyle) -> Self {
        self.style = Some(style);
        self
    }

    pub(super) fn validate_paint(&self) -> Result<()> {
        if let Some(style) = self.style
            && ((self.shape_fill.is_some()
                && (matches!(style.gradient, Some(Some(_)))
                    || matches!(style.pattern, Some(Some(_)))))
                || (matches!(style.gradient, Some(Some(_)))
                    && matches!(style.pattern, Some(Some(_))))
                || (self.drawing.line_fill.is_some()
                    && matches!(style.line_gradient, Some(Some(_)))))
        {
            return Err(invalid_property_value(
                "choose one fill per shape or outline",
            ));
        }
        Ok(())
    }
}

fn rank(name: &[u8]) -> u8 {
    fill::EFFECT_ORDER
        .split_ascii_whitespace()
        .position(|s| s.as_bytes() == name)
        .map_or(u8::MAX, |i| i as u8)
}

// These attributes affect how PowerPoint maps a paint onto its owner.
// They are independent of the stops and physical distances in the edit.
fn preserve_mapping(old: &[u8], mut new: Vec<u8>, gradient: bool) -> Result<Vec<u8>> {
    let mut edits = Splices::new();
    let mut retain = |source: &[u8], target: &Node, key: &[u8]| -> Result<()> {
        let value = super::element_attribute(source, key)?;
        let valid = match (key, value.as_deref()) {
            (b"algn", Some("tl" | "t" | "tr" | "l" | "ctr" | "r" | "bl" | "b" | "br")) => true,
            (b"scaled" | b"rotWithShape", Some(v)) => {
                litchi_drawingml::lexical::boolean(v).is_some()
            },
            (b"scaled", None) => true,
            _ => false,
        };
        if valid {
            let span = target.span.start..target.open_end;
            let tag = super::rewrite_start_tag(
                &new[span.clone()],
                &[(key, value.as_deref().map(str::as_bytes))],
                target.empty,
            )?;
            edits.replace(span, tag);
        }
        Ok(())
    };
    let target = root(&new)?;
    if gradient {
        retain(old, &target, b"rotWithShape")?;
        if let Some(from) = child(old, &super::children(old, &root(old)?)?, b"lin")
            && let Some(to) = child(&new, &super::children(&new, &target)?, b"lin")
        {
            retain(&old[from.span.clone()], to, b"scaled")?;
        }
    } else {
        retain(old, &target, b"algn")?;
    }
    if !edits.0.is_empty() {
        new = edits.apply(&new)?;
    }
    Ok(new)
}

impl ShapeStyle {
    fn effects(&self, p: &[u8], strict: bool) -> Result<Vec<ChildChange>> {
        let mut edits = Vec::new();
        let mut push = |name: &str, value: Option<String>| {
            edits.push(ChildChange {
                rank: rank(name.as_bytes()),
                bytes: value.map(String::into_bytes),
            })
        };
        for (name, shadow, inner) in [
            ("outerShdw", self.shadow, false),
            ("innerShdw", self.inner_shadow, true),
        ] {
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
        if let Some(value) = self.glow {
            let glow = match value {
                Some((c, r, n)) => Some(format!(
                    r#"<{a}glow rad="{r}">{}</{a}glow>"#,
                    fill::effect_color(p, c, n, strict)?
                )),
                None => None,
            };
            push("glow", glow);
        }
        if let Some(value) = self.soft_edge {
            push(
                "softEdge",
                value.map(|r| format!(r#"<{a}softEdge rad="{r}"/>"#)),
            );
        }
        if let Some(value) = self.reflection {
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
        let sp = root(xml)?;
        let scope = element_scope(xml, &sp, inherited)?;
        let kids = drawing_children(xml, &sp, Some(inherited))?;
        let sibling = DrawingSibling::new(xml, kids.first(), strict);
        let mut changes = Vec::new();
        let mut edits = Splices::new();
        let linear = |g: &LinearGradient, p: &[u8], owner: &[u8], children: &[Node]| {
            let bytes = fill::linear_xml(p, &g.0, &g.1, g.2, strict, false)?.into_bytes();
            match child(owner, children, b"gradFill") {
                Some(n) => preserve_mapping(&owner[n.span.clone()], bytes, true),
                None => Ok(bytes),
            }
        };
        if let Some(value) = &self.gradient
            && !matches!(self.pattern, Some(Some(_)))
            && (value.is_some() || child(xml, &kids, b"gradFill").is_some())
        {
            let bytes = value
                .as_ref()
                .map(|g| linear(g, sibling.prefix, xml, &kids))
                .transpose()?
                .map(|v| sibling.bind(v))
                .transpose()?;
            changes.push(ChildChange { rank: 2, bytes });
        }
        if let Some(value) = self.pattern
            && !matches!(self.gradient, Some(Some(_)))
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
        if let Some(value) = &self.line_gradient {
            let empty = sibling.bind(super::drawing_format::empty(sibling.prefix, "ln"))?;
            let line = child(xml, &kids, b"ln").map_or(empty.as_slice(), |n| &xml[n.span.clone()]);
            let node = root(line)?;
            let line_kids = drawing_children(line, &node, Some(&scope))?;
            if value.is_some() || child(line, &line_kids, b"gradFill").is_some() {
                let bytes = value
                    .as_ref()
                    .map(|g| linear(g, node.prefix(line), line, &line_kids))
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
        let mut effects = self.effects(list.map_or(sibling.prefix, |n| n.prefix(xml)), strict)?;
        if !effects.is_empty() {
            if child(xml, &kids, b"effectDag").is_some()
                || kids.iter().filter(|n| n.local(xml) == b"effectLst").count() > 1
            {
                let key = if self.shadow.is_some() {
                    "shadow"
                } else if self.inner_shadow.is_some() {
                    "innerShadow"
                } else if self.glow.is_some() {
                    "glow"
                } else if self.reflection.is_some() {
                    "reflection"
                } else {
                    "softEdge"
                };
                return Err(unsupported(
                    key,
                    "shape effects require a single effect list without an effect graph",
                ));
            }
            if let Some(node) = list {
                if let Some(change) = effects.iter_mut().find(|e| e.rank == rank(b"outerShdw"))
                    && let Some(bytes) = change.bytes.take()
                {
                    let old = drawing_children(xml, node, Some(&scope))?;
                    change.bytes = Some(match child(xml, &old, b"outerShdw") {
                        Some(n) => preserve_mapping(&xml[n.span.clone()], bytes, false)?,
                        None => bytes,
                    });
                }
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
                return Err(unsupported(
                    if line { "lineOpacity" } else { "opacity" },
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
