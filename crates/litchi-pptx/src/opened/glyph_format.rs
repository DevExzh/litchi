//! Fill and outline of the glyphs of a run.
use super::drawing_format::{empty, line_rank};
use super::shape_style::LinearGradient;
use super::{ChildChange, Node, Result, child, element_attribute, root};
use litchi_drawingml::chart::edit::formatting::Color;
use litchi_drawingml::fill;
use litchi_ooxml_common::xml::attributes::BytesStartExt as _;
use quick_xml::name::NamespaceResolver;

/// Fill and outline of the glyphs. An absent field leaves the property alone.
#[derive(Debug, Clone, Default, PartialEq, Eq)]
#[non_exhaustive]
pub struct GlyphFormat {
    /// A fill other than one color: a linear gradient, or `None` for no fill
    /// (`a:noFill`). Do not combine it with a color assignment.
    pub fill: Option<Option<LinearGradient>>,
    /// Changes to the outline. Assigning `None` removes it.
    pub outline: Option<Option<GlyphOutline>>,
}

/// Changes to the outline of the glyphs. An absent field leaves the property
/// alone, an inner `None` removes it.
#[derive(Debug, Clone, Copy, Default, PartialEq, Eq)]
#[non_exhaustive]
pub struct GlyphOutline {
    /// Line width in EMU.
    pub width: Option<Option<u32>>,
    /// Color, and opacity in thousandths of a percent.
    pub color: Option<Option<(Color, Option<u32>)>>,
}

impl GlyphFormat {
    /// The change of the run properties `xml` that `gradient`, or no fill,
    /// makes.
    pub(super) fn fill_change(
        gradient: Option<&LinearGradient>,
        xml: &[u8],
        prefix: &[u8],
        strict: bool,
    ) -> Result<ChildChange> {
        let bytes = match gradient {
            None => empty(prefix, "noFill"),
            Some(gradient) => {
                let bytes =
                    fill::linear_xml(prefix, &gradient.0, &gradient.1, gradient.2, strict, false)?
                        .into_bytes();
                let node = root(xml)?;
                match child(xml, &super::children(xml, &node)?, b"gradFill") {
                    Some(old) => {
                        fill::direct::preserve_mapping(&xml[old.span.clone()], bytes, true)?
                    },
                    None => bytes,
                }
            },
        };
        Ok(ChildChange {
            rank: 1,
            bytes: Some(bytes),
        })
    }
}

impl GlyphOutline {
    /// Rewrite the `a:ln` of the run properties `xml`, `None` to remove it.
    pub(super) fn change(
        outline: Option<Self>,
        xml: &[u8],
        prefix: &[u8],
        strict: bool,
        scope: Option<&NamespaceResolver>,
    ) -> Result<ChildChange> {
        let Some(outline) = outline else {
            return Ok(ChildChange {
                rank: 0,
                bytes: None,
            });
        };
        let node = root(xml)?;
        let kids = super::drawing_children(xml, &node, scope)?;
        let fresh = empty(prefix, "ln");
        let old =
            child(xml, &kids, b"ln").map_or(fresh.as_slice(), |n: &Node| &xml[n.span.clone()]);
        let width = outline.width.map(|w| w.map(|w| w.to_string()));
        let mut attributes: Vec<(&[u8], Option<&[u8]>)> = Vec::new();
        if let Some(width) = &width
            && element_attribute(old, b"w")?.as_deref().map(str::trim) != width.as_deref()
        {
            attributes.push((b"w", width.as_deref().map(str::as_bytes)));
        }
        let prefix = root(old)?.prefix(old);
        let mut changes = Vec::new();
        if let Some(color) = outline.color {
            let bytes = match color {
                Some((color, alpha)) => {
                    let color = match alpha {
                        Some(alpha) => fill::effect_color(prefix, color, alpha, strict)?,
                        None => fill::color_xml(prefix, color, false),
                    };
                    let name = super::qualified(prefix, "solidFill");
                    Some(
                        [
                            b"<",
                            name.as_slice(),
                            b">",
                            color.as_bytes(),
                            b"</",
                            &name,
                            b">",
                        ]
                        .concat(),
                    )
                },
                None => None,
            };
            changes.push(ChildChange { rank: 0, bytes });
        }
        let new = super::rewrite_scoped_properties(old, &attributes, &changes, line_rank, scope)?;
        // An outline that loses its last part goes as a whole.
        let bare = |xml: &[u8]| -> Result<bool> {
            let node = root(xml)?;
            let tag = super::guard::tag(xml, &node)?;
            Ok(tag.unchecked_attributes().next().is_none()
                && super::children(xml, &node)?.is_empty())
        };
        let clears = outline.width == Some(None) || outline.color == Some(None);
        let gone = clears && bare(&new)? && (old == fresh.as_slice() || !bare(old)?);
        Ok(ChildChange {
            rank: 0,
            bytes: (!gone).then_some(new),
        })
    }
}
