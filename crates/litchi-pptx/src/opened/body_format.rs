//! Source-preserving changes to the properties of a DrawingML text body.

use super::{ChildChange, Result, child, qualified, rewrite_properties, root};
use litchi_drawingml::geom::TextPreset;
use litchi_drawingml::text::{Anchor, Autofit, Columns, Direction, Wrap};

/// Local text frame edits. An absent field preserves its source value.
#[derive(Debug, Clone, Copy, Default, PartialEq, Eq)]
#[non_exhaustive]
pub struct TextFrameFormat {
    /// Vertical anchor. Assigning `None` clears the override.
    pub anchor: Option<Option<Anchor>>,
    /// Orientation of the text in its frame.
    pub direction: Option<Option<Direction>>,
    /// Wrapping inside a shape or table cell's text body.
    pub wrap: Option<Option<Wrap>>,
    /// Number of text columns.
    pub columns: Option<Option<Columns>>,
    /// Left, top, right and bottom text insets, in EMU.
    pub insets: Option<Option<[i32; 4]>>,
    /// Autofit choice. Selecting normal autofit preserves existing scale attributes.
    pub autofit: Option<Option<Autofit>>,
    /// Normal-autofit font scale, in thousandths of a percent.
    pub font_scale: Option<Option<u32>>,
    /// Normal-autofit line space reduction, in thousandths of a percent.
    pub line_reduction: Option<Option<u32>>,
    /// Preset shape the text follows. Another preset drops the adjustments
    /// of the current one.
    pub warp: Option<Option<TextPreset>>,
}

impl TextFrameFormat {
    /// Check the scale ranges and the compatibility of an explicit autofit choice.
    ///
    /// # Errors
    ///
    /// Returns an error for an invalid scale or conflicting autofit settings.
    pub fn validate(&self) -> Result<()> {
        if self
            .font_scale
            .flatten()
            .is_some_and(|n| !(1000..=100_000).contains(&n))
            || self
                .line_reduction
                .flatten()
                .is_some_and(|n| n > 13_200_000)
        {
            return Err(super::invalid_property_value(
                "font scale must be 1–100 percent and line space reduction 0–13200 percent",
            ));
        }
        if (self.font_scale.flatten().is_some() || self.line_reduction.flatten().is_some())
            && self
                .autofit
                .is_some_and(|value| value != Some(Autofit::Normal))
        {
            return Err(super::invalid_property_value(
                "font scale and line space reduction require normal autofit",
            ));
        }
        Ok(())
    }
}

fn rank(local: &[u8]) -> u8 {
    match local {
        b"prstTxWarp" => 0,
        b"noAutofit" | b"spAutoFit" | b"normAutofit" => 1,
        b"scene3d" => 2,
        b"sp3d" | b"flatTx" => 3,
        _ => 4,
    }
}

pub(super) fn rewrite(
    element: &[u8],
    format: &TextFrameFormat,
    strict: bool,
    scope: Option<&quick_xml::name::NamespaceResolver>,
) -> Result<Vec<u8>> {
    let node = root(element)?;
    let kids = super::drawing_children(element, &node, scope)?;
    let prefix = node.prefix(element);
    let mut attrs: Vec<(&[u8], Option<&[u8]>)> = Vec::new();
    let cols = format.columns.map(|v| v.map(|v| v.get().to_string()));
    if let Some(ref value) = cols {
        attrs.push((b"numCol", value.as_deref().map(str::as_bytes)));
    }
    let insets = format
        .insets
        .map(|v| v.map(|sides| sides.map(|v| v.to_string())));
    if let Some(ref values) = insets {
        let keys = [b"lIns".as_slice(), b"tIns", b"rIns", b"bIns"];
        // An authored inset vector reports the default on unspecified sides.
        let defaults = [91440, 45720, 91440, 45720];
        let existing = keys
            .map(|key| super::element_attribute(element, key))
            .into_iter()
            .collect::<Result<Vec<_>>>()?;
        let any = existing.iter().any(Option::is_some);
        for (i, key) in keys.into_iter().enumerate() {
            if any
                && existing[i].is_none()
                && format.insets.flatten().is_some_and(|v| v[i] == defaults[i])
            {
                continue;
            }
            attrs.push((key, values.as_ref().map(|sides| sides[i].as_bytes())));
        }
    }
    for (key, value) in [
        (
            b"anchor".as_slice(),
            format.anchor.map(|v| v.map(Anchor::token)),
        ),
        (b"vert", format.direction.map(|v| v.map(Direction::token))),
        (b"wrap", format.wrap.map(|v| v.map(Wrap::token))),
    ] {
        if let Some(value) = value {
            attrs.push((key, value.map(str::as_bytes)));
        }
    }
    let mut changes = Vec::new();
    if let Some(warp) = format.warp {
        let bytes = match (warp, child(element, &kids, b"prstTxWarp")) {
            (None, _) => None,
            (Some(warp), Some(old))
                if super::element_attribute(&element[old.span.clone()], b"prst")?
                    .is_some_and(|name| name.trim() == warp.token()) =>
            {
                Some(element[old.span.clone()].to_vec())
            },
            (Some(warp), _) => {
                let name = qualified(prefix, "prstTxWarp");
                let guides = qualified(prefix, "avLst");
                Some(
                    [
                        b"<",
                        name.as_slice(),
                        b" prst=\"",
                        warp.token().as_bytes(),
                        b"\"><",
                        &guides,
                        b"/></",
                        &name,
                        b">",
                    ]
                    .concat(),
                )
            },
        };
        changes.push(ChildChange { rank: 0, bytes });
    }
    let normal = child(element, &kids, b"normAutofit");
    let scaling =
        format.font_scale.flatten().is_some() || format.line_reduction.flatten().is_some();
    let has_scale_edit = format.font_scale.is_some() || format.line_reduction.is_some();
    let choice = format.autofit.or_else(|| {
        (scaling || (normal.is_some() && has_scale_edit)).then_some(Some(Autofit::Normal))
    });
    if let Some(choice) = choice {
        let bytes = match choice {
            None => None,
            Some(fit) => {
                let local = match fit {
                    Autofit::None => "noAutofit",
                    Autofit::Shape => "spAutoFit",
                    Autofit::Normal => "normAutofit",
                };
                let name = qualified(prefix, local);
                let empty = [b"<", name.as_slice(), b"/>"].concat();
                let current = child(element, &kids, local.as_bytes())
                    .map_or(empty.as_slice(), |n| &element[n.span.clone()]);
                let mut attributes = Vec::new();
                let scales = [
                    (b"fontScale".as_slice(), format.font_scale),
                    (b"lnSpcReduction", format.line_reduction),
                ]
                .map(|(key, v)| {
                    (
                        key,
                        v.map(|v| v.map(|n| super::percent_lexical(i64::from(n), strict))),
                    )
                });
                if fit == Autofit::Normal {
                    for (key, value) in &scales {
                        if let Some(value) = value {
                            attributes.push((*key, value.as_deref().map(str::as_bytes)));
                        }
                    }
                }
                Some(if attributes.is_empty() {
                    current.to_vec()
                } else {
                    rewrite_properties(current, &attributes, &[], |_| 0)?
                })
            },
        };
        changes.push(ChildChange { rank: 1, bytes });
    }
    super::rewrite_scoped_properties(element, &attrs, &changes, rank, scope)
}
