//! Local transform, picture crop and outline edits on a slide drawing.

use litchi_core::edit::RefusalKind;
use litchi_drawingml::line::PresetDash;
use quick_xml::{Reader, events::Event};

use super::{
    ChildChange, DrawingSibling, Node, Result, ShapeFill, Splices, bool_value, child, invalid,
    qualified, rewrite_properties, root, sppr_rank, srgb_fill,
};
use crate::Error;

/// Assignments to a drawing's local transform, crop and outline. Omitted fields
/// preserve the existing markup, including line attributes and arrowhead sizes.
#[derive(Default, Debug, Clone, Copy, PartialEq, Eq)]
#[non_exhaustive]
pub struct DrawingFormat {
    /// Clockwise rotation, in 60,000ths of a degree.
    pub rotation: Option<i32>,
    /// Horizontal reflection.
    pub flip_h: Option<bool>,
    /// Vertical reflection.
    pub flip_v: Option<bool>,
    /// Picture crop at the left, top, right and bottom edges, in thousandths of a percent.
    pub crop: [Option<i32>; 4],
    /// Picture opacity in thousandths of a percent.
    pub opacity: Option<u32>,
    /// Brightness adjustment in thousandths of a percent.
    pub brightness: Option<i32>,
    /// Contrast adjustment in thousandths of a percent.
    pub contrast: Option<i32>,
    /// The native blip compression hint (email, screen, print, hqprint or none).
    pub compression: Option<&'static str>,
    /// Stroke color or explicit no-fill.
    pub line_fill: Option<ShapeFill>,
    /// Stroke width in EMU.
    pub line_width: Option<u32>,
    /// Preset stroke dash.
    pub dash: Option<PresetDash>,
    /// DrawingML line cap (`rnd`, `sq`, `flat`).
    pub cap: Option<&'static str>,
    /// Compound stroke arrangement (`sng`, `dbl`, `thickThin`, `thinThick`, `tri`).
    pub compound: Option<&'static str>,
    /// Stroke alignment (`ctr` or `in`).
    pub alignment: Option<&'static str>,
    /// Corner join (`round`, `bevel`, `miter`).
    pub join: Option<&'static str>,
    /// Miter join limit in thousandths of a percent.
    pub miter_limit: Option<u32>,
    /// Arrowhead styles at the start and end.
    pub ends: [Option<&'static str>; 2],
}

fn invalid_value(message: &'static str) -> Error {
    Error::refused(RefusalKind::InvalidValue, "set_drawing_format", message)
}

impl DrawingFormat {
    /// Check the numeric ranges and DrawingML tokens.
    ///
    /// # Errors
    ///
    /// Returns an error for out-of-range inputs, invalid line styles or a
    /// miter limit paired with an incompatible join.
    pub fn validate(&self) -> Result<()> {
        if self.opacity.is_some_and(|v| v > 100_000)
            || [self.brightness, self.contrast]
                .into_iter()
                .flatten()
                .any(|v| !(-100_000..=100_000).contains(&v))
            || self
                .compression
                .is_some_and(|s| !matches!(s, "email" | "screen" | "print" | "hqprint" | "none"))
        {
            return Err(invalid_value(
                "invalid picture opacity, luminance or compression",
            ));
        }
        if self.line_width.is_some_and(|v| v > 20_116_800)
            || self.miter_limit.is_some_and(|v| v > i32::MAX as u32)
        {
            return Err(invalid_value(
                "outline width or miter limit is outside its native range",
            ));
        }
        if self
            .cap
            .is_some_and(|v| !matches!(v, "rnd" | "sq" | "flat"))
            || self
                .compound
                .is_some_and(|v| !matches!(v, "sng" | "dbl" | "thickThin" | "thinThick" | "tri"))
            || self.alignment.is_some_and(|v| !matches!(v, "ctr" | "in"))
            || self
                .join
                .is_some_and(|v| !matches!(v, "round" | "bevel" | "miter"))
            || self.ends.iter().flatten().any(|v| {
                !matches!(
                    *v,
                    "none" | "triangle" | "stealth" | "diamond" | "oval" | "arrow"
                )
            })
            || (self.miter_limit.is_some() && self.join.is_some_and(|v| v != "miter"))
        {
            return Err(invalid_value("invalid or conflicting DrawingML line style"));
        }
        Ok(())
    }

    pub(super) fn has_shape_properties(&self) -> bool {
        self.rotation.is_some() || self.flip_h.is_some() || self.flip_v.is_some() || self.has_line()
    }

    pub(super) fn has_picture_properties(&self) -> bool {
        self.crop.iter().any(Option::is_some)
            || self.opacity.is_some()
            || self.brightness.is_some()
            || self.contrast.is_some()
            || self.compression.is_some()
    }

    pub(super) fn has_line(&self) -> bool {
        self.line_fill.is_some()
            || self.line_width.is_some()
            || self.dash.is_some()
            || self.cap.is_some()
            || self.compound.is_some()
            || self.alignment.is_some()
            || self.join.is_some()
            || self.miter_limit.is_some()
            || self.ends.iter().any(Option::is_some)
    }
}

pub(super) fn empty(prefix: &[u8], name: &str) -> Vec<u8> {
    [b"<", qualified(prefix, name).as_slice(), b"/>"].concat()
}

pub(super) fn line_rank(local: &[u8]) -> u8 {
    match local {
        b"noFill" | b"solidFill" | b"gradFill" | b"pattFill" => 0,
        b"prstDash" | b"custDash" => 1,
        b"round" | b"bevel" | b"miter" => 2,
        b"headEnd" => 3,
        b"tailEnd" => 4,
        _ => 5,
    }
}

pub(super) fn rewrite_line(
    element: &[u8],
    format: &DrawingFormat,
    strict: bool,
    scope: Option<&quick_xml::name::NamespaceResolver>,
) -> Result<Vec<u8>> {
    let node = root(element)?;
    let kids = super::drawing_children(element, &node, scope)?;
    let prefix = node.prefix(element);
    let width = format.line_width.map(|v| v.to_string());
    let mut attrs = Vec::new();
    for (key, value) in [
        (b"w".as_slice(), width.as_deref()),
        (b"cap", format.cap),
        (b"cmpd", format.compound),
        (b"algn", format.alignment),
    ] {
        if let Some(v) = value {
            attrs.push((key, Some(v.as_bytes())));
        }
    }
    let mut changes = Vec::new();
    if let Some(fill) = format.line_fill {
        let bytes = match fill {
            ShapeFill::None => empty(prefix, "noFill"),
            ShapeFill::Solid(c) => srgb_fill(prefix, c),
            ShapeFill::Rgba(c, alpha) => super::rgb_element(prefix, "solidFill", c, Some(alpha)),
        };
        changes.push(ChildChange {
            rank: 0,
            bytes: Some(bytes),
        });
    }
    let miter = format
        .miter_limit
        .map(|v| super::percent_lexical(i64::from(v), strict));
    for (name, attr) in [
        (
            format.dash.map(|_| "prstDash"),
            format.dash.map(|v| ("val", v.as_str())),
        ),
        (
            format.join.or(format.miter_limit.map(|_| "miter")),
            miter.as_deref().map(|v| ("lim", v)),
        ),
        (
            format.ends[0].map(|_| "headEnd"),
            format.ends[0].map(|v| ("type", v)),
        ),
        (
            format.ends[1].map(|_| "tailEnd"),
            format.ends[1].map(|v| ("type", v)),
        ),
    ] {
        if let Some(name) = name {
            let empty = empty(prefix, name);
            let base = child(element, &kids, name.as_bytes())
                .map_or(empty.as_slice(), |c| &element[c.span.clone()]);
            let bytes = match attr {
                Some((key, value)) => rewrite_properties(
                    base,
                    &[(key.as_bytes(), Some(value.as_bytes()))],
                    &[],
                    |_| 0,
                )?,
                None => base.to_vec(),
            };
            changes.push(ChildChange {
                rank: line_rank(name.as_bytes()),
                bytes: Some(bytes),
            });
        }
    }
    super::rewrite_scoped_properties(element, &attrs, &changes, line_rank, scope)
}

pub(super) fn shape_properties(
    element: &[u8],
    kids: &[Node],
    sibling: &DrawingSibling<'_>,
    format: &DrawingFormat,
    strict: bool,
    changes: &mut Vec<ChildChange>,
    scope: &quick_xml::name::NamespaceResolver,
) -> Result<()> {
    let rot = format.rotation.map(|v| v.to_string());
    if rot.is_some() || format.flip_h.is_some() || format.flip_v.is_some() {
        let xfrm = child(element, kids, b"xfrm").ok_or_else(|| {
            Error::refused(
                RefusalKind::UnsupportedTarget,
                "set_drawing_format",
                "the drawing inherits its transform",
            )
        })?;
        let mut attrs = Vec::new();
        for (key, value) in [
            (b"rot".as_slice(), rot.as_deref().map(str::as_bytes)),
            (b"flipH", format.flip_h.map(bool_value)),
            (b"flipV", format.flip_v.map(bool_value)),
        ] {
            if let Some(value) = value {
                attrs.push((key, Some(value)));
            }
        }
        changes.push(ChildChange {
            rank: sppr_rank(b"xfrm"),
            bytes: Some(rewrite_properties(
                &element[xfrm.span.clone()],
                &attrs,
                &[],
                |_| 0,
            )?),
        });
    }
    if format.has_line() {
        let empty = sibling.bind(empty(sibling.prefix, "ln"))?;
        let line =
            child(element, kids, b"ln").map_or(empty.as_slice(), |ln| &element[ln.span.clone()]);
        changes.push(ChildChange {
            rank: sppr_rank(b"ln"),
            bytes: Some(rewrite_line(line, format, strict, Some(scope))?),
        });
    }
    Ok(())
}

pub(super) fn crop(
    shape: &[u8],
    kids: &[Node],
    sides: &[Option<i32>; 4],
    strict: bool,
    splices: &mut Splices,
    inherited: &quick_xml::name::NamespaceResolver,
) -> Result<()> {
    let fill = child(shape, kids, b"blipFill").ok_or_else(|| {
        Error::refused(
            RefusalKind::UnsupportedTarget,
            "set_picture_crop",
            "the drawing has no picture fill",
        )
    })?;
    let fill_kids = super::drawing_children(shape, fill, Some(inherited))?;
    let blip =
        child(shape, &fill_kids, b"blip").ok_or_else(|| invalid("the picture has no blip"))?;
    let existing = child(shape, &fill_kids, b"srcRect");
    let sibling = DrawingSibling::new(shape, Some(blip), strict);
    let blank = sibling.bind(empty(sibling.prefix, "srcRect"))?;
    let base = existing.map_or(blank.as_slice(), |rect| &shape[rect.span.clone()]);
    let mut reader = Reader::from_reader(base);
    let tag = match reader
        .read_event()
        .map_err(|_| invalid("invalid picture crop"))?
    {
        Event::Empty(tag) | Event::Start(tag) => tag,
        _ => return Err(invalid("invalid picture crop element")),
    };
    let keys = [b"l".as_slice(), b"t", b"r", b"b"];
    // A source may already have an empty visible area. Preserve an equivalent
    // assignment before checking whether a newly requested crop is usable.
    let mut current = [None; 4];
    let mut unchanged = existing.is_some();
    for (i, key) in keys.iter().enumerate() {
        let text = litchi_ooxml_common::xml::unqualified_attribute_value(&tag, key, tag.decoder())?;
        current[i] = match text {
            Some(v) => litchi_drawingml::color::parse_scaled(&v, "picture crop").ok(),
            None => Some(0),
        };
        if sides[i].is_some() && sides[i] != current[i] {
            unchanged = false;
        }
    }
    if unchanged {
        return Ok(());
    }
    let mut effective = [0_i64; 4];
    for i in 0..4 {
        effective[i] = i64::from(
            sides[i]
                .or(current[i])
                .ok_or_else(|| invalid_value("invalid picture crop"))?,
        );
    }
    if effective[0] + effective[2] >= 100_000 || effective[1] + effective[3] >= 100_000 {
        return Err(invalid_value(
            "opposite crop edges must leave some of the picture visible",
        ));
    }
    let values = sides.map(|v| v.map(|n| super::percent_lexical(i64::from(n), strict)));
    let mut attrs = Vec::new();
    for ((key, requested), side) in keys.into_iter().zip(&values).zip(sides) {
        if let Some(requested) = requested {
            if existing.is_some()
                && *side == Some(0)
                && litchi_ooxml_common::xml::unqualified_attribute_value(&tag, key, tag.decoder())?
                    .is_none()
            {
                continue;
            }
            attrs.push((key, Some(requested.as_bytes())));
        }
    }
    let after = rewrite_properties(base, &attrs, &[], |_| 0)?;
    if let Some(existing) = existing {
        splices.replace(existing.span.clone(), after);
    } else {
        splices.insert(blip.span.end, after);
    }
    Ok(())
}

/// A blip's ordered effects. Editing a scalar keeps other effects in their
/// original positions. Newly created effects precede the extension list.
pub(super) fn image(
    shape: &[u8],
    kids: &[Node],
    format: &DrawingFormat,
    strict: bool,
    splices: &mut Splices,
    inherited: &quick_xml::name::NamespaceResolver,
) -> Result<()> {
    let fill = child(shape, kids, b"blipFill").ok_or_else(|| {
        Error::refused(
            RefusalKind::UnsupportedTarget,
            "set_picture_format",
            "the drawing has no picture fill",
        )
    })?;
    let fill_kids = super::drawing_children(shape, fill, Some(inherited))?;
    let blip =
        child(shape, &fill_kids, b"blip").ok_or_else(|| invalid("picture fill has no blip"))?;
    let raw = &shape[blip.span.clone()];
    let node = root(raw)?;
    let fill_scope = super::element_scope(shape, fill, inherited)?;
    let kids = super::drawing_children(raw, &node, Some(&fill_scope))?;
    let mut updated = Splices::new();
    let mut new_effects = Vec::new();
    let amounts = [
        format
            .opacity
            .map(|v| super::percent_lexical(i64::from(v), strict)),
        format
            .brightness
            .map(|v| super::percent_lexical(i64::from(v), strict)),
        format
            .contrast
            .map(|v| super::percent_lexical(i64::from(v), strict)),
    ];
    let mut lum = Vec::new();
    for (key, v) in [
        (b"bright".as_slice(), &amounts[1]),
        (b"contrast", &amounts[2]),
    ] {
        if let Some(v) = v {
            lum.push((key, Some(v.as_bytes())));
        }
    }
    let opacity: Vec<_> = amounts[0]
        .as_ref()
        .map(|s| (b"amt".as_slice(), Some(s.as_bytes())))
        .into_iter()
        .collect();
    for (name, attrs) in [("alphaModFix", opacity), ("lum", lum)] {
        if attrs.is_empty() {
            continue;
        }
        let mut matches = kids.iter().filter(|c| c.local(raw) == name.as_bytes());
        let current = matches.next();
        if matches.next().is_some() {
            return Err(Error::refused(
                RefusalKind::UnsupportedContent,
                "set_picture_format",
                "the blip has multiple matching effects",
            ));
        }
        if let Some(c) = current {
            updated.replace(
                c.span.clone(),
                rewrite_properties(&raw[c.span.clone()], &attrs, &[], |_| 0)?,
            );
        } else {
            new_effects.extend_from_slice(&rewrite_properties(
                &empty(node.prefix(raw), name),
                &attrs,
                &[],
                |_| 0,
            )?);
        }
    }
    let attrs: Vec<_> = format
        .compression
        .map(|s| (b"cstate".as_slice(), Some(s.as_bytes())))
        .into_iter()
        .collect();
    if node.empty && !new_effects.is_empty() {
        let mut result = super::rewrite_start_tag(raw, &attrs, false)?;
        result.extend_from_slice(&new_effects);
        result.extend_from_slice(b"</");
        result.extend_from_slice(node.qname(raw));
        result.push(b'>');
        splices.replace(blip.span.clone(), result);
    } else {
        if !attrs.is_empty() {
            updated.replace(
                0..node.open_end,
                super::rewrite_start_tag(&raw[..node.open_end], &attrs, node.empty)?,
            );
        }
        if !new_effects.is_empty() {
            updated.insert(
                child(raw, &kids, b"extLst").map_or(node.close_start, |n| n.span.start),
                new_effects,
            );
        }
        splices.replace(blip.span.clone(), updated.apply(raw)?);
    }
    Ok(())
}
