//! Local transform, picture crop and outline edits on a slide drawing.

use litchi_core::edit::RefusalKind;
use litchi_drawingml::line::PresetDash;
use litchi_ooxml_common::xml::attributes::BytesStartExt as _;
use quick_xml::{Reader, events::Event};

use super::{
    ChildChange, Node, Result, ShapeFill, Splices, bool_value, child, children, invalid, qualified,
    rewrite_properties, root, sppr_rank, srgb_fill,
};
use crate::Error;

/// Assignments to a drawing's local transform, crop and outline. Omitted fields
/// preserve the existing markup, including line attributes and arrowhead sizes.
#[derive(Default, Debug, Clone, Copy, PartialEq, Eq)]
pub struct DrawingFormat {
    /// Clockwise rotation, in 60,000ths of a degree.
    pub rotation: Option<i32>,
    /// Horizontal reflection.
    pub flip_h: Option<bool>,
    /// Vertical reflection.
    pub flip_v: Option<bool>,
    /// Picture crop at the left, top, right and bottom edges, in thousandths of a percent.
    pub crop: [Option<i32>; 4],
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
        if self.line_width.is_some_and(|v| v > 20_116_800)
            || self.miter_limit.is_some_and(|v| v > i32::MAX as u32)
            || self
                .crop
                .iter()
                .flatten()
                .any(|v| !(0..=100_000).contains(v))
        {
            return Err(invalid_value(
                "outline width, miter limit or crop is outside its native range",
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

    fn has_line(&self) -> bool {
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

fn empty(prefix: &[u8], name: &str) -> Vec<u8> {
    [b"<", qualified(prefix, name).as_slice(), b"/>"].concat()
}

fn line_rank(local: &[u8]) -> u8 {
    match local {
        b"noFill" | b"solidFill" | b"gradFill" | b"pattFill" => 0,
        b"prstDash" | b"custDash" => 1,
        b"round" | b"bevel" | b"miter" => 2,
        b"headEnd" => 3,
        b"tailEnd" => 4,
        _ => 5,
    }
}

fn rewrite_line(element: &[u8], prefix: &[u8], format: &DrawingFormat) -> Result<Vec<u8>> {
    let node = root(element)?;
    let kids = children(element, &node)?;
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
        };
        changes.push(ChildChange {
            rank: 0,
            bytes: Some(bytes),
        });
    }
    let miter = format.miter_limit.map(|v| v.to_string());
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
    rewrite_properties(element, &attrs, &changes, line_rank)
}

pub(super) fn shape_properties(
    element: &[u8],
    kids: &[Node],
    prefix: &[u8],
    format: &DrawingFormat,
    changes: &mut Vec<ChildChange>,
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
        let empty = empty(prefix, "ln");
        let line =
            child(element, kids, b"ln").map_or(empty.as_slice(), |ln| &element[ln.span.clone()]);
        changes.push(ChildChange {
            rank: sppr_rank(b"ln"),
            bytes: Some(rewrite_line(line, prefix, format)?),
        });
    }
    Ok(())
}

pub(super) fn crop(
    shape: &[u8],
    kids: &[Node],
    sides: &[Option<i32>; 4],
    splices: &mut Splices,
) -> Result<()> {
    let fill = child(shape, kids, b"blipFill").ok_or_else(|| {
        Error::refused(
            RefusalKind::UnsupportedTarget,
            "set_picture_crop",
            "the drawing has no picture fill",
        )
    })?;
    let fill_kids = children(shape, fill)?;
    let blip =
        child(shape, &fill_kids, b"blip").ok_or_else(|| invalid("the picture has no blip"))?;
    let existing = child(shape, &fill_kids, b"srcRect");
    let blank = empty(blip.prefix(shape), "srcRect");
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
    let mut effective = [0_i64; 4];
    for (i, key) in keys.iter().enumerate() {
        if let Some(value) = sides[i] {
            effective[i] = i64::from(value);
            continue;
        }
        if let Some(value) = tag
            .checked_attributes()
            .find_map(|a| a.ok().filter(|a| a.key.as_ref() == *key))
        {
            let s = std::str::from_utf8(&value.value)
                .map_err(|_| invalid("invalid crop percentage"))?;
            effective[i] = if let Some(s) = s.strip_suffix('%') {
                let n = s
                    .parse::<f64>()
                    .map_err(|_| invalid("invalid crop percentage"))?
                    * 1000.0;
                if !n.is_finite() || !(f64::from(i32::MIN)..=f64::from(i32::MAX)).contains(&n) {
                    return Err(invalid("invalid crop percentage"));
                }
                n.round() as i64
            } else {
                i64::from(
                    s.parse::<i32>()
                        .map_err(|_| invalid("invalid crop percentage"))?,
                )
            };
        }
    }
    if effective[0] + effective[2] >= 100_000 || effective[1] + effective[3] >= 100_000 {
        return Err(invalid_value(
            "opposite crop edges must leave some of the picture visible",
        ));
    }
    let values = sides.map(|v| v.map(|n| n.to_string()));
    let attrs: Vec<_> = keys
        .into_iter()
        .zip(&values)
        .filter_map(|(k, v)| v.as_ref().map(|s| (k, Some(s.as_bytes()))))
        .collect();
    let after = rewrite_properties(base, &attrs, &[], |_| 0)?;
    if let Some(existing) = existing {
        splices.replace(existing.span.clone(), after);
    } else {
        splices.insert(blip.span.end, after);
    }
    Ok(())
}
