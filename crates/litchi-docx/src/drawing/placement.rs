//! Local WordprocessingDrawing anchor properties, read while scanning a drawing.

use litchi_ooxml_common::xml::attributes::first_wins;
use quick_xml::events::BytesStart;

/// The stacking position Word counts from. It moves objects with the positions
/// 0 and 1 up to this one, above objects with greater positions.
pub(crate) const BOTTOM_HEIGHT: u32 = 251_658_240;
/// The distance Word keeps between two new objects.
pub(crate) const HEIGHT_STEP: u32 = 1024;

/// A floating drawing's position on one axis.
#[derive(Clone, Debug, Default, PartialEq, Eq)]
pub struct AxisPosition {
    /// The coordinate origin from the axis's `relativeFrom` attribute.
    pub relative: Option<String>,
    /// An absolute offset in English metric units.
    pub offset: Option<i64>,
    /// The relative alignment when the axis uses `wp:align`.
    pub alignment: Option<String>,
}

/// The local properties of a `wp:anchor`. Offsets and relative alignments
/// remain distinct, so an aligned object never acquires an invented offset.
#[derive(Clone, Debug, Default, PartialEq, Eq)]
pub struct FloatingPosition {
    /// The horizontal position.
    pub horizontal: AxisPosition,
    /// The vertical position.
    pub vertical: AxisPosition,
    /// The wrap element, using its Word spelling without the `wrap` prefix.
    pub wrap: Option<&'static str>,
    /// Whether the drawing is placed behind the document text.
    pub behind_text: Option<bool>,
    /// The relative stacking order.
    pub relative_height: Option<u32>,
}

pub(crate) fn attribute(element: &BytesStart<'_>, key: &[u8]) -> Option<String> {
    first_wins(element)
        .flatten()
        .find(|a| a.key.as_ref() == key)
        .and_then(|a| {
            std::str::from_utf8(&a.value)
                .ok()
                .and_then(|s| quick_xml::escape::unescape(s).ok())
                .map(|v| v.into_owned())
        })
}

#[derive(Default)]
pub(crate) struct PositionReader {
    position: Option<Box<FloatingPosition>>,
    depth: usize,
    horizontal: Option<bool>,
    offset: Option<bool>,
}

impl PositionReader {
    pub(crate) fn start(&mut self, depth: usize, element: &BytesStart<'_>) {
        let name = element.local_name();
        if name.as_ref() == b"anchor" {
            self.depth = depth;
            self.horizontal = None;
            self.offset = None;
            self.position = Some(Box::new(FloatingPosition {
                behind_text: attribute(element, b"behindDoc").and_then(|v| match v.as_str() {
                    "1" | "true" | "on" => Some(true),
                    "0" | "false" | "off" => Some(false),
                    _ => None,
                }),
                relative_height: attribute(element, b"relativeHeight").and_then(|v| v.parse().ok()),
                ..Default::default()
            }));
            return;
        }
        let Some(pos) = self.position.as_mut() else {
            return;
        };
        if depth == self.depth + 1 {
            self.horizontal = None;
            self.offset = None;
            match name.as_ref() {
                b"positionH" | b"positionV" => {
                    let horizontal = name.as_ref() == b"positionH";
                    self.horizontal = Some(horizontal);
                    let axis = if horizontal {
                        &mut pos.horizontal
                    } else {
                        &mut pos.vertical
                    };
                    axis.relative = attribute(element, b"relativeFrom");
                },
                b"wrapNone" => pos.wrap = Some("none"),
                b"wrapSquare" => pos.wrap = Some("square"),
                b"wrapTight" => pos.wrap = Some("tight"),
                b"wrapThrough" => pos.wrap = Some("through"),
                b"wrapTopAndBottom" => pos.wrap = Some("topAndBottom"),
                _ => {},
            }
        } else if depth == self.depth + 2 {
            self.offset = match name.as_ref() {
                b"posOffset" => Some(true),
                b"align" => Some(false),
                _ => None,
            };
        }
    }

    pub(crate) fn text(&mut self, depth: usize, bytes: &[u8]) {
        if depth != self.depth + 2 {
            return;
        }
        let (Some(pos), Some(horizontal), Some(offset), Ok(text)) = (
            self.position.as_mut(),
            self.horizontal,
            self.offset,
            std::str::from_utf8(bytes),
        ) else {
            return;
        };
        let axis = if horizontal {
            &mut pos.horizontal
        } else {
            &mut pos.vertical
        };
        if offset {
            axis.offset = text.trim().parse().ok();
        } else {
            axis.alignment = Some(text.trim().to_owned());
        }
    }

    pub(crate) fn take(&mut self) -> Option<Box<FloatingPosition>> {
        self.position.take()
    }
}
