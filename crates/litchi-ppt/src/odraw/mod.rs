//! `PowerPoint` projections over format-neutral `OfficeArt` shapes.
//!
//! [MS-ODRAW] deliberately leaves `ClientData` and `ClientTextbox` payloads
//! to the host application. Keeping their interpretation here prevents the
//! shared drawing crate from acquiring a `PowerPoint` dependency while giving
//! PPT callers a concise, typed shape API.

// PowerPoint retains the 0x00ff tag even when a picture slot is vacant.
pub(crate) const EMPTY_FBSE: [u8; 36] = {
    let mut bytes = [0; 36];
    bytes[18] = 0xff;
    bytes
};

mod codec;
mod model;
mod package;

#[cfg(test)]
mod tests;

pub use codec::{anchor, parse, parse_drawing, text_from_drawing, text_from_textbox};
pub use litchi_odraw::image::LimitKind as ImageLimitKind;
/// The typed `OfficeArt` property tables a [`Shape`] carries
/// ([`Shape::props`]), for callers that read fill, line, geometry and text
/// layout properties without depending on the drawing crate.
pub use litchi_odraw::prop;
pub use litchi_odraw::shape::{Bounds, Flags, Kind, Native, Shape};
pub use litchi_odraw::{Container, Error, LimitKind, Limits, Record, RecordKind};
pub(crate) use model::ShapeLimitsExt;
pub use model::{Anchor, Drawing, FrameKind, Placeholder, ShapeExt};

pub(crate) use codec::{
    TextRecords, limits_for_source, logical_anchor, powerpoint12_shape_metadata, shape_labels,
    shape_text_from_payload, text_from_slide_drawing, text_from_textbox_payload_bounded, textbox,
    textbox_text_records, utf16z_string, validate_host_framing,
};
