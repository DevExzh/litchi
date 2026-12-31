//! One source-ordered axis for objects in all stories, including empty cells.

use crate::extract::{Content, package};
use crate::node::{Value, spec::PropSpec};
use crate::value::{Length, LengthSpec, ValueType};
use crate::{Code, Error, Result};
use litchi_rtf::{EmbeddedObject, ObjectKind, Package};

pub(super) static PROPS: &[PropSpec] = &[
    PropSpec::new("objectType", ValueType::Text),
    PropSpec::new("progId", ValueType::Text),
    PropSpec::new("name", ValueType::Text),
    PropSpec::new("linked", ValueType::Bool),
    PropSpec::new("width", ValueType::Length(LengthSpec::EXTENT)),
    PropSpec::new("height", ValueType::Length(LengthSpec::EXTENT)),
    PropSpec::new("fileSize", ValueType::Int),
];

fn linked(object: &EmbeddedObject<'_>) -> bool {
    matches!(object.kind, ObjectKind::Link | ObjectKind::AutoLink)
        || object.link_self
        || object.data.get(4..8) == Some(&1u32.to_le_bytes())
}

fn extent(
    goal: i32,
    start: Option<i32>,
    end: Option<i32>,
    scale: Option<i32>,
) -> Option<Value<'static>> {
    let span =
        i64::from(goal) - i64::from(start.unwrap_or_default()) - i64::from(end.unwrap_or_default());
    let twips = i32::try_from(span.checked_mul(i64::from(scale.unwrap_or(100)))? / 100).ok()?;
    (goal > 0 && twips > 0).then(|| Value::Length(Length::from_twips(twips)))
}

pub(super) fn value<'a>(doc: &'a Package, index: usize, key: usize) -> Option<Value<'a>> {
    let o = doc.ole_object(index)?;
    let header = || o.ole_header().filter(|h| h.format_id == 2 && !linked(o));
    Some(match key {
        0 => Value::Text("ole".into()),
        1 if !o.class_name.is_empty() => Value::Text(o.class_name.as_ref().into()),
        1 => Value::Text(std::str::from_utf8(header()?.class_name).ok()?.into()),
        2 if !o.name.is_empty() => Value::Text(o.name.as_ref().into()),
        2 => {
            let h = header()?;
            if h.is_compound_file() || !h.class_name.eq_ignore_ascii_case(b"Package") {
                return None;
            }
            Value::Text(package::native_body(h.native_data)?.1.into())
        },
        3 => Value::Bool(linked(o)),
        4 => return extent(o.width, o.crop_left, o.crop_right, o.scale_x),
        5 => return extent(o.height, o.crop_top, o.crop_bottom, o.scale_y),
        6 => Value::Int(i64::try_from(header()?.native_data.len()).ok()?),
        _ => return None,
    })
}

pub(super) fn content(doc: &Package, index: usize) -> Result<Option<Content>> {
    let invalid = || {
        Error::new(
            Code::CorruptFile,
            "cannot read the RTF object's native file. Save a new copy in Word and retry",
        )
    };
    let object = doc.ole_object(index).ok_or_else(invalid)?;
    if linked(object) || object.data.is_empty() {
        return Ok(None);
    }
    let h = object
        .ole_header()
        .filter(|h| h.format_id == 2)
        .ok_or_else(invalid)?;
    if !h.is_compound_file() && h.class_name.eq_ignore_ascii_case(b"Package") {
        // In OLE 1 the header already supplied the outer stream length.
        let (bytes, name) = package::native_body(h.native_data).ok_or_else(invalid)?;
        return Ok(Some(Content::new(bytes.to_vec(), Some(&name))));
    }
    package::unpack(Content::new(h.native_data.to_vec(), None)).map(Some)
}
