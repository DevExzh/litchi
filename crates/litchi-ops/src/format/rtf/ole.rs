//! One source-ordered axis for objects in all stories, including empty cells.

use super::Rtf;
use crate::extract::{Content, package};
use crate::node::{Value, spec::PropSpec};
use crate::value::{Length, LengthSpec, ValueType};
use crate::{Code, Error, Result};
use litchi_rtf::{EmbeddedObject, ObjectKind};
use std::sync::OnceLock;

pub(super) static PROPS: &[PropSpec] = &[
    PropSpec::new("objectType", ValueType::Text),
    PropSpec::new("progId", ValueType::Text),
    PropSpec::new("name", ValueType::Text),
    PropSpec::new("linked", ValueType::Bool),
    PropSpec::new("display", ValueType::Text),
    PropSpec::new("width", ValueType::Length(LengthSpec::EXTENT)),
    PropSpec::new("height", ValueType::Length(LengthSpec::EXTENT)),
    PropSpec::new("fileSize", ValueType::Int),
];

pub(super) type Descriptions = OnceLock<Vec<OnceLock<Description>>>;

#[derive(Clone, Default)]
pub(super) struct Description {
    name: Option<String>,
    linked: bool,
    icon: Option<bool>,
    size: Option<u64>,
}

fn description<'a>(
    doc: &'a Rtf,
    index: usize,
    object: &EmbeddedObject<'_>,
) -> Option<&'a Description> {
    let count = doc.package().ole_count().ok()?;
    let entries = doc.0.ole.get_or_init(|| {
        let mut slots = Vec::new();
        slots.resize_with(count, OnceLock::new);
        slots
    });
    Some(entries.get(index)?.get_or_init(|| describe(object)))
}

fn describe(object: &EmbeddedObject<'_>) -> Description {
    let mut info = Description {
        linked: matches!(object.kind, ObjectKind::Link | ObjectKind::AutoLink)
            || object.link_self
            || object.data.get(4..8) == Some(&1u32.to_le_bytes()),
        ..Default::default()
    };
    let Some(h) = object
        .ole_header()
        .filter(|h| h.format_id == 2 && !info.linked)
    else {
        return info;
    };
    if !h.is_compound_file() {
        info.icon = Some(false);
        if h.class_name.eq_ignore_ascii_case(b"Package") {
            if let Some((bytes, name)) = package::native_body(h.native_data) {
                info.name = crate::extract::basename(&name);
                info.size = Some(bytes.len() as u64);
            }
        } else {
            info.size = Some(h.native_data.len() as u64);
        }
        return info;
    }
    let Ok(mut file) = litchi_cfb::OleFile::open_slice(h.native_data, Default::default()) else {
        return info;
    };
    // Word includes the same ObjInfo flags it writes in DOC object storages.
    let path = &["\x03ObjInfo"];
    if !file.exists(path) {
        info.icon = Some(false);
    } else if matches!(file.stream_len(path), Ok(4 | 6))
        && let Ok(data) = file.open_stream(path)
        && let [flags, high, ..] = data.as_slice()
        && high & 0x0c == 0
        && high & 0x30 != 0x20
        && data.get(4).is_none_or(|v| v & 2 == 0)
    {
        info.icon = Some(flags & 0x40 != 0);
        info.linked |= flags & 0x10 != 0;
    }
    let mut header = [0; 8];
    if file.read_stream_range(&["\x01Ole"], 0, &mut header).is_ok()
        && header.starts_with(&0x0200_0001u32.to_le_bytes())
    {
        info.linked |= header[4] & 1 != 0;
    }
    let path = &["\x01CompObj"];
    if file.stream_len(path).is_ok_and(|len| len <= 65536)
        && let Ok(data) = file.open_stream(path)
    {
        info.name = user_type(&data);
    }
    info.size = [
        "Package",
        "package_stream",
        "Workbook",
        "WordDocument",
        "PowerPoint Document",
        "Equation Native",
    ]
    .iter()
    .find_map(|name| file.stream_len(&[name]).ok());
    info
}

// [MS-OLEDS] CompObj. A Unicode user type, when present, supersedes the
// ANSI label. Walk the clipboard format and optional reserved string by
// length so that a marker inside either one cannot supply the name.
fn user_type(stream: &[u8]) -> Option<String> {
    const UNICODE: u32 = 0x71b2_39f4;
    fn word(s: &mut &[u8]) -> Option<u32> {
        Some(u32::from_le_bytes(s.split_off(..4)?.try_into().ok()?))
    }
    let mut s = stream.get(28..)?;
    let n = word(&mut s)? as usize;
    let ansi = s.split_off(..n)?;
    let skip = match word(&mut s)? {
        0xffff_fffe | 0xffff_ffff => 4,
        len => len as usize,
    };
    s = s.get(skip..)?;
    if let Some(marker) = word(&mut s) {
        if marker != UNICODE {
            s = s.get(marker as usize..)?;
        }
        if marker == UNICODE || word(&mut s) == Some(UNICODE) {
            let n = word(&mut s)? as usize;
            if n > 1 {
                let bytes = s.get(..n.checked_mul(2)?)?.strip_suffix(&[0, 0])?;
                let units = bytes
                    .as_chunks::<2>()
                    .0
                    .iter()
                    .map(|&pair| u16::from_le_bytes(pair));
                let name = char::decode_utf16(units)
                    .collect::<std::result::Result<String, _>>()
                    .ok()?;
                return (!name.contains('\0')).then_some(name);
            }
        }
    }
    let label = ansi.strip_suffix(&[0])?;
    (!label.is_empty() && !label.contains(&0))
        .then(|| litchi_core::binary::parse_windows1252_string(label))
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

pub(super) fn value(doc: &Rtf, index: usize, key: usize) -> Option<Value<'_>> {
    if key == 0 {
        return Some(Value::Text("ole".into()));
    }
    let o = doc.package().ole_object(index)?;
    let info = || description(doc, index, o);
    Some(match key {
        1 if !o.class_name.is_empty() => Value::Text(o.class_name.as_ref().into()),
        1 => {
            let class = o.ole_header()?.class_name;
            if class.is_empty() || class.len() > 255 || class.contains(&0) {
                return None;
            }
            Value::Text(std::str::from_utf8(class).ok()?.into())
        },
        2 if !o.name.is_empty() => Value::Text(o.name.as_ref().into()),
        2 => Value::Text(info()?.name.as_deref()?.into()),
        3 => Value::Bool(info()?.linked),
        4 => Value::Text(if info()?.icon? { "icon" } else { "content" }.into()),
        5 => return extent(o.width, o.crop_left, o.crop_right, o.scale_x),
        6 => return extent(o.height, o.crop_top, o.crop_bottom, o.scale_y),
        7 if !info()?.linked => Value::Int(i64::try_from(info()?.size?).ok()?),
        _ => return None,
    })
}

pub(super) fn content(doc: &Rtf, index: usize) -> Result<Option<Content>> {
    let invalid = || {
        Error::new(
            Code::CorruptFile,
            "cannot read the RTF object's native file. Save a new copy in Word and retry",
        )
    };
    let object = doc.package().ole_object(index).ok_or_else(invalid)?;
    if object.data.is_empty() || description(doc, index, object).ok_or_else(invalid)?.linked {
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

#[cfg(test)]
#[test]
fn unicode_user_type_supersedes_ansi() {
    let mut data = vec![0; 28];
    data.extend_from_slice(b"\x02\0\0\0?\0\0\0\0\0\0\0\0\0");
    assert_eq!(user_type(&data).as_deref(), Some("?"));
    data.extend_from_slice(&0x71b2_39f4_u32.to_le_bytes());
    data.extend_from_slice(&4_u32.to_le_bytes());
    for unit in "表📝\0".encode_utf16() {
        data.extend_from_slice(&unit.to_le_bytes());
    }
    assert_eq!(user_type(&data).as_deref(), Some("表📝"));
}
