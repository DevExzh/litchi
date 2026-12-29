//! A binary glTF container stores a JSON document followed by one BIN chunk.
//! Mesh and texture bytes stay opaque, including on large inputs.
use crate::{Error, Result};
use serde_json::Value;

pub(super) fn invalid(message: impl Into<String>) -> Error {
    Error::ModelInput {
        property: "src",
        reason: message.into(),
    }
}

fn word(bytes: &[u8]) -> usize {
    u32::from_le_bytes([bytes[0], bytes[1], bytes[2], bytes[3]]) as usize
}

fn chunk<'a>(bytes: &mut &'a [u8]) -> Result<(&'a [u8], &'a [u8])> {
    if bytes.len() < 8 {
        return Err(invalid("truncated GLB chunk header"));
    }
    let n = word(bytes);
    if !n.is_multiple_of(4) || n > bytes.len() - 8 {
        return Err(invalid("invalid GLB chunk length"));
    }
    let (chunk, tail) = bytes.split_at(8 + n);
    *bytes = tail;
    Ok((&chunk[4..8], &chunk[8..]))
}

pub(super) fn index(value: &Value) -> Result<usize> {
    value
        .as_u64()
        .and_then(|n| usize::try_from(n).ok())
        .ok_or_else(|| invalid("missing or invalid GLB index or length"))
}

pub(super) fn list<'a>(obj: &'a Value, key: &str) -> Result<&'a [Value]> {
    match obj.get(key) {
        Some(Value::Array(items)) => Ok(items),
        None => Ok(&[]),
        _ => Err(invalid(format!("expected an array for GLB {key}"))),
    }
}

fn offset(obj: &Value) -> Result<usize> {
    obj.get("byteOffset")
        .map(index)
        .transpose()
        .map(Option::unwrap_or_default)
}

fn resources(doc: &Value, bin: usize) -> Result<()> {
    let buffers = list(doc, "buffers")?;
    for entry in buffers.iter().chain(list(doc, "images")?) {
        if let Some(uri) = entry.get("uri") {
            let uri = uri
                .as_str()
                .ok_or_else(|| invalid("invalid GLB resource URI"))?;
            if !uri.starts_with("data:") {
                let name: String = uri.chars().take(160).filter(|c| !c.is_control()).collect();
                return Err(invalid(format!(
                    "embed the external resource {name} in the GLB first"
                )));
            }
        }
    }
    let [buffer] = buffers else {
        return Err(invalid("expected one embedded GLB buffer"));
    };
    let length = index(&buffer["byteLength"])?;
    if buffer.get("uri").is_some() || length == 0 || bin.checked_sub(length).is_none_or(|n| n > 3) {
        return Err(invalid("the GLB buffer does not match its BIN chunk"));
    }
    let views = list(doc, "bufferViews")?;
    for view in views {
        let len = index(&view["byteLength"])?;
        if index(&view["buffer"])? != 0
            || len == 0
            || offset(view)?
                .checked_add(len)
                .is_none_or(|end| end > length)
        {
            return Err(invalid("GLB bufferView exceeds the embedded buffer"));
        }
    }
    for image in list(doc, "images")? {
        if image.get("uri").is_none() && views.get(index(&image["bufferView"])?).is_none() {
            return Err(invalid("GLB image has no matching bufferView"));
        }
    }
    for accessor in list(doc, "accessors")? {
        let Some(id) = accessor.get("bufferView") else {
            continue;
        };
        let view = views
            .get(index(id)?)
            .ok_or_else(|| invalid("missing GLB accessor bufferView"))?;
        let component = match index(&accessor["componentType"])? {
            5120 | 5121 => 1,
            5122 | 5123 => 2,
            5125 | 5126 => 4,
            _ => return Err(invalid("invalid GLB accessor component type")),
        };
        let size = component
            * match accessor["type"].as_str() {
                Some("SCALAR") => 1,
                Some("VEC2") => 2,
                Some("VEC3") => 3,
                Some("VEC4" | "MAT2") => 4,
                Some("MAT3") => 9,
                Some("MAT4") => 16,
                _ => return Err(invalid("invalid GLB accessor type")),
            };
        let stride = view
            .get("byteStride")
            .map(index)
            .transpose()?
            .unwrap_or(size);
        let count = index(&accessor["count"])?;
        let available = index(&view["byteLength"])?.saturating_sub(offset(accessor)?);
        if stride < size
            || count == 0
            || available < size
            || count - 1 > (available - size) / stride
        {
            return Err(invalid("GLB accessor exceeds its bufferView"));
        }
    }
    Ok(())
}

pub(super) fn document(bytes: &[u8]) -> Result<Value> {
    if bytes.len() > super::MAX_MODEL_BYTES
        || bytes.len() < 20
        || !bytes.starts_with(b"glTF\x02\0\0\0")
        || word(&bytes[8..]) != bytes.len()
    {
        return Err(invalid("expected a binary glTF 2.0 file"));
    }
    let mut rest = &bytes[12..];
    let (kind, json) = chunk(&mut rest)?;
    if kind != b"JSON" {
        return Err(invalid("GLB must begin with a JSON chunk"));
    }
    let text = std::str::from_utf8(json).map_err(|_| invalid("GLB JSON is not UTF-8"))?;
    // Bound the number of values and maps before allocating a JSON tree.
    // A long run of padding or an inline texture costs no extra entries.
    if json
        .iter()
        .filter(|b| matches!(b, b'[' | b'{' | b',' | b':'))
        .take(500_001)
        .count()
        > 500_000
    {
        return Err(invalid("GLB JSON has too many entries"));
    }
    let doc: Value = serde_json::from_str(text).map_err(|_| invalid("invalid GLB JSON"))?;
    if doc["asset"]["version"] != "2.0" {
        return Err(invalid("GLB needs asset.version 2.0"));
    }
    if rest.is_empty() {
        return Err(invalid("GLB is missing the BIN chunk"));
    }
    let (kind, bin) = chunk(&mut rest)?;
    if kind == b"JSON" {
        return Err(invalid("duplicate GLB JSON chunk"));
    }
    if kind != b"BIN\0" {
        return Err(invalid("expected the GLB BIN chunk after JSON"));
    }
    while !rest.is_empty() {
        match chunk(&mut rest)?.0 {
            b"JSON" => return Err(invalid("duplicate GLB JSON chunk")),
            b"BIN\0" => return Err(invalid("duplicate GLB BIN chunk")),
            _ => {},
        }
    }
    resources(&doc, bin.len())?;
    Ok(doc)
}
