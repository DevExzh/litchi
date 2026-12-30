//! A binary glTF container stores a JSON document followed by one BIN chunk.
//! Mesh and texture bytes stay opaque, including on large inputs.
use crate::{Error, Result};
use serde_json::Value;

pub(super) fn invalid(message: impl Into<String>) -> Error {
    Error::ModelInput {
        property: "src",
        reason: message.into(),
        unsupported: false,
    }
}

pub(super) fn unsupported(message: impl Into<String>) -> Error {
    Error::ModelInput {
        property: "src",
        reason: message.into(),
        unsupported: true,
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

pub(super) fn offset(obj: &Value) -> Result<usize> {
    obj.get("byteOffset")
        .map(index)
        .transpose()
        .map(Option::unwrap_or_default)
}

fn missing(accessors: &[Value], id: &Value) -> bool {
    index(id)
        .ok()
        .and_then(|i| accessors.get(i))
        .is_none_or(|a| a.get("bufferView").is_none() && a.get("sparse").is_none())
}

// PowerPoint opens quantised geometry but can fail the entire PDF export.
// An extension declaration alone does not tell us how vertices are stored.
fn vertex_attributes(doc: &Value) -> Result<()> {
    let accessors = list(doc, "accessors")?;
    let draco = "KHR_draco_mesh_compression";
    let required = list(doc, "extensionsRequired")?.iter().any(|v| v == draco);
    for mesh in list(doc, "meshes")? {
        for primitive in list(mesh, "primitives")? {
            if primitive["extensions"].get(draco).is_some()
                && (required
                    || primitive["attributes"]
                        .as_object()
                        .is_none_or(|attrs| attrs.values().any(|v| missing(accessors, v)))
                    || primitive
                        .get("indices")
                        .is_some_and(|v| missing(accessors, v)))
            {
                return Err(unsupported(
                    "PowerPoint needs uncompressed vertex data. Export the GLB without Draco compression.",
                ));
            }
            let targets = list(primitive, "targets")?;
            for i in 0..=targets.len() {
                let attributes = if i == 0 {
                    &primitive["attributes"]
                } else {
                    &targets[i - 1]
                };
                let Some(map) = attributes.as_object() else {
                    continue;
                };
                let mut rejected: Option<&str> = None;
                for (name, id) in map {
                    let vector = matches!(name.as_str(), "POSITION" | "NORMAL" | "TANGENT");
                    if !vector && !name.starts_with("TEXCOORD_") {
                        continue;
                    }
                    let accessor = accessors
                        .get(index(id)?)
                        .ok_or_else(|| invalid("missing GLB vertex accessor"))?;
                    let component = index(&accessor["componentType"])?;
                    if component != 5126 && (vector || matches!(component, 5120 | 5122)) {
                        rejected = Some(rejected.map_or(name.as_str(), |s| s.min(name.as_str())));
                    }
                }
                if let Some(name) = rejected {
                    return Err(unsupported(format!(
                        "PowerPoint cannot render quantised {name} vertices. Export the GLB without mesh quantisation."
                    )));
                }
            }
        }
    }
    Ok(())
}

// PowerPoint loads the core and legacy specular/glossiness textures.
// Other extensions such as clearcoat and transmission may be ignored.
pub(super) fn textures(doc: &Value, material: &Value, used: &mut [bool]) -> Result<()> {
    let pbr = &material["pbrMetallicRoughness"];
    let legacy = &material["extensions"]["KHR_materials_pbrSpecularGlossiness"];
    for info in [
        pbr.get("baseColorTexture"),
        pbr.get("metallicRoughnessTexture"),
        material.get("normalTexture"),
        material.get("occlusionTexture"),
        material.get("emissiveTexture"),
        legacy.get("diffuseTexture"),
        legacy.get("specularGlossinessTexture"),
    ]
    .into_iter()
    .flatten()
    {
        let texture = list(doc, "textures")?
            .get(index(&info["index"])?)
            .ok_or_else(|| invalid("GLB material references a missing texture"))?;
        let source = texture.get("source").ok_or_else(|| unsupported(
            "PowerPoint needs a texture source. Export the GLB with PNG or JPEG textures, including fallbacks for WebP or KTX2.",
        ))?;
        let slot = used.get_mut(index(source)?).ok_or_else(|| {
            invalid("GLB texture references a missing image. Export with PNG or JPEG textures.")
        })?;
        *slot = true;
    }
    Ok(())
}

// Look only at a signature, once per referenced image. Do not decode
// the full payload, even for inline textures shared by many materials.
pub(super) fn images(doc: &Value, bin: &[u8], used: &[bool]) -> Result<()> {
    use crate::authoring::PictureFormat::{self, Bmp, Gif, Jpeg, Png};
    use base64::{Engine, engine::general_purpose::STANDARD};
    let bad = || invalid("Invalid GLB texture image. Export with PNG or JPEG textures.");
    let views = list(doc, "bufferViews")?;
    for (image, &active) in list(doc, "images")?.iter().zip(used) {
        if !active {
            continue;
        }
        let mut prefix = [0; 16];
        let mut decoded = [0; 12];
        let bytes = if let Some(uri) = image["uri"].as_str() {
            // PowerPoint cannot export a deck whose texture URI is not Base64.
            let (_, data) = uri
                .split_once(',')
                .filter(|(header, _)| header.ends_with(";base64"))
                .ok_or_else(bad)?;
            let mut data = data.bytes();
            let mut n = 0;
            for byte in &mut prefix {
                let Some(b) = data.next() else { break };
                *byte = if b == b'%' {
                    let mut digit = || {
                        data.next()
                            .and_then(|v| char::from(v).to_digit(16))
                            .ok_or_else(bad)
                    };
                    (digit()? * 16 + digit()?) as u8
                } else {
                    b
                };
                n += 1;
            }
            n = STANDARD
                .decode_slice(&prefix[..n], &mut decoded)
                .map_err(|_| bad())?;
            &decoded[..n]
        } else {
            // The view was range-checked against the BIN chunk in resources.
            let view = views.get(index(&image["bufferView"])?).ok_or_else(bad)?;
            let start = offset(view)?;
            &bin[start..start + index(&view["byteLength"])?.min(12)]
        };
        let webp = bytes.starts_with(b"RIFF") && bytes.get(8..12) == Some(b"WEBP");
        if !webp && !matches!(PictureFormat::sniff(bytes), Png | Jpeg | Gif | Bmp) {
            return Err(bad());
        }
    }
    Ok(())
}

pub(super) fn resources(doc: &Value, bin: usize) -> Result<()> {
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
    let meshopt = |v: &Value| v == "EXT_meshopt_compression" || v == "KHR_meshopt_compression";
    if list(doc, "extensionsRequired")?.iter().any(meshopt)
        || (buffers.len() > 1 && list(doc, "extensionsUsed")?.iter().any(meshopt))
    {
        return Err(unsupported(
            "PowerPoint needs uncompressed geometry. Export the GLB without meshopt compression.",
        ));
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

pub(super) fn document(bytes: &[u8]) -> Result<(Value, &[u8])> {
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
    let json = std::str::from_utf8(json).map_err(|_| invalid("invalid UTF-8 in GLB JSON"))?;
    let doc: Value = serde_json::from_str(json).map_err(|_| invalid("invalid GLB JSON syntax"))?;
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
    vertex_attributes(&doc)?;
    Ok((doc, bin))
}
