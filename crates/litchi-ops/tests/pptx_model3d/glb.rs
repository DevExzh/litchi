use super::*;
use base64::{Engine, engine::general_purpose::STANDARD};
use serde_json::{Value, json};

fn source(json: &[u8], bin: &[u8]) -> String {
    let mut raw = b"glTF\x02\0\0\0\0\0\0\0".to_vec();
    raw.extend((json.len().next_multiple_of(4) as u32).to_le_bytes());
    raw.extend(b"JSON");
    raw.extend(json);
    raw.resize(raw.len().next_multiple_of(4), b' ');
    raw.extend(bin);
    let length = raw.len() as u32;
    raw[8..12].copy_from_slice(&length.to_le_bytes());
    format!("data:model/gltf.binary;base64,{}", STANDARD.encode(raw))
}

fn triangle() -> (Value, Vec<u8>) {
    let b = std::fs::read(GLB).unwrap();
    let n = u32::from_le_bytes(b[12..16].try_into().unwrap()) as usize;
    (
        serde_json::from_slice(&b[20..20 + n]).unwrap(),
        b[20 + n..].to_vec(),
    )
}

fn add_glb(file: &File, src: &str) -> litchi_ops::Result<File> {
    Ok(file
        .add(SLIDE, NewNode::wire("model3d").prop(Key::wire("path"), src))?
        .file)
}

#[test]
fn rejects_incomplete_and_external_glbs() {
    let (j, b) = triangle();
    let blank = new();
    let file = add_glb(&blank, GLB).unwrap();
    let check = |data: &str, reason: &str| {
        for result in [
            add_glb(&blank, data),
            file.set(FIRST, Props::from_wire([("path", data)])),
        ] {
            let e = result.err().unwrap_or_else(|| panic!("accepted {reason}"));
            assert_eq!(e.code(), Code::InvalidValue, "{e}");
            assert_eq!(e.property_wire(), Some("path"));
            assert!(e.message().contains(reason), "{e}");
        }
    };
    for (text, reason) in [
        (b"{broken}".as_slice(), "JSON"),
        (b"{\"a\":\"\xff\"}", "UTF-8"),
        (b"{}", "asset"),
    ] {
        check(&source(text, &b), reason);
    }
    let bytes = serde_json::to_vec(&j).unwrap();
    check(&source(&bytes, &[]), "BIN");
    check(
        &source(&bytes, &[&b[..], b"\x04\0\0\0JSON{}  "].concat()),
        "JSON",
    );
    for (pointer, value, reason) in [
        (
            "/buffers",
            json!([{"uri":"sun.bin","byteLength":92}]),
            "sun.bin",
        ),
        ("/bufferViews/0/byteLength", json!(93), "bufferView"),
        ("/accessors/0/count", json!(4000000000_u64), "accessor"),
    ] {
        let mut model = j.clone();
        *model.pointer_mut(pointer).unwrap() = value;
        check(&source(&serde_json::to_vec(&model).unwrap(), &b), reason);
    }
    let mut external = j;
    external["images"] = json!([{"uri":"https://example.org/map.png"}]);
    check(
        &source(&serde_json::to_vec(&external).unwrap(), &b),
        "map.png",
    );
}

#[test]
fn unknown_media_references_are_bad_inputs() {
    let blank = new();
    let file = add_glb(&blank, GLB).unwrap();
    for (key, ext) in [("PaTh", "glb"), ("PreView", "png")] {
        let cid = format!("cid:model-{}.{ext}", "A".repeat(43));
        let props = Props::from_wire([(key, cid.as_str()), ("name", "Ignored")]);
        let err = file.set(FIRST, props).err().expect("missing media");
        assert_eq!(err.code(), Code::InvalidValue, "{err}");
        assert_eq!(err.property_wire(), Some(key));
        assert!(err.message().contains("reference"));
    }
}
