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
        let err = file.set(FIRST, props).expect_err("missing media");
        assert_eq!(err.code(), Code::InvalidValue, "{err}");
        assert_eq!(err.property_wire(), Some(key));
        assert!(err.message().contains("reference"));
    }
}

fn xml(file: &File, n: usize) -> String {
    let data = file.to_bytes().unwrap();
    let p = litchi_opc::OpcPackage::from_bytes(&data, Default::default()).unwrap();
    let part = litchi_opc::PackURI::new(format!("/ppt/slides/slide{n}.xml")).unwrap();
    String::from_utf8(p.get_part(&part).unwrap().blob().to_vec()).unwrap()
}

fn fit(slide: &str) -> [f64; 5] {
    let attr = |tag: &str, key: &str| {
        slide
            .split_once(&format!(":{tag} "))
            .unwrap()
            .1
            .split_once(&format!("{key}=\""))
            .unwrap()
            .1
            .split('"')
            .next()
            .unwrap()
            .parse::<f64>()
            .unwrap()
    };
    [
        attr("meterPerModelUnit", "n") / attr("meterPerModelUnit", "d"),
        attr("preTrans", "dx"),
        attr("preTrans", "dy"),
        attr("preTrans", "dz"),
        attr("pos", "z"),
    ]
}

#[test]
fn scale_center_and_camera_follow_the_selected_scene() {
    let blank = new();
    let real = litchi_ops::open(REAL).unwrap();
    let (mut j, b) = triangle();
    for size in [0.02, 1.0, 200.0] {
        j["nodes"] = json!([{"mesh":0,"translation":[1.5*size,0.25*size,0],"scale":[size/1.6,size/1.4,size]}]);
        let data = source(&serde_json::to_vec(&j).unwrap(), &b);
        let added = add_glb(&blank, &data).unwrap();
        let six = "/slide[6]/model3d[1]";
        let changed = real
            .set(six, Props::from_wire([("src", data.as_str())]))
            .unwrap();
        for slide in [xml(&added, 1), xml(&changed, 6)] {
            let [meter, x, y, z, camera] = fit(&slide);
            assert!((meter * size - 1.).abs() < 1e-6, "{size} {meter}");
            assert!(
                (x + 54_000_000.).abs() < 1.
                    && (y + 36_000_000. * (0.25 + 0.1 / 1.4)).abs() < 1.
                    && z == 0.
            );
            assert!(
                (camera - 36_000_000. * 0.5 * 2f64.sqrt() / std::f64::consts::FRAC_PI_8.sin())
                    .abs()
                    < 1.
            );
        }
        let twice = changed
            .set(six, Props::from_wire([("src", data.as_str())]))
            .unwrap();
        assert!(twice.to_bytes().unwrap() == changed.to_bytes().unwrap());
    }
    j["scene"] = json!(1);
    j["scenes"] = json!([{"nodes":[3]},{"nodes":[0]}]);
    let q = 0.5f64.sqrt();
    j["nodes"] = json!([{"children":[1,2],"translation":[1,2,0]},
        {"mesh":0,"rotation":[0,0,q,q]},
        {"mesh":1,"matrix":[0,1,0,0,-1,0,0,0,0,0,1,0,2,0,0,1]},
        {"mesh":0,"translation":[500,0,0]}]);
    j["meshes"] = json!([j["meshes"][0], j["meshes"][0]]);
    let data = source(&serde_json::to_vec(&j).unwrap(), &b);
    let [meter, x, y, ..] = fit(&xml(&add_glb(&blank, &data).unwrap(), 1));
    assert!((meter * 3.4 - 1.).abs() < 1e-6);
    assert!((x + 36_000_000. * 1.9 / 3.4).abs() < 1. && (y + 36_000_000. * 2. / 3.4).abs() < 1.);
}

#[test]
fn missing_bounds_and_cyclic_nodes_are_not_inserted() {
    let (j, b) = triangle();
    for key in ["min", "max", "cycle", "empty", "invalid"] {
        let mut m = j.clone();
        match key {
            "cycle" => m["nodes"][0]["children"] = json!([0]),
            "empty" => m["scenes"][0]["nodes"] = json!([]),
            "invalid" => m["nodes"][0]["mesh"] = json!(72),
            k => m["accessors"][0][k] = Value::Null,
        }
        let err = add_glb(&new(), &source(&serde_json::to_vec(&m).unwrap(), &b))
            .err()
            .unwrap_or_else(|| panic!("accepted {key}"));
        assert_eq!(err.code(), Code::InvalidValue);
        assert_eq!(err.property_wire(), Some("path"));
    }
}

#[test]
fn changing_a_frame_keeps_native_scene_settings_and_dump_names_loss() {
    let file = litchi_ops::open(REAL).unwrap();
    let scene = |file: &File| {
        let xml = xml(file, 6);
        let (_, scene) = xml.split_once("<am3d:camera>").unwrap();
        scene.split_once("</am3d:model3d>").unwrap().0.to_string()
    };
    let changed = file
        .set(
            "/slide[6]/model3d[1]",
            Props::from_wire([("x", "1cm"), ("height", "9cm")]),
        )
        .unwrap();
    assert_eq!(scene(&changed), scene(&file));
    let warning = |file: &File| {
        file.dump().unwrap().warnings().iter().any(|w| {
            w.property_wire() == Some("model3d")
                && ["camera", "lighting", "scale", "offset"]
                    .iter()
                    .all(|v| w.message().contains(v))
        })
    };
    assert!(warning(&file));
    let added = add_glb(&new(), GLB).unwrap();
    assert!(!warning(&added));
    for (token, replacement) in [
        ("fov=\"2700000\"", "fov=\"3000000\""),
        ("illuminance n=\"500000\"", "illuminance n=\"2\""),
        ("sx n=\"1\"", "sx n=\"2\""),
        ("preTrans dx=\"0\"", "preTrans dx=\"1\""),
    ] {
        assert!(
            warning(&rewrite_slide(&added, |xml| xml.replace(token, replacement))),
            "{token}"
        );
    }
}

#[test]
fn empty_payload_is_a_source_error() {
    let err = add_glb(&new(), "data:model/gltf-binary;base64,").expect_err("missing GLB");
    assert_eq!(err.code(), Code::InvalidValue);
    assert_eq!(err.property_wire(), Some("path"));
}

#[test]
fn distant_rotated_mesh_keeps_translation_in_range() {
    let (mut j, b) = triangle();
    let q = 0.5f64.sqrt();
    j["nodes"] = json!([{"mesh":0,"rotation":[0,0,q,q],"translation":[300,-300,0]}]);
    let input = source(&serde_json::to_vec(&j).unwrap(), &b);
    let [unit, dx, dy, _, distance] = fit(&xml(&add_glb(&new(), &input).unwrap(), 1));
    for offset in [dx, dy] {
        assert!(offset.abs() <= f64::from(i32::MAX), "{offset}");
    }
    assert!((dx + 299.9 * unit * 36_000_000.).abs() < 1.);
    assert!((dy - 300. * unit * 36_000_000.).abs() < 1.);
    let diagonal = 1.6_f64.hypot(1.4) * unit * 36_000_000.;
    assert!((distance - 0.5 * diagonal / std::f64::consts::FRAC_PI_8.sin()).abs() < 1.);
}

#[test]
fn only_incompatible_vertex_encodings_prevent_export() {
    let (model, b) = triangle();
    let blank = new();
    let file = add_glb(&blank, GLB).unwrap();
    for (semantic, component, normalized, allowed) in [
        ("POSITION", 5122, true, false),
        ("POSITION", 5122, false, false),
        ("NORMAL", 5120, true, false),
        ("TANGENT", 5120, true, false),
        ("TEXCOORD_0", 5122, true, false),
        ("TEXCOORD_1", 5120, false, false),
        ("TEXCOORD_0", 5121, true, true),
        ("TEXCOORD_0", 5123, false, true),
        ("COLOR_0", 5121, true, true),
        ("POSITION", 5126, false, true),
    ] {
        let mut doc = model.clone();
        doc["extensionsRequired"] = json!(["KHR_mesh_quantization"]);
        let idx = if semantic == "POSITION" { 0 } else { 1 };
        doc["meshes"][0]["primitives"][0]["attributes"][semantic] = json!(idx);
        let accessor = &mut doc["accessors"][idx];
        accessor["componentType"] = json!(component);
        accessor["normalized"] = json!(normalized);
        if semantic.starts_with("TEXCOORD") {
            accessor["type"] = json!("VEC2");
        }
        let data = source(&serde_json::to_vec(&doc).unwrap(), &b);
        for (result, code) in [
            (add_glb(&blank, &data), Code::InvalidValue),
            (
                file.set(
                    FIRST,
                    Props::from_wire([("PaTh", data.as_str()), ("name", "Changed")]),
                ),
                Code::UnsupportedProperty,
            ),
        ] {
            if allowed {
                result.unwrap();
            } else {
                let err = result.expect_err(semantic);
                assert_eq!(err.code(), code);
                assert!(
                    err.message().contains(semantic)
                        && err.message().contains("without mesh quantisation"),
                    "{err}"
                );
            }
        }
    }
}

#[test]
fn draco_without_a_fallback_names_the_compression() {
    let (mut j, b) = triangle();
    j["meshes"][0]["primitives"][0]["extensions"] =
        json!({"KHR_draco_mesh_compression":{"bufferView":0,"attributes":{"POSITION":0}}});
    j["accessors"][0]
        .as_object_mut()
        .unwrap()
        .remove("bufferView");
    let data = source(&serde_json::to_vec(&j).unwrap(), &b);
    let error = add_glb(&new(), &data).unwrap_err();
    assert_eq!(error.code(), Code::InvalidValue);
    assert!(error.message().contains("Draco"), "{error}");
}

#[test]
fn the_front_of_a_distant_mesh_must_clear_the_camera() {
    let (mut j, b) = triangle();
    for distance in [55_000., 100_000., 200_000.] {
        j["nodes"][0]["translation"] = json!([1.6 * distance, 0, 0]);
        let data = source(&serde_json::to_vec(&j).unwrap(), &b);
        let result = add_glb(&new(), &data);
        if distance == 55_000. {
            result.unwrap();
        } else {
            let e = result.expect_err("near clipping plane");
            assert_eq!(e.code(), Code::InvalidValue);
            assert!(e.message().contains("too far"), "{e}");
        }
    }
}

#[test]
fn reject_scenes_whose_only_mesh_has_no_faces() {
    let (j, b) = triangle();
    for mode in 0..=4 {
        let mut doc = j.clone();
        doc["meshes"][0]["primitives"][0]["mode"] = json!(mode);
        if mode == 4 {
            doc["nodes"][0]["scale"] = json!([1, 0, 0]);
            doc["nodes"][0]["rotation"] = json!([0., 0., 0.6, 0.8]);
        }
        let data = source(&serde_json::to_vec(&doc).unwrap(), &b);
        let e = add_glb(&new(), &data).expect_err("no faces");
        assert_eq!(e.code(), Code::InvalidValue);
        assert!(e.message().contains("triangles"), "{e}");
    }
}

#[test]
fn new_models_use_the_native_light_rig() {
    let scene = xml(&add_glb(&new(), GLB).unwrap(), 1);
    let native = xml(&litchi_ops::open(REAL).unwrap(), 6).replace("am3d:", "m:");
    let lights = |s: &str| {
        s.split_once("<m:ambientLight>")
            .unwrap()
            .1
            .split_once("</m:model3d>")
            .unwrap()
            .0
            .to_owned()
    };
    assert_eq!(lights(&scene), lights(&native));
}

fn viewport(file: &File, slide: usize) -> i64 {
    xml(file, slide)
        .split_once("viewportSz=\"")
        .unwrap()
        .1
        .split('"')
        .next()
        .unwrap()
        .parse()
        .unwrap()
}

#[test]
fn growing_and_shrinking_follow_the_final_frame_in_both_key_orders() {
    let f = add_glb(&new(), GLB).unwrap();
    for (props, cm) in [
        (vec!["width=4cm"], 4),
        (vec!["height=5cm"], 5),
        (vec!["width=14cm", "height=13cm"], 13),
        (vec!["height=13cm", "width=14cm"], 13),
        (vec!["height=8cm", "width=12cm"], 8),
        (vec!["width=12cm", "height=8cm"], 8),
    ] {
        let edit = f.edit(|e| e.set(FIRST, wire_entries(props))).unwrap();
        assert_eq!(viewport(edit.file(), 1), cm * 360000);
        assert!(
            edit.patch()
                .inverse()
                .apply(edit.file())
                .unwrap()
                .to_bytes()
                .unwrap()
                == f.to_bytes().unwrap()
        );
        let dump = edit.file().dump().unwrap();
        assert!(
            !dump
                .warnings()
                .iter()
                .any(|w| w.property_wire() == Some("model3d"))
        );
        for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
            let copy = litchi_ops::create(FileFormat::Pptx)
                .unwrap()
                .batch(dump.items(), mode)
                .unwrap();
            assert_eq!(viewport(copy.file(), 1), cm * 360000);
            for key in ["width", "height"] {
                assert_eq!(get(copy.file(), FIRST, key), get(edit.file(), FIRST, key));
            }
        }
    }
}

#[test]
fn native_viewport_keeps_its_zoom_on_resize() {
    let f = litchi_ops::open(REAL).unwrap();
    let path = "/slide[6]/model3d[1]";
    let changed = f
        .set(path, wire_entries(["width=2cm", "height=2.23cm"]))
        .unwrap();
    let expected = (4351337_i64 * 720000 + 2879748 / 2) / 2879748;
    assert_eq!(viewport(&changed, 6), expected);
    let same = changed
        .set(path, wire_entries(["width=2cm", "height=2.23cm"]))
        .unwrap();
    assert!(same.to_bytes().unwrap() == changed.to_bytes().unwrap());
    let replay = litchi_ops::create(FileFormat::Pptx)
        .unwrap()
        .batch(changed.dump().unwrap().into_items(), BatchMode::Atomic)
        .unwrap();
    assert_eq!(viewport(replay.file(), 6), expected);
}

fn grouped_model() -> File {
    let f = add_glb(&new(), GLB).unwrap();
    rewrite_slide(&f, |s| {
        let start = s.find("<mc:AlternateContent").unwrap();
        let end = s.find("</mc:AlternateContent>").unwrap() + "</mc:AlternateContent>".len();
        let group = format!(
            r#"<p:grpSp><p:nvGrpSpPr><p:cNvPr id="5" name="Group"/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="3600000" cy="3600000"/><a:chOff x="0" y="0"/><a:chExt cx="3600000" cy="3600000"/></a:xfrm></p:grpSpPr>{}</p:grpSp>"#,
            &s[start..end]
        );
        format!("{}{}{}", &s[..start], group, &s[end..])
    })
}

#[test]
fn group_scaling_changes_child_model_size_only_once() {
    let grouped = grouped_model();
    let path = "/slide[1]/group[1]";
    let resized = grouped
        .set(path, wire_entries(["width=4cm", "height=6cm"]))
        .unwrap();
    assert_eq!(viewport(&resized, 1), 1440000);
    let out = resized.set(path, wire_entries(["ungroup=true"])).unwrap();
    assert_eq!(viewport(&out, 1), 1440000);
    assert_eq!(get(&out, FIRST, "width"), "4cm");
    assert_eq!(get(&out, FIRST, "height"), "6cm");
}

#[test]
fn broken_viewport_warns_only_for_the_resize() {
    for (file, path) in [
        (grouped_model(), "/slide[1]/group[1]"),
        (add_glb(&new(), GLB).unwrap(), FIRST),
    ] {
        let broken = rewrite_slide(&file, |s| s.replace("viewportSz=", "missing="));
        for (axis, other) in [("WiDth", "height"), ("HeiGht", "width")] {
            let mut item = BatchItem::new("set");
            item.path = Some(path.into());
            item.props = Some(Props::from_wire([
                ("x", "1cm"),
                (axis, "4cm"),
                (other, "12cm"),
            ]));
            let options = Options::new().unsupported(Unsupported::Warn);
            let edited = broken.apply_with(&item, &options).unwrap();
            assert_eq!(edited.value().warnings[0].property_wire(), Some(axis));
            assert_eq!(get(edited.file(), path, "x"), "1cm");
            assert_eq!(edited.value().warnings.len(), 1);
            assert_eq!(get(edited.file(), path, other), "12cm");
        }
    }
}

#[test]
fn warning_skips_an_incompatible_replacement_but_keeps_the_existing_model() {
    let file = add_glb(&new(), GLB).unwrap();
    let (model, b) = triangle();
    for case in ["quantised", "Draco", "points", "too far"] {
        let mut j = model.clone();
        match case {
            "quantised" => j["accessors"][0]["componentType"] = json!(5122),
            "Draco" => {
                j["extensionsRequired"] = json!(["KHR_draco_mesh_compression"]);
                j["meshes"][0]["primitives"][0]["extensions"] = json!({"KHR_draco_mesh_compression":{"bufferView":0,"attributes":{"POSITION":0}}});
            },
            "points" => j["meshes"][0]["primitives"][0]["mode"] = json!(0),
            _ => j["nodes"][0]["translation"] = json!([200000, 0, 0]),
        }
        let data = source(&serde_json::to_vec(&j).unwrap(), &b);
        let mut item = BatchItem::new("set");
        item.path = Some(FIRST.into());
        item.props = Some(Props::from_wire([("name", "Kept"), ("PaTh", &data)]));
        let options = Options::new().unsupported(Unsupported::Warn);
        let edited = file.apply_with(&item, &options).unwrap();
        let warning = &edited.value().warnings[0];
        assert_eq!(warning.property_wire(), Some("PaTh"));
        assert_eq!(get(edited.file(), FIRST, "name"), "Kept");
        assert_eq!(viewport(edited.file(), 1), viewport(&file, 1));
    }
}

#[test]
fn used_textures_need_a_core_image_even_with_compression_extensions() {
    let blank = new();
    let file = add_glb(&blank, GLB).unwrap();
    let (mut j, b) = triangle();
    j["images"] = json!([{"uri":PNG}]);
    for texture in [
        json!({}),
        json!({"extensions":{"EXT_texture_webp":{"source":0}}}),
        json!({"extensions":{"KHR_texture_basisu":{"source":0}}}),
    ] {
        j["textures"] = json!([texture,{"source":0}]);
        for material in [
            json!({"pbrMetallicRoughness":{"baseColorTexture":{"index":0}}}),
            json!({"pbrMetallicRoughness":{"metallicRoughnessTexture":{"index":0}}}),
            json!({"normalTexture":{"index":0}}),
            json!({"emissiveTexture":{"index":0}}),
            json!({"occlusionTexture":{"index":0}}),
        ] {
            j["materials"] = json!([material,{"normalTexture":{"index":1}}]);
            let data = source(&serde_json::to_vec(&j).unwrap(), &b);
            let err = add_glb(&blank, &data).unwrap_err();
            assert!(err.message().contains("PNG or JPEG"), "{err}");
            let mut item = BatchItem::new("set");
            item.path = Some(FIRST.into());
            item.props = Some(Props::from_wire([
                ("PaTh", data.as_str()),
                ("name", "Retained"),
            ]));
            let edited = file
                .apply_with(&item, &Options::new().unsupported(Unsupported::Warn))
                .unwrap();
            assert_eq!(edited.value().warnings[0].property_wire(), Some("PaTh"));
            assert_eq!(get(edited.file(), FIRST, "name"), "Retained");
        }
        j["meshes"][0]["primitives"][0]["material"] = json!(1);
        add_glb(&blank, &source(&serde_json::to_vec(&j).unwrap(), &b)).unwrap();
        j["meshes"][0]["primitives"][0]["material"] = json!(0);
        j["textures"][0]["source"] = json!(0);
        add_glb(&blank, &source(&serde_json::to_vec(&j).unwrap(), &b)).unwrap();
    }
}

#[test]
fn missing_texture_and_image_indices_are_bad_inputs() {
    let (mut j, b) = triangle();
    j["materials"][0]["normalTexture"] = json!({"index":1});
    for (textures, expected) in [(json!([]), "texture"), (json!([{},{"source":2}]), "image")] {
        j["textures"] = textures;
        let error = add_glb(&new(), &source(&serde_json::to_vec(&j).unwrap(), &b)).unwrap_err();
        assert!(error.message().contains(expected), "{error}");
        assert_eq!(error.code(), Code::InvalidValue);
    }
}

#[test]
fn glb_diagnostics_identify_the_export_problem() {
    let (j, b) = triangle();
    for reason in [
        "meshopt",
        "empty scene",
        "multiple scenes",
        "UTF-8",
        "JSON syntax",
    ] {
        let mut model = j.clone();
        match reason {
            "meshopt" => model["extensionsRequired"] = json!(["EXT_meshopt_compression"]),
            "empty scene" => {
                model["scenes"] = json!([{"nodes":[]}]);
                model["buffers"][0]["byteLength"] = json!(0);
            },
            "multiple scenes" => {
                model["scenes"] = json!([{"nodes":[0]},{"nodes":[0]}]);
                model.as_object_mut().unwrap().remove("scene");
            },
            _ => {},
        }
        let data = match reason {
            "UTF-8" => source(b"{\"a\":\"\xff\"}", &b),
            "JSON syntax" => source(b"{bad", &b),
            _ => source(&serde_json::to_vec(&model).unwrap(), &b),
        };
        let error = add_glb(&new(), &data).unwrap_err();
        assert!(error.message().contains(reason), "{error}");
    }
}

#[test]
fn skinned_bounds_use_joint_world_and_inverse_bind_transforms() {
    let (mut j, mut b) = triangle();
    j["nodes"] = json!([{"mesh":0,"skin":0,"scale":[100,100,100]}, {"translation":[1,0,0]}, {"children":[1],"scale":[2,2,2]}]);
    j["scenes"][0]["nodes"] = json!([0, 2]);
    j["skins"] = json!([{"joints":[1],"inverseBindMatrices":3}]);
    j["accessors"]
        .as_array_mut()
        .unwrap()
        .push(json!({"bufferView":3,"byteOffset":4,"type":"MAT4","componentType":5126,"count":1}));
    j["bufferViews"]
        .as_array_mut()
        .unwrap()
        .push(json!({"buffer":0,"byteOffset":92,"byteLength":68}));
    j["buffers"][0]["byteLength"] = json!(160);
    b[..4].copy_from_slice(&160u32.to_le_bytes());
    b.extend([0; 4]);
    for v in [
        0.5_f32, 0., 0., 0., 0., 0.5, 0., 0., 0., 0., 0.5, 0., -1., 0., 0., 1.,
    ] {
        b.extend(v.to_le_bytes());
    }
    let f = new();
    let expected = fit(&xml(&add_glb(&f, GLB).unwrap(), 1));
    let actual = add_glb(&f, &source(&serde_json::to_vec(&j).unwrap(), &b)).unwrap();
    assert_eq!(fit(&xml(&actual, 1)), expected);
    let end = b.len();
    for (w, ok) in [
        (0.99999994f32, true),
        (1.00001, true),
        (0.99, false),
        (f32::NAN, false),
    ] {
        b[end - 4..].copy_from_slice(&w.to_le_bytes());
        let result = add_glb(&f, &source(&serde_json::to_vec(&j).unwrap(), &b));
        assert_eq!(result.is_ok(), ok, "{w}");
    }
    b[end - 4..].copy_from_slice(&1_f32.to_le_bytes());
    j["nodes"][1] = json!({"matrix":[1,0,0,0.000001,0,1,0,0,0,0,1,0,1,0,0,0.99999994]});
    // PowerPoint ignores a node matrix whose last row is not exact.
    assert!(add_glb(&f, &source(&serde_json::to_vec(&j).unwrap(), &b)).is_err());
    j["nodes"][1]["matrix"][3] = json!(0);
    assert!(add_glb(&f, &source(&serde_json::to_vec(&j).unwrap(), &b)).is_err());
    j["nodes"][1]["matrix"][15] = json!(1);
    let exact = add_glb(&f, &source(&serde_json::to_vec(&j).unwrap(), &b)).unwrap();
    assert_eq!(fit(&xml(&exact, 1)), expected);
    j["nodes"][1] = json!({"translation":[1,0,0]});
    j["skins"][0]["joints"] = json!([1, 2]);
    let err = add_glb(&f, &source(&serde_json::to_vec(&j).unwrap(), &b)).unwrap_err();
    assert!(err.message().contains("skin"), "{err}");
}

#[test]
fn a_point_material_can_break_export_beside_a_surface() {
    let (mut doc, b) = triangle();
    doc["materials"]
        .as_array_mut()
        .unwrap()
        .push(json!({"normalTexture":{"index":0}}));
    doc["textures"] = json!([{"extensions":{"EXT_texture_webp":{"source":0}}}]);
    doc["images"] = json!([{"uri":PNG}]);
    let points = json!({"attributes":{"POSITION":0},"mode":0,"material":1});
    doc["meshes"][0]["primitives"]
        .as_array_mut()
        .unwrap()
        .push(points.clone());
    let err = add_glb(&new(), &source(&serde_json::to_vec(&doc).unwrap(), &b)).unwrap_err();
    assert!(err.message().contains("PNG or JPEG"));
    doc["meshes"][0]["primitives"].as_array_mut().unwrap().pop();
    doc["meshes"]
        .as_array_mut()
        .unwrap()
        .push(json!({"primitives":[points]}));
    doc["nodes"].as_array_mut().unwrap().push(json!({"mesh":1}));
    doc["scenes"]
        .as_array_mut()
        .unwrap()
        .push(json!({"nodes":[1]}));
    add_glb(&new(), &source(&serde_json::to_vec(&doc).unwrap(), &b)).unwrap();
}

#[test]
fn specular_glossiness_textures_need_a_drawable_source() {
    let (mut doc, b) = triangle();
    let file = add_glb(&new(), GLB).unwrap();
    let extension = "KHR_materials_pbrSpecularGlossiness";
    doc["extensionsUsed"] = json!([extension, "EXT_texture_webp"]);
    doc["images"] = json!([{"uri":PNG}]);
    for slot in ["diffuseTexture", "specularGlossinessTexture"] {
        doc["materials"][0]["extensions"][extension] = json!({slot:{"index":0}});
        for texture in [
            json!({}),
            json!({"extensions":{"EXT_texture_webp":{"source":0}}}),
        ] {
            doc["textures"] = json!([texture]);
            let data = source(&serde_json::to_vec(&doc).unwrap(), &b);
            let e = add_glb(&file, &data).unwrap_err();
            assert!(e.message().contains("PNG or JPEG"), "{e}");
            let e = file
                .set(FIRST, Props::from_wire([("PaTh", data.as_str())]))
                .unwrap_err();
            assert_eq!(e.code(), Code::UnsupportedProperty);
            assert_eq!(e.property_wire(), Some("PaTh"));
            doc["textures"][0]["source"] = json!(0);
            add_glb(&file, &source(&serde_json::to_vec(&doc).unwrap(), &b)).unwrap();
        }
    }
    doc["materials"][0]["extensions"] = json!({"KHR_materials_clearcoat":{"clearcoatTexture":{"index":0}},
        "KHR_materials_transmission":{"transmissionTexture":{"index":0}}});
    doc["textures"] = json!([{}]);
    add_glb(&file, &source(&serde_json::to_vec(&doc).unwrap(), &b)).unwrap();
}

#[test]
fn a_bad_inline_texture_does_not_hide_later_shared_models_on_replay() {
    use litchi_opc::OpcPackage;
    let (mut doc, b) = triangle();
    doc["materials"][0]["emissiveTexture"] = json!({"index":0});
    doc["textures"] = json!([{"source":0}]);
    doc["images"] = json!([{"uri":PNG}]);
    let original = add_glb(&new(), &source(&serde_json::to_vec(&doc).unwrap(), &b)).unwrap();
    let file = original
        .batch([model(), model()], BatchMode::Atomic)
        .unwrap()
        .into_file();
    let mut package =
        OpcPackage::from_bytes(&file.to_bytes().unwrap(), Default::default()).unwrap();
    let name = package
        .iter_parts()
        .map(|p| p.partname().clone())
        .find(|name| {
            name.as_str().ends_with(".glb")
                && package
                    .get_part(name)
                    .unwrap()
                    .blob()
                    .windows(8)
                    .any(|b| b == b"iVBORw0K")
        })
        .unwrap();
    let part = package.get_part_mut(&name).unwrap();
    let mut payload = part.blob().to_vec();
    let at = payload.windows(8).position(|b| b == b"iVBORw0K").unwrap();
    payload[at..at + 8].fill(b'A');
    part.set_blob(payload);
    let mut bytes = Vec::new();
    package.write_to(std::io::Cursor::new(&mut bytes)).unwrap();
    let dump = litchi_ops::open_bytes(bytes).unwrap().dump().unwrap();
    let models: Vec<_> = dump
        .items()
        .iter()
        .filter(|i| i.kind.as_deref() == Some("model3d"))
        .collect();
    assert_eq!(models.len(), 2);
    assert!(
        dump.warnings()
            .iter()
            .any(|w| w.property_wire() == Some("model3d"))
    );
    for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
        let replay = litchi_ops::create(FileFormat::Pptx)
            .unwrap()
            .batch(dump.items(), mode)
            .unwrap();
        assert_eq!(replay.file().query("model3d").unwrap().count(), 2);
    }
}

#[test]
fn active_texture_signatures_are_checked_within_the_image_view() {
    let (mut doc, mut b) = triangle();
    doc["materials"][0]["emissiveTexture"] = json!({"index":0});
    doc["textures"] = json!([{"source":0}]);
    let blank = new();
    let file = add_glb(&blank, GLB).unwrap();
    let check = |doc: &Value, b: &[u8]| {
        let data = source(&serde_json::to_vec(doc).unwrap(), b);
        let e = add_glb(&blank, &data).unwrap_err();
        assert!(e.message().contains("PNG or JPEG"), "{e}");
        let e = file
            .set(
                FIRST,
                Props::from_wire([("name", "ignored"), ("pAtH", data.as_str())]),
            )
            .unwrap_err();
        assert_eq!(e.code(), Code::InvalidValue);
        assert_eq!(e.property_wire(), Some("pAtH"));
    };
    doc["images"] = json!([{"mimeType":"image/png","bufferView":0}]);
    check(&doc, &b);
    doc["images"] = json!([{"uri":"data:image/png;base64,YmFk"}]);
    check(&doc, &b);
    doc["images"] = json!([{"uri":PNG},{"bufferView":0,"mimeType":"image/png"}]);
    add_glb(&file, &source(&serde_json::to_vec(&doc).unwrap(), &b)).unwrap();
    // PowerPoint cannot export a deck whose texture URI is not Base64.
    doc["images"][0] = json!({"uri":"data:image/png,%89PNG%0D%0A%1A%0A"});
    check(&doc, &b);
    doc["images"][0] = json!({"uri":PNG.replace("base64,i", "base64,%69").replace('=', "%3D")});
    add_glb(&file, &source(&serde_json::to_vec(&doc).unwrap(), &b)).unwrap();
    doc["images"][0] = json!({"mimeType":"image/png","bufferView":3});
    doc["bufferViews"]
        .as_array_mut()
        .unwrap()
        .push(json!({"byteOffset":92,"buffer":0,"byteLength":1}));
    doc["buffers"][0]["byteLength"] = json!(104);
    b[..4].copy_from_slice(&104u32.to_le_bytes());
    b.extend(b"\x89PNG\r\n\x1a\n1234");
    check(&doc, &b);
    doc["bufferViews"][3]["byteLength"] = json!(12);
    for sig in [
        b"\x89PNG\r\n\x1a\n1234",
        b"\xff\xd8\xff123456789",
        b"GIF89a123456",
        b"BM1234567890",
        b"RIFF1234WEBP",
    ] {
        b[100..].copy_from_slice(sig);
        add_glb(&blank, &source(&serde_json::to_vec(&doc).unwrap(), &b)).unwrap();
    }
    b[108..].copy_from_slice(b"WAVE");
    check(&doc, &b);
}

#[test]
fn optional_meshopt_fallback_is_named() {
    let (mut doc, b) = triangle();
    doc["extensionsUsed"] = json!(["EXT_meshopt_compression"]);
    doc["buffers"]
        .as_array_mut()
        .unwrap()
        .push(json!({"byteLength":80,"extensions":{"EXT_meshopt_compression":{"fallback":true}}}));
    let err = add_glb(&new(), &source(&serde_json::to_vec(&doc).unwrap(), &b)).unwrap_err();
    assert!(err.message().contains("meshopt"), "{err}");
    doc["buffers"].as_array_mut().unwrap().pop();
    add_glb(&new(), &source(&serde_json::to_vec(&doc).unwrap(), &b)).unwrap();
}
