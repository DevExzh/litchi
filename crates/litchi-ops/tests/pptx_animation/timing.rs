//! Inspect the physical timing part as well as the public projection.
use super::*;
use std::io::Cursor;

fn xml(file: &File) -> String {
    slide_xml(file, 1)
}

fn slide_xml(file: &File, slide: usize) -> String {
    use std::io::Read;
    let mut z = zip::ZipArchive::new(Cursor::new(file.to_bytes().unwrap())).unwrap();
    let mut xml = String::new();
    z.by_name(&format!("ppt/slides/slide{slide}.xml"))
        .unwrap()
        .read_to_string(&mut xml)
        .unwrap();
    xml
}

fn rewrite(file: &File, change: impl FnOnce(String) -> String) -> File {
    let bytes = file.to_bytes().unwrap();
    let mut pkg = litchi_opc::OpcPackage::from_bytes(&bytes, Default::default()).unwrap();
    let part = pkg
        .get_part_mut(&litchi_opc::PackURI::new("/ppt/slides/slide1.xml").unwrap())
        .unwrap();
    part.set_blob(change(String::from_utf8(part.blob().to_vec()).unwrap()).into_bytes());
    let mut out = Vec::new();
    pkg.write_to(Cursor::new(&mut out)).unwrap();
    litchi_ops::open_bytes(out).unwrap()
}

#[test]
fn fade_keeps_foreign_attributes_and_untouched_siblings() {
    let d = add(&deck(), SHAPE, &["effect=fade"]);
    let s = xml(&d);
    assert!(s.contains(r#"filter="fade"><p:cBhvr><p:cTn id="7" dur="500"/>"#));
    assert!(s.contains(r#"<p:bldP spid="2" grpId="0" animBg="1"/>"#));
    let d = rewrite(&d, |s| {
        s.replace(
            r#"nodeType="clickEffect""#,
            r#"nodeType="clickEffect" xmlns:x="urn:producer" x:hint="keep""#,
        )
        .replace(
            "</p:timing>",
            r#"<p:extLst><p:ext uri="custom"/></p:extLst></p:timing>"#,
        )
        .replace(r#"id="7" dur"#, r#"id="500" dur"#)
        .replace("?><p:sld", "?>\r\n<p:sld")
        .replace(r#"delay="indefinite"/>"#, r#"delay="indefinite" />"#)
    });
    let original = xml(&d);
    let changed = d
        .set(FIRST, wire_entries(["duration=800", "delay=173"]))
        .unwrap();
    assert_eq!(
        xml(&changed),
        original
            .replacen(r#"dur="500""#, r#"dur="800""#, 1)
            .replace(
                r#"x:hint="keep"><p:stCondLst><p:cond delay="0""#,
                r#"x:hint="keep"><p:stCondLst><p:cond delay="173""#
            )
    );
    let added = add(&changed, SHAPE, &["effect=appear"]);
    let s = xml(&added);
    assert!(s.contains(r#"id="501""#));
    assert!(s.contains(r#"<p:bldP spid="2" grpId="1""#));
    assert_eq!(
        xml(&added.remove("/slide[1]/animation[2]").unwrap()),
        xml(&changed)
    );
    assert!(xml(&added.remove(SHAPE).unwrap()).contains(r#"<p:ext uri="custom"/>"#));
}

#[test]
fn all_exits_hide_last_and_fly_keeps_its_direction() {
    for name in [
        "appear", "fade", "fly", "zoom", "float", "wipe", "split", "wheel", "bounce",
    ] {
        let f = add(
            &deck(),
            SHAPE,
            &[&format!("effect={name}"), "class=exit", "duration=500"],
        );
        let s = xml(&f);
        let (_, last) = s.rsplit_once("<p:set>").unwrap();
        assert!(
            last.contains(r#"dur="1" fill="hold"><p:stCondLst><p:cond delay="499"/>"#),
            "{name}"
        );
        assert!(last.contains(r#"val="hidden""#));
    }
    let f = add(&deck(), SHAPE, &["effect=fly", "direction=left"]);
    let exit = f.set(FIRST, wire_entries(["class=exit"])).unwrap();
    assert_eq!(get(&exit, FIRST, "direction"), "left");
    assert!(xml(&exit).contains(r#"presetSubtype="8""#));
}

#[test]
fn paragraph_builds_and_ranges_are_not_coerced_to_the_wrong_target() {
    let file = deck()
        .set(SHAPE, wire_entries(["text=one\ntwo\nthree"]))
        .unwrap();
    let f = add(
        &file,
        "/slide[1]/shape[1]/paragraph[3]",
        &["effect=appear", "duration=400"],
    );
    let s = xml(&f);
    assert!(s.contains(r#"build="p""#));
    assert!(s.contains(r#"<p:set><p:cBhvr><p:cTn id="6" dur="1""#));
    let range = rewrite(&f, |s| s.replace(r#"st="2" end="2""#, r#"st="0" end="2""#));
    let replaced = f.set(SHAPE, wire_entries(["text=one"])).unwrap();
    for f in [range, replaced] {
        let d = f.dump().unwrap();
        assert_eq!(
            d.warnings()
                .iter()
                .filter(|e| e.property_wire() == Some("animation"))
                .count(),
            1
        );
        assert!(
            !d.items()
                .iter()
                .any(|i| i.kind.as_deref() == Some("animation"))
        );
        litchi_ops::create(FileFormat::Pptx)
            .unwrap()
            .batch(d.into_items(), BatchMode::Atomic)
            .unwrap();
    }
}

#[test]
fn add_a_main_sequence_beside_interactive_effects() {
    let bytes = include_bytes!("../../../../test-data/ooxml/pptx/trigger.pptx");
    let original = litchi_ops::open_bytes(bytes.to_vec()).unwrap();
    let d = add(&original, SHAPE, &["effect=fade"]);
    let before = xml(&original);
    let before = &before[before.find("<p:seq ").unwrap()..before.rfind("</p:seq>").unwrap() + 8];
    assert!(xml(&d).contains(before));
    assert_eq!(get(&d, "/slide[1]/animation[4]", "effect"), "fade");
}

#[test]
fn a_trigger_edit_preserves_foreign_effect_metadata_but_cannot_discard_group_metadata() {
    let d = add(&deck(), SHAPE, &["effect=fade"]);
    let hint = r#"xmlns:z="urn:producer" z:hint="preserve""#;
    let d = rewrite(&d, |s| s.replace(r#"id="5""#, &format!(r#"id="5" {hint}"#)));
    let changed = d.set(FIRST, wire_entries(["trigger=with"])).unwrap();
    assert!(xml(&changed).contains(hint));
    assert!(xml(&changed).contains(r#"<p:tn val="2"/>"#));
    let custom = rewrite(&d, |s| s.replace(r#"id="3""#, &format!(r#"id="3" {hint}"#)));
    let err = custom
        .set(FIRST, wire_entries(["trigger=with"]))
        .unwrap_err();
    assert_eq!(err.code(), Code::UnsupportedProperty);
    assert!(xml(&custom.set(FIRST, wire_entries(["delay=200"])).unwrap()).contains(hint));
}

#[test]
fn removing_the_last_main_effect_restores_the_slide() {
    for (bytes, slide) in [
        // Interactive effects only.
        (
            include_bytes!("../../../../test-data/ooxml/pptx/trigger.pptx").as_slice(),
            1,
        ),
        // Media playback only.
        (
            include_bytes!(
                "../../../../test-data/microsoft-office/powerpoint/powerpoint-media-objects.pptx"
            )
            .as_slice(),
            2,
        ),
    ] {
        let original = litchi_ops::open_bytes(bytes.to_vec()).unwrap();
        let before = slide_xml(&original, slide);
        assert!(before.contains("<p:timing"));
        let shape = format!("/slide[{slide}]/shape[1]");
        let changed = original
            .add(
                &shape,
                NewNode::wire("animation").prop(Key::wire("effect"), "fade"),
            )
            .unwrap();
        assert!(slide_xml(&changed.file, slide).contains("mainSeq"));
        let removed = changed.file.remove(&changed.path).unwrap();
        assert_eq!(slide_xml(&removed, slide), before);
    }

    let plain = deck();
    let added = add(&plain, SHAPE, &["effect=fade"]);
    assert_eq!(xml(&added.remove(FIRST).unwrap()), xml(&plain));
}

#[test]
fn an_emptied_timing_tree_keeps_only_foreign_siblings() {
    let d = add(&deck(), SHAPE, &["effect=fade"]);
    let root = rewrite(&d, |s| {
        s.replace(
            r#"nodeType="tmRoot""#,
            r#"nodeType="tmRoot" xmlns:x="urn:producer" x:hint="keep""#,
        )
    });
    assert!(!xml(&root.remove(FIRST).unwrap()).contains("p:timing"));
    let ext = r#"<p:extLst><p:ext uri="custom"/></p:extLst>"#;
    let sibling = rewrite(&d, |s| {
        s.replace("</p:timing>", &format!("{ext}</p:timing>"))
    });
    assert!(xml(&sibling.remove(FIRST).unwrap()).contains(&format!("<p:timing>{ext}</p:timing>")));
    // A group that has more than its effects stays, without an empty list.
    let end = r#"</p:childTnLst><p:endCondLst><p:cond delay="indefinite"/></p:endCondLst></p:cTn></p:par></p:childTnLst></p:cTn><p:prev"#;
    let custom = rewrite(&add(&d, SHAPE, &["effect=wipe"]), |s| {
        s.replace(
            "</p:childTnLst></p:cTn></p:par></p:childTnLst></p:cTn><p:prev",
            end,
        )
    });
    let s = xml(&custom.remove("/slide[1]/animation[2]").unwrap());
    assert!(s.contains("<p:endCondLst>"));
    assert!(!s.contains("<p:childTnLst></p:childTnLst>"));
}
