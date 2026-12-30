//! Slide zoom links in the graphic frame and picture fallback.
#![cfg(feature = "pptx")]

use litchi_core::FileFormat;
use litchi_ops::{
    BatchItem, BatchMode, Code, File, Key, NewNode, OpenOptions, Props, SourceMode,
    props::wire_entries,
};

const FIRST: &str = "/slide[1]/zoom[1]";
const SOURCE: &str = "/slide[1]";
const VALUES: [&str; 8] = [
    "target=2",
    "x=1cm",
    "y=2cm",
    "width=5cm",
    "height=3cm",
    "name=A & B",
    "returnToParent=true",
    "transitionDur=700",
];
const OTHER: [&str; 8] = [
    "slide=3",
    "x=2cm",
    "y=3cm",
    "width=6cm",
    "height=4cm",
    "name=New",
    "returntoparent=false",
    "transitiondur=1234",
];

fn deck() -> File {
    let mut deck = litchi_ops::create(FileFormat::Pptx).unwrap();
    for _ in 0..3 {
        deck = deck
            .add(
                "/",
                NewNode::wire("slide").prop(Key::wire("layout"), "Blank"),
            )
            .unwrap()
            .file;
    }
    deck
}
fn zoomed() -> File {
    deck()
        .add(
            SOURCE,
            NewNode::wire("slide-zoom")
                .with_props(wire_entries(VALUES))
                .unwrap(),
        )
        .unwrap()
        .file
}
fn get(file: &File, path: &str, key: &str) -> String {
    file.get(path)
        .unwrap()
        .view()
        .format()
        .unwrap()
        .find(|p| p.key() == key)
        .unwrap_or_else(|| panic!("{path} lacks {key}"))
        .value()
        .to_string()
}

#[test]
fn links_round_trip_and_undo() {
    let file = zoomed();
    let bytes = file.to_bytes().unwrap();
    for mode in [SourceMode::Auto, SourceMode::Eager] {
        let file =
            litchi_ops::open_bytes_with(bytes.clone(), &OpenOptions::new().source_mode(mode))
                .unwrap();
        assert_eq!(file.query("zoom[target=2]").unwrap().count(), 1);
        assert_eq!(get(&file, "/slide[1]/slidezoom[1]", "name"), "A & B");
        assert_eq!(get(&file, "/slide[1]/picture[1]", "link"), "slide[2]");
        for prop in VALUES {
            let (k, v) = prop.split_once('=').unwrap();
            let actual = get(&file, FIRST, k);
            assert_eq!(actual, v);
            let same = file
                .set(FIRST, Props::new().with(Key::wire(k), actual))
                .unwrap();
            assert!(same.to_bytes().unwrap() == file.to_bytes().unwrap(), "{k}");
        }
        let changed = file
            .edit(|edit| edit.set(FIRST, wire_entries(OTHER)))
            .unwrap();
        assert_eq!(get(changed.file(), FIRST, "target"), "3");
        assert_eq!(
            get(changed.file(), "/slide[1]/picture[1]", "link"),
            "slide[3]"
        );
        assert_eq!(get(changed.file(), FIRST, "name"), "New");
        assert!(
            changed
                .patch()
                .inverse()
                .apply(changed.file())
                .unwrap()
                .to_bytes()
                .unwrap()
                == file.to_bytes().unwrap()
        );
        let removed = changed.file().remove(FIRST).unwrap();
        assert!(removed.get(FIRST).is_err());
        assert!(removed.get("/slide[1]/picture[1]").is_err());
        assert!(removed.remove("/slide[3]").is_ok());
    }
}

#[test]
fn forward_targets_and_staged_changes_in_both_modes() {
    let file = zoomed();
    let items = file.dump().unwrap().into_items();
    for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
        let replay = litchi_ops::create(FileFormat::Pptx)
            .unwrap()
            .batch(&items, mode)
            .unwrap();
        let mut a = BatchItem::new("set");
        a.path = Some(FIRST.into());
        a.props = Some(Props::from_wire(OTHER.map(|p| p.split_once('=').unwrap())));
        let mut b = a.clone();
        b.props = Some(Props::from_wire(VALUES.map(|p| p.split_once('=').unwrap())));
        let batch = replay.file().batch([a, b], mode).unwrap();
        for prop in VALUES {
            let k = prop.split_once('=').unwrap().0;
            assert_eq!(get(replay.file(), FIRST, k), get(&file, FIRST, k));
            assert_eq!(get(batch.file(), FIRST, k), get(&file, FIRST, k));
        }
    }
}

#[test]
fn aliases_conflicts_and_defaults() {
    let f = deck()
        .add(SOURCE, NewNode::wire("zoom").prop(Key::wire("slide"), 2))
        .unwrap()
        .file;
    assert_eq!(get(&f, FIRST, "transitionDur"), "1000");
    assert_eq!(get(&f, FIRST, "returnToParent"), "true");
    for keys in [["slide=2", "target=3"], ["target=3", "slide=2"]] {
        assert!(f.set(FIRST, wire_entries(keys)).is_err());
    }
    for field in [
        "slide=0",
        "target=5",
        "transitionDur=-1",
        "width=0cm",
        "returnToParent=garbage",
    ] {
        let e = f
            .set(FIRST, wire_entries([field, "name=Another"]))
            .unwrap_err();
        assert_eq!(e.code(), Code::InvalidValue, "{field}");
    }
    let two = f
        .add(SOURCE, NewNode::wire("zoom").prop(Key::wire("target"), 3))
        .unwrap()
        .file;
    assert_eq!(get(&two.remove(FIRST).unwrap(), FIRST, "target"), "3");
}

#[test]
fn power_point_frame_types_and_metadata() {
    let file = litchi_ops::open_bytes(
        include_bytes!(
            "../../../test-data/microsoft-office/powerpoint/powerpoint-master-motion.pptx"
        )
        .to_vec(),
    )
    .unwrap();
    assert_eq!(file.query("zoom").unwrap().count(), 3);
    assert_eq!(get(&file, FIRST, "type"), "summary");
    let slide = "/slide[2]/zoom[1]";
    assert_eq!(get(&file, slide, "target"), "6");
    assert_eq!(get(&file, slide, "transitionDur"), "700");
    assert_eq!(get(&file, "/slide[3]/zoom[1]", "type"), "section");
    assert!(file.remove(FIRST).is_err());
    let e = file
        .set(FIRST, wire_entries(["TrAnSiTionDur=500"]))
        .unwrap_err();
    assert_eq!(e.code(), Code::UnsupportedProperty);
    assert_eq!(e.property_wire(), Some("TrAnSiTionDur"));
    let next = file
        .set(slide, wire_entries(["slide=4", "name=Next", "width=9cm"]))
        .unwrap();
    assert_eq!(get(&next, slide, "target"), "4");
    assert_eq!(get(&next, slide, "name"), "Next");
}

#[test]
fn shared_relationships_follow_slide_order() {
    let f = zoomed()
        .add(SOURCE, NewNode::wire("zoom").prop(Key::wire("target"), 2))
        .unwrap()
        .file;
    let f = f.move_to("/slide[2]", litchi_ops::Placement::End).unwrap();
    assert_eq!(get(&f, FIRST, "target"), "3");
    let second = "/slide[1]/zoom[2]";
    let f = f.set(FIRST, wire_entries(["target=2"])).unwrap();
    assert_eq!(get(&f, second, "target"), "3");
    assert_eq!(get(&f, "/slide[1]/picture[2]", "link"), "slide[3]");
    let f = f.remove("/slide[3]").unwrap();
    assert!(f.get(second).is_err());
    assert_eq!(get(&f, FIRST, "target"), "2");
}

#[test]
fn grouped_zoom_additions_and_warning_mode() {
    use litchi_ops::batch::{Options, Unsupported};
    let mut add = BatchItem::new("add");
    add.parent = Some(SOURCE.into());
    add.kind = Some("zoom".into());
    add.props = Some(Props::from_wire([("slide", 2)]));
    let deck = deck();
    let batch = deck.batch(vec![add; 12], BatchMode::Atomic).unwrap();
    assert_eq!(batch.file().query("zoom[target=2]").unwrap().count(), 12);
    let f = batch.file();
    let all = "/slide[1]/zoom[target=2]";
    let renamed = f
        .set(all, wire_entries(["name=Gallery", "width=4cm"]))
        .unwrap();
    assert_eq!(renamed.query("zoom[name=Gallery]").unwrap().count(), 12);
    assert_eq!(get(&renamed, "/slide[1]/zoom[12]", "width"), "4cm");
    let removed = renamed.remove(all).unwrap();
    assert_eq!(removed.query("zoom").unwrap().count(), 0);
    let mut item = BatchItem::new("set");
    item.path = Some(FIRST.into());
    item.props = Some(Props::from_wire([
        ("TyPe", "summary"),
        ("OddKey", "ignored"),
        ("name", "Renamed"),
    ]));
    let options = Options::new().unsupported(Unsupported::Warn);
    let updated = f.apply_with(&item, &options).unwrap();
    assert_eq!(updated.value().warnings[0].property_wire(), Some("TyPe"));
    assert_eq!(updated.value().warnings[1].property_wire(), Some("OddKey"));
    assert_eq!(get(updated.file(), FIRST, "name"), "Renamed");
    item.props = Some(Props::from_wire([("sLiDe", "999"), ("name", "Renamed")]));
    let err = f.apply_with(&item, &options).unwrap_err();
    assert_eq!(err.code(), Code::InvalidValue);
    assert_eq!(err.property_wire(), Some("sLiDe"));
}

#[test]
fn copying_a_slide_keeps_the_zoom_and_the_fallback_in_agreement() {
    for target in [1, 2] {
        let f = deck()
            .add(
                SOURCE,
                NewNode::wire("zoom").prop(Key::wire("target"), target),
            )
            .unwrap()
            .file;
        for mode in [SourceMode::Auto, SourceMode::Eager] {
            let source = litchi_ops::open_bytes_with(
                f.to_bytes().unwrap(),
                &OpenOptions::new().source_mode(mode),
            )
            .unwrap();
            let copy = source.add("/", NewNode::copy_from(SOURCE)).unwrap().file;
            let copy = litchi_ops::open_bytes(copy.to_bytes().unwrap()).unwrap();
            let path = "/slide[4]/zoom[1]";
            let expected = if target == 1 { "4" } else { "2" };
            assert_eq!(get(&copy, FIRST, "target"), target.to_string());
            assert_eq!(
                get(&copy, "/slide[4]/picture[1]", "link"),
                format!("slide[{expected}]")
            );
            assert_eq!(get(&copy, path, "target"), expected);
            // Reapplying the target checks the slide ID, creation ID and link.
            let again = copy
                .set(path, Props::from_wire([("target", expected)]))
                .unwrap();
            assert!(copy.to_bytes().unwrap() == again.to_bytes().unwrap());
            let copy = source
                .add("/", NewNode::copy_from("/slide[2]"))
                .unwrap()
                .file;
            assert_eq!(get(&copy, FIRST, "target"), target.to_string());
        }
    }
}

#[test]
fn consecutive_shapes_end_before_a_different_drawing() {
    let f = deck();
    let mut shape = BatchItem::new("add");
    shape.parent = Some(SOURCE.into());
    shape.kind = Some("shape".into());
    shape.props = Some(Props::from_wire([
        ("text", "Caption"),
        ("width", "2cm"),
        ("height", "1cm"),
    ]));
    let mut zoom = shape.clone();
    zoom.kind = Some("slide-zoom".into());
    zoom.props = Some(Props::from_wire([("target", 2)]));
    let mut animation = shape.clone();
    animation.parent = Some("/slide[1]/shape[1]".into());
    animation.kind = Some("animation".into());
    animation.props = Some(Props::from_wire([("effect", "fade")]));
    for last in [zoom, animation] {
        let mut items = vec![shape.clone(); 16];
        items.push(last);
        let a = f.batch(&items, BatchMode::Atomic).unwrap();
        assert_eq!(a.diagnostics().commits(), 2);
        let b = f.batch(&items, BatchMode::BestEffort).unwrap();
        assert_eq!(b.diagnostics().commits(), 2);
        assert_eq!(a.value().len(), 17);
        for (x, y) in a.value().iter().zip(b.value()) {
            let (litchi_ops::ItemResult::Applied(x), litchi_ops::ItemResult::Applied(y)) = (x, y)
            else {
                panic!("both batches must apply")
            };
            assert_eq!(x.path, y.path);
            assert_eq!(x.changed, y.changed);
        }
    }
}

fn slide_xml(f: &File, n: usize) -> String {
    let bytes = f.to_bytes().unwrap();
    let package = litchi_opc::OpcPackage::from_bytes(&bytes, Default::default()).unwrap();
    let path = litchi_opc::PackURI::new(format!("/ppt/slides/slide{n}.xml")).unwrap();
    String::from_utf8(package.get_part(&path).unwrap().blob().to_vec()).unwrap()
}

fn rewrite_slide(f: &File, n: usize, change: impl FnOnce(&str) -> String) -> File {
    let bytes = f.to_bytes().unwrap();
    let mut package = litchi_opc::OpcPackage::from_bytes(&bytes, Default::default()).unwrap();
    let path = litchi_opc::PackURI::new(format!("/ppt/slides/slide{n}.xml")).unwrap();
    let part = package.get_part_mut(&path).unwrap();
    part.set_blob(change(std::str::from_utf8(part.blob()).unwrap()).into_bytes());
    let mut bytes = Vec::new();
    package.write_to(std::io::Cursor::new(&mut bytes)).unwrap();
    litchi_ops::open_bytes(bytes).unwrap()
}

fn native() -> File {
    litchi_ops::open_bytes(
        include_bytes!(
            "../../../test-data/microsoft-office/powerpoint/powerpoint-master-motion.pptx"
        )
        .to_vec(),
    )
    .unwrap()
}

#[test]
fn retargeting_replaces_the_preview_but_preserves_an_author_cover() {
    let original = native();
    let path = "/slide[2]/zoom[1]";
    for cover in [false, true] {
        let file = if cover {
            rewrite_slide(&original, 2, |s| {
                s.replace("<pslz:zmPr ", r#"<pslz:zmPr imageType="cover" "#)
            })
        } else {
            original.clone()
        };
        let same = file.set(path, wire_entries(["target=6"])).unwrap();
        assert!(file.to_bytes().unwrap() == same.to_bytes().unwrap());
        let edited = file
            .edit(|e| e.set(path, wire_entries(["slide=4"])))
            .unwrap();
        let xml = slide_xml(edited.file(), 2);
        assert_eq!(
            xml.matches(r#"<a:blip r:embed="rId2""#).count(),
            if cover { 2 } else { 0 }
        );
        let bytes = edited.file().to_bytes().unwrap();
        let package = litchi_opc::OpcPackage::from_bytes(&bytes, Default::default()).unwrap();
        let part = package
            .get_part(&litchi_opc::PackURI::new("/ppt/slides/slide2.xml").unwrap())
            .unwrap();
        let image = part
            .rels()
            .iter()
            .find(|r| r.target_ref().contains("/zoom"));
        assert_eq!(image.is_some(), !cover);
        if let Some(image) = image {
            assert_eq!(
                xml.matches(&format!("r:embed=\"{}\"", image.r_id()))
                    .count(),
                2
            );
        }
        assert!(
            edited
                .patch()
                .inverse()
                .apply(edited.file())
                .unwrap()
                .to_bytes()
                .unwrap()
                == file.to_bytes().unwrap()
        );
    }
}

#[test]
fn omitted_zoom_names_its_slide() {
    let f = rewrite_slide(&zoomed(), 1, |s| {
        s.replace("sldId=\"257\"", "sldId=\"999\"")
    });
    assert!(
        f.dump()
            .unwrap()
            .warnings()
            .iter()
            .any(|e| e.property_wire() == Some("zoom") && e.message().contains(SOURCE))
    );
}

#[test]
fn a_zoom_yields_to_the_last_shape_when_history_is_tight() {
    // Each linked box retains both versions of the first box. The
    // ordinary items fit just below the 256 MiB snapshot limit. Rewriting
    // the slide once more for the zoom would take them over it.
    let mut shape = BatchItem::new("add");
    shape.parent = Some(SOURCE.into());
    shape.kind = Some("shape".into());
    shape.props = Some(Props::from_wire([
        ("width", "2cm"),
        ("height", "1cm"),
        ("text", "caption"),
        ("link", "https://example.org/"),
    ]));
    let mut items = vec![shape; 65];
    items[0].props = Some(Props::from_wire([
        ("width", "2cm"),
        ("height", "1cm"),
        ("text", "lead"),
    ]));
    let mut zoom = BatchItem::new("add");
    zoom.parent = Some(SOURCE.into());
    zoom.kind = Some("zoom".into());
    zoom.props = Some(Props::from_wire([("target", 2)]));
    items.push(zoom);
    let deck = deck().batch(items, BatchMode::Atomic).unwrap();
    let file = rewrite_slide(deck.file(), 1, |xml| {
        xml.replace(">lead<", &format!(">{}<", "x".repeat(2_050_000)))
    });
    let dump = file.dump().unwrap();
    assert!(
        dump.warnings()
            .iter()
            .any(|e| e.property_wire() == Some("zoom") && e.message().contains(SOURCE)),
        "{:?}",
        dump.warnings()
    );
    let items = dump.into_items();
    assert!(!items.iter().any(|it| it.kind.as_deref() == Some("zoom")));
    for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
        let replay = litchi_ops::create(FileFormat::Pptx)
            .unwrap()
            .batch(&items, mode)
            .unwrap();
        assert!(replay.file().get("/slide[1]/shape[66]").is_err());
        assert_eq!(
            replay
                .file()
                .get("/slide[1]/shape[65]")
                .unwrap()
                .view()
                .text()
                .unwrap()
                .unwrap(),
            "caption"
        );
        assert!(replay.diagnostics().snapshot_bytes() > 250 * 1024 * 1024);
    }
}
#[test]
fn dump_keeps_captions_above_and_backgrounds_below_zooms() {
    let mut f = deck();
    for t in ["background", "caption", "foreground"] {
        f = f
            .add(
                SOURCE,
                NewNode::wire("shape")
                    .with_props(wire_entries(["width=2cm", "height=1cm"]))
                    .unwrap()
                    .prop(Key::wire("text"), t),
            )
            .unwrap()
            .file;
    }
    for t in [2, 3] {
        f = f
            .add(SOURCE, NewNode::wire("zoom").prop(Key::wire("target"), t))
            .unwrap()
            .file;
    }
    for (i, z) in [(1, 2), (2, 4)] {
        f = f
            .set(
                &format!("{SOURCE}/picture[{i}]"),
                Props::from_wire([("zorder", z)]),
            )
            .unwrap();
    }
    let dump = f.dump().unwrap().into_items();
    for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
        let replay = litchi_ops::create(FileFormat::Pptx)
            .unwrap()
            .batch(&dump, mode)
            .unwrap();
        for (i, z) in [(1, "2"), (2, "4")] {
            assert_eq!(
                get(replay.file(), &format!("{SOURCE}/picture[{i}]"), "zorder"),
                z
            );
        }
        assert_eq!(get(replay.file(), "/slide[1]/shape[2]", "zorder"), "3");
    }
}

#[test]
fn removing_either_grouped_picture_after_grouping_matches_a_reopened_slide() {
    let pic = concat!(
        env!("CARGO_MANIFEST_DIR"),
        "/../../test-data/officecli/examples/ppt/ole/thumb-xlsx.png"
    );
    let file = zoomed()
        .add(SOURCE, NewNode::wire("picture").prop(Key::wire("src"), pic))
        .unwrap()
        .file;
    let members = "/slide[1]/picture[1],/slide[1]/picture[2]";
    let grouped = file
        .add(
            SOURCE,
            NewNode::wire("group").prop(Key::wire("shapes"), members),
        )
        .unwrap()
        .file;
    let reopened = litchi_ops::open_bytes(grouped.to_bytes().unwrap()).unwrap();
    let mut group = BatchItem::new("add");
    group.parent = Some(SOURCE.into());
    group.kind = Some("group".into());
    group.props = Some(Props::from_wire([("shapes", members)]));
    for index in [1, 2] {
        let path = format!("{SOURCE}/group[1]/picture[{index}]");
        let single = reopened.remove(&path).unwrap();
        let sibling = "/slide[1]/group[1]/picture[1]";
        let mut remove = BatchItem::new("remove");
        remove.path = Some(path.into());
        for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
            let batch = file.batch([group.clone(), remove.clone()], mode).unwrap();
            let saved = litchi_ops::open_bytes(batch.file().to_bytes().unwrap()).unwrap();
            assert_eq!(saved.query("picture").unwrap().count(), 1);
            assert_eq!(get(&saved, sibling, "id"), get(&single, sibling, "id"));
            assert_eq!(
                get(&saved, sibling, "fileSize"),
                get(&single, sibling, "fileSize")
            );
            let undo = batch.patch().inverse().apply(batch.file()).unwrap();
            assert!(undo.to_bytes().unwrap() == file.to_bytes().unwrap());
        }
    }
}

#[test]
fn removing_a_slide_removes_its_zoom_and_fallback() {
    let original = zoomed().to_bytes().unwrap();
    let file = litchi_ops::open_bytes(original.clone()).unwrap();
    let mut remove = BatchItem::new("remove");
    remove.path = Some("/slide[2]".into());
    let result = file.apply(&remove).unwrap();
    assert!(
        result
            .value()
            .warnings
            .iter()
            .any(|w| w.message().contains("zoom"))
    );
    let saved = litchi_ops::open_bytes(result.file().to_bytes().unwrap()).unwrap();
    assert!(saved.get(FIRST).is_err());
    assert!(saved.get("/slide[1]/picture[1]").is_err());
    assert!(
        result
            .patch()
            .inverse()
            .apply(result.file())
            .unwrap()
            .to_bytes()
            .unwrap()
            == original
    );
}

#[test]
fn copies_have_independent_zoom_identifiers() {
    let f = zoomed();
    let copy = f.add("/", NewNode::copy_from(SOURCE)).unwrap().file;
    let package =
        litchi_opc::OpcPackage::from_bytes(&copy.to_bytes().unwrap(), Default::default()).unwrap();
    let mut ids = Vec::new();
    for part in package.iter_parts() {
        if part.partname().as_str().starts_with("/ppt/slides/") {
            let xml =
                std::str::from_utf8(package.get_part(part.partname()).unwrap().blob()).unwrap();
            if let Some((_, id)) = xml.split_once("<pslz:zmPr id=\"") {
                ids.push(id.split('"').next().unwrap().to_owned())
            }
        }
    }
    assert_eq!(ids.len(), 2);
    assert_ne!(ids[0], ids[1]);
    assert_eq!(get(&copy, "/slide[4]/zoom[1]", "target"), "2");
}

#[test]
fn slide_creation_id_at_the_end_of_a_formatted_slide() {
    let source = rewrite_slide(&deck(), 2, |s| {
        format!("{}\n", s.replace("</p:cSld>", "<p:extLst/></p:cSld>"))
    });
    let added = source
        .add(SOURCE, NewNode::wire("zoom").prop(Key::wire("target"), 2))
        .unwrap()
        .file;
    let dest = slide_xml(&added, 2);
    assert_eq!(dest.matches("<p:extLst").count(), 1);
    let id = dest
        .split_once("creationId")
        .unwrap()
        .1
        .split_once("val=\"")
        .unwrap()
        .1
        .split('"')
        .next()
        .unwrap();
    assert!(slide_xml(&added, 1).contains(&format!("cId=\"{id}\"")));
    let duplicate = rewrite_slide(&added, 2, |s| {
        s.replace("</p:cSld>", "<p:extLst/></p:cSld>")
    });
    assert!(
        duplicate
            .add(SOURCE, NewNode::wire("zoom").prop(Key::wire("target"), 2))
            .is_err()
    );
}

#[test]
fn emptying_a_zoom_section_disables_its_fallback_and_undo_restores_both_slides() {
    let source = native();
    let mut last = BatchItem::new("remove");
    last.path = Some("/slide[7]".into());
    let mut first = last.clone();
    first.path = Some("/slide[6]".into());
    for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
        let result = source.batch([last.clone(), first.clone()], mode).unwrap();
        let reopened = litchi_ops::open_bytes(result.file().to_bytes().unwrap()).unwrap();
        assert_eq!(get(&reopened, "/section[3]", "slideCount"), "0");
        assert_eq!(slide_xml(&reopened, 1).matches("hlinksldjump").count(), 1);
        assert!(!slide_xml(&reopened, 3).contains("hlinksldjump"));
        let undo = result.patch().inverse().apply(result.file()).unwrap();
        assert!(undo.to_bytes().unwrap() == source.to_bytes().unwrap());
    }
}

#[test]
fn opaque_use_of_a_shared_jump_prevents_a_partial_deletion() {
    let file = rewrite_slide(&native(), 3, |xml| {
        xml.replace("</p:sld>",r#"<p:extLst><p:ext uri="urn:test"><x:ref xmlns:x="urn:test" r:id="rId3"/></p:ext></p:extLst></p:sld>"#)
    });
    let bytes = file.to_bytes().unwrap();
    let e = file.remove("/slide[6]").unwrap_err();
    assert!(e.message().contains("shares a slide jump"), "{e}");
    assert!(file.to_bytes().unwrap() == bytes);
}

#[test]
fn animated_zoom_refusal_identifies_its_source() {
    let f = zoomed();
    let id = get(&f, "/slide[1]/picture[1]", "id");
    let f = rewrite_slide(&f, 1, |xml| {
        xml.replace("</p:sld>", &format!(r#"<p:timing><p:bldLst><p:bldP spid="{id}" grpId="0"/></p:bldLst></p:timing></p:sld>"#))
    });
    let e = f.remove("/slide[2]").unwrap_err();
    assert!(
        e.message().contains("A & B") && e.message().contains("slide 1"),
        "{e:?} {}",
        e.message()
    );
}
