//! Worksheet picture edits through both package owners.

use super::{NewNode, PNG, prop, props, reopen, workbook};

#[test]
fn picture_crop_opacity_and_shared_clicks() {
    use litchi_ops::Key;
    let path = "/Sheet1/picture[1]";
    let link = "https://example.org/a?x=1&b=2";
    let picture = || {
        NewNode::wire("picture")
            .prop(Key::wire("src"), PNG)
            .prop(Key::wire("hyperlink"), link)
    };
    let file = workbook()
        .add(
            "/Sheet1",
            picture()
                .prop(Key::wire("crop.l"), "12.5%")
                .prop(Key::wire("cropTop"), "2")
                .prop(Key::wire("crop.r"), "3")
                .prop(Key::wire("cropBottom"), "0")
                .prop(Key::wire("decorative"), true)
                .prop(Key::wire("opacity"), "75%"),
        )
        .unwrap()
        .file;
    let file = file.add("/Sheet1", picture()).unwrap().file;
    for eager in [false, true] {
        let file = reopen(&file, eager);
        let before = file.to_bytes().unwrap();
        let picture = file.get(path).unwrap();
        assert_eq!(
            picture.get(litchi_ops::keys::picture::CROP_LEFT).unwrap(),
            Some(12.5)
        );
        assert_eq!(
            picture
                .get(litchi_ops::keys::xlsx::picture::OPACITY)
                .unwrap(),
            Some(0.75)
        );
        let cropped = file
            .set(path, props! {Key::wire("srcRect") => "b=1.25%,l=4"})
            .unwrap();
        assert_eq!(prop(&cropped, path, "crop").as_deref(), Some("4,2,3,1.25"));
        for (key, value) in [
            ("crop", "12.5,2,3,0"),
            ("cropLeft", "12.5"),
            ("opacity", "0.75"),
            ("decorative", "true"),
            ("hyperlink", link),
        ] {
            assert_eq!(prop(&file, path, key).as_deref(), Some(value), "{key}");
            let same = file.set(path, props! {Key::wire(key) => value}).unwrap();
            assert_eq!(same.to_bytes().unwrap(), before, "{key}");
        }
        let tx = file
            .edit(|edit| {
                edit.set(
                    path,
                    props! {
                        Key::wire("srcRect") => "5,6",
                        Key::wire("opacity") => 0.25,
                        Key::wire("decorative") => false,
                        Key::wire("hyperlink") => "none"
                    },
                )
            })
            .unwrap();
        let restored = tx.patch().inverse().apply(tx.file()).unwrap();
        assert_eq!(restored.to_bytes().unwrap(), before);
        let after = reopen(tx.file(), eager);
        assert_eq!(prop(&after, path, "crop").as_deref(), Some("6,5,6,5"));
        assert_eq!(prop(&after, path, "opacity").as_deref(), Some("0.25"));
        assert_eq!(prop(&after, path, "decorative"), None);
        assert_eq!(prop(&after, path, "hyperlink"), None);
        assert_eq!(
            prop(&after, "/Sheet1/picture[2]", "hyperlink").as_deref(),
            Some(link)
        );
        for props in [
            props! {Key::wire("cropLeft") => "5", Key::wire("crop.l") => "6"},
            props! {Key::wire("crop.b") => "0", Key::wire("crop") => "1"},
            props! {Key::wire("srcRect") => "1", Key::wire("crop.t") => "5"},
            props! {Key::wire("srcRect") => "r=1", Key::wire("crop.t") => "5"},
            props! {Key::wire("srcRect") => "t=3,T=4", Key::wire("opacity") => "1"},
            props! {Key::wire("opacity") => "0.5", Key::wire("opacity") => "0.5"},
            props! {Key::wire("hyperlink") => link, Key::wire("hyperlink") => "none"},
            props! {Key::wire("alt") => "new", Key::wire("crop") => "1,2,3"},
            props! {Key::wire("crop.l") => "97", Key::wire("decorative") => false},
            props! {Key::wire("alt") => "new", Key::wire("opacity") => "1.1"},
            props! {Key::wire("alt") => "new", Key::wire("hyperlink") => "#Sheet1!A1"},
        ] {
            assert!(file.set(path, props).is_err());
        }
        assert_eq!(file.to_bytes().unwrap(), before);
    }
}

const LINKS: &[u8] = include_bytes!("../../../../test-data/poi/test-data/openxml4j/50154.xlsx");
const SHAPES: &[u8] =
    include_bytes!("../../../../test-data/ooxml/xlsx/ConditionalFormattingSamples.xlsx");

#[test]
fn existing_click_targets_are_inert_when_copied_back() {
    use litchi_ops::Key;

    let file = litchi_ops::open_bytes(LINKS.to_vec()).unwrap();
    for i in 1..=5 {
        let path = format!("/sheet[1]/picture[{i}]");
        let path = path.as_str();
        let value = prop(&file, path, "hyperlink").unwrap();
        let same = file
            .set(path, props! { Key::wire("hyperlink") => value.as_str() })
            .unwrap();
        assert_eq!(same.to_bytes().unwrap(), LINKS);
        let tx = file
            .edit(|edit| {
                edit.set(
                    path,
                    props! {
                        Key::wire("hyperlink") => value.as_str(), Key::wire("crop") => "5"
                    },
                )
            })
            .unwrap();
        assert_eq!(prop(tx.file(), path, "crop").as_deref(), Some("5,5,5,5"));
        assert_eq!(prop(tx.file(), path, "hyperlink"), Some(value));
        assert_eq!(
            tx.patch()
                .inverse()
                .apply(tx.file())
                .unwrap()
                .to_bytes()
                .unwrap(),
            LINKS
        );
    }
}

#[test]
fn internal_clicks_do_not_own_the_drawing() {
    use litchi_ops::Key;
    let url = "https://example.org/new";
    for (source, path) in [
        (LINKS, "/sheet[1]/picture[1]"),
        (SHAPES, "/sheet[2]/picture[1]"),
    ] {
        for eager in [false, true] {
            let file = reopen(&litchi_ops::open_bytes(source.to_vec()).unwrap(), eager);
            let linked = file
                .edit(|edit| {
                    edit.set(
                        path,
                        props! {
                            Key::wire("crop.l") => "10%", Key::wire("decorative") => true,
                            Key::wire("opacity") => "75%", Key::wire("hyperlink") => url
                        },
                    )
                })
                .unwrap();
            let updated = reopen(linked.file(), eager);
            assert_eq!(prop(&updated, path, "crop").as_deref(), Some("10,0,0,0"));
            assert_eq!(prop(&updated, path, "opacity").as_deref(), Some("0.75"));
            assert_eq!(prop(&updated, path, "decorative").as_deref(), Some("true"));
            assert_eq!(prop(&updated, path, "hyperlink").as_deref(), Some(url));
            assert_eq!(
                linked
                    .patch()
                    .inverse()
                    .apply(linked.file())
                    .unwrap()
                    .to_bytes()
                    .unwrap(),
                source
            );
            let original = if source == LINKS { &file } else { &updated };
            let target = prop(original, path, "hyperlink").unwrap();
            let same = original
                .set(path, props! {Key::wire("hyperlink") => target.as_str()})
                .unwrap();
            assert_eq!(same.to_bytes().unwrap(), original.to_bytes().unwrap());
            let mixed = original
                .set(
                    path,
                    props! {Key::wire("opacity") => 0.2, Key::wire("hyperlink") => target.as_str()},
                )
                .unwrap();
            assert_eq!(prop(&mixed, path, "hyperlink"), Some(target));
            assert_eq!(prop(&mixed, path, "opacity").as_deref(), Some("0.2"));
            let removed = original
                .edit(|edit| edit.set(path, props! {Key::wire("hyperlink") => "none"}))
                .unwrap();
            let cleared = reopen(removed.file(), eager);
            assert_eq!(prop(&cleared, path, "hyperlink"), None);
            if source == SHAPES {
                assert_eq!(
                    prop(&cleared, "/sheet[2]/shape[1]", "hyperlink").as_deref(),
                    Some("#Home!A1")
                );
            }
            assert_eq!(
                removed
                    .patch()
                    .inverse()
                    .apply(removed.file())
                    .unwrap()
                    .to_bytes()
                    .unwrap(),
                original.to_bytes().unwrap()
            );
        }
    }
}

#[test]
fn dump_reports_damaged_pictures_without_hiding_the_next_sheet() {
    use litchi_opc::{OpcPackage, PackURI};
    use litchi_ops::Key;
    let picture = || NewNode::wire("picture").prop(Key::wire("src"), PNG);
    let file = workbook()
        .add("/", NewNode::wire("sheet").prop(Key::wire("name"), "Other"))
        .unwrap()
        .file;
    assert!(file.dump().unwrap().warnings().is_empty());
    let file = file
        .add("/sheet[1]", picture())
        .unwrap()
        .file
        .add("/sheet[1]", picture())
        .unwrap()
        .file
        .add("/sheet[2]", picture())
        .unwrap()
        .file;
    let mut opc = OpcPackage::from_bytes(&file.to_bytes().unwrap(), Default::default()).unwrap();
    let uri = PackURI::new("/xl/drawings/drawing1.xml").unwrap();
    opc.get_part_mut(&uri)
        .unwrap()
        .set_blob(b"<damaged/>".to_vec());
    let mut bytes = Vec::new();
    opc.write_to(&mut bytes).unwrap();
    let damaged = litchi_ops::open_bytes(bytes).unwrap();
    for eager in [false, true] {
        let dump = reopen(&damaged, eager).dump().unwrap();
        let pictures: Vec<_> = dump
            .warnings()
            .iter()
            .map(|w| w.message())
            .filter(|m| m.contains("pictures"))
            .collect();
        assert_eq!(pictures, ["dump skipped pictures on /sheet[1]"]);
        let replay = workbook()
            .batch(dump.items(), litchi_ops::BatchMode::Atomic)
            .unwrap();
        assert!(replay.file().get("/sheet[2]/picture[1]").is_ok());
    }
}

#[test]
fn dump_replays_worksheet_objects_with_their_geometry() {
    use litchi_ops::Key;
    let book = workbook()
        .add(
            "/Sheet1",
            NewNode::wire("picture")
                .prop(Key::wire("src"), PNG)
                .prop(Key::wire("name"), "Badge")
                .prop(Key::wire("alt"), "Picture")
                .prop(Key::wire("crop"), "10,5,0,2")
                .prop(Key::wire("opacity"), "75%")
                .prop(Key::wire("anchorMode"), "oneCell")
                .prop(Key::wire("x"), 3)
                .prop(Key::wire("y"), 2)
                .prop(Key::wire("width"), "38pt")
                .prop(Key::wire("height"), "21pt"),
        )
        .unwrap()
        .file;
    let book = book
        .add(
            "/Sheet1",
            NewNode::wire("shape")
                .prop(Key::wire("name"), "Caption")
                .prop(Key::wire("geometry"), "roundRect")
                .prop(Key::wire("fill"), "#FF9900")
                .prop(Key::wire("text"), "Quarterly sales")
                .prop(Key::wire("anchor"), "D6:H8"),
        )
        .unwrap()
        .file;
    for eager in [false, true] {
        let source = reopen(&book, eager);
        let dump = source.dump().unwrap();
        let json = serde_json::to_string(&dump).unwrap();
        assert_eq!(json.matches(PNG).count(), 1, "{json}");
        let replay = workbook()
            .batch(dump.items(), litchi_ops::BatchMode::Atomic)
            .unwrap();
        let again = reopen(replay.file(), eager);
        for path in ["/Sheet1/picture[1]", "/Sheet1/shape[1]"] {
            for key in [
                "name",
                "x",
                "y",
                "width",
                "height",
                "anchorMode",
                "alt",
                "fileSize",
                "crop",
                "opacity",
                "text",
                "geometry",
                "fill",
            ] {
                assert_eq!(
                    prop(&source, path, key),
                    prop(&again, path, key),
                    "{path} {key}"
                );
            }
        }
        assert_eq!(again.dump().unwrap().items(), dump.items());
    }
}

#[test]
fn unformatted_picture_in_a_strict_drawing_can_be_formatted_later() {
    use litchi_ops::Key;
    let source = include_bytes!(
        "../../../../test-data/microsoft-office/excel/excel-visual-analytics-strict.xlsx"
    );
    let file = litchi_ops::open_bytes(source.to_vec()).unwrap();
    let picture = || NewNode::wire("picture").prop(Key::wire("src"), PNG);
    let file = file
        .add("/sheet[1]", picture().prop(Key::wire("opacity"), "50%"))
        .unwrap()
        .file;
    let added = file.add("/sheet[1]", picture()).unwrap();
    let path = "/sheet[1]/picture[2]";
    let edited = reopen(&added.file, false)
        .set(path, props! {Key::wire("opacity") => "75%"})
        .unwrap();
    assert_eq!(prop(&edited, path, "opacity").as_deref(), Some("0.75"));
}

#[test]
fn picture_anchor_paths_follow_the_drawing_markers() {
    use litchi_ops::Key;
    let file = workbook()
        .set("/Sheet1/B2:C4", props! {Key::wire("merge")=>true})
        .unwrap();
    let picture = |anchor| {
        NewNode::wire("picture")
            .prop(Key::wire("src"), PNG)
            .prop(Key::wire("anchor"), anchor)
    };
    let file = file
        .add("/Sheet1", picture("B2:C4"))
        .unwrap()
        .file
        .add("/Sheet1", picture("D1:F5"))
        .unwrap()
        .file;
    for eager in [true, false] {
        let copy = reopen(&file, eager);
        let path = "/Sheet1/picture[1]";
        assert_eq!(
            prop(&copy, path, "anchoredTo").as_deref(),
            Some("/Sheet1/B2:C4")
        );
        assert_eq!(
            prop(&copy, "/Sheet1/picture[2]", "anchoredTo").as_deref(),
            Some("/Sheet1/D1:F5")
        );
        assert_eq!(copy.query("picture[anchoredTo~=D1]").unwrap().count(), 1);
    }
}

#[test]
fn last_picture_or_chart_releases_the_drawing_and_undo_restores_it() {
    use litchi_opc::{OpcPackage, PackURI};
    use litchi_ops::{BatchItem, BatchMode, Key};

    let picture = || NewNode::wire("picture").prop(Key::wire("src"), PNG);
    let one = workbook().add("/Sheet1", picture()).unwrap().file;
    let two = one.add("/Sheet1", picture()).unwrap().file;
    let excel =
        include_bytes!("../../../../test-data/microsoft-office/excel/excel-chart-families.xlsx");
    for (before, kind, count) in [
        (one.to_bytes().unwrap(), "picture", 1),
        (two.to_bytes().unwrap(), "picture", 2),
        (excel.to_vec(), "chart", 1),
    ] {
        let file = litchi_ops::open_bytes(before.clone()).unwrap();
        let path = format!("/sheet[1]/{kind}[1]");
        let mut item = BatchItem::new("remove");
        item.path = Some(path.as_str().into());
        let mut single = file.clone();
        for _ in 0..count {
            single = single.remove(path.as_str()).unwrap();
        }
        let bytes = single.to_bytes().unwrap();
        let graph = OpcPackage::from_bytes(&bytes, Default::default()).unwrap();
        let uri = |name: &str| PackURI::new(name).unwrap();
        assert!(
            graph
                .part_metadata(&uri("/xl/drawings/drawing1.xml"))
                .is_none()
        );
        let sheet = graph.get_part(&uri("/xl/worksheets/sheet1.xml")).unwrap();
        assert!(
            !sheet
                .rels()
                .iter()
                .any(|r| r.reltype().ends_with("/drawing"))
        );
        assert!(
            !std::str::from_utf8(sheet.blob())
                .unwrap()
                .contains("<drawing")
        );
        if kind == "chart" {
            assert!(
                graph
                    .part_metadata(&uri("/xl/drawings/drawing2.xml"))
                    .is_some()
            );
        }
        for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
            let commit = file.batch(std::iter::repeat_n(&item, count), mode).unwrap();
            assert_eq!(commit.file().to_bytes().unwrap(), bytes);
            let restored = commit.patch().inverse().apply(commit.file()).unwrap();
            assert_eq!(restored.to_bytes().unwrap(), before);
        }
    }
}

#[test]
fn a_drawing_starts_again_on_a_worksheet_with_a_byte_order_mark() {
    use litchi_opc::{OpcPackage, PackURI};
    use litchi_ops::{BatchItem, BatchMode, Key};

    let marked = |bytes: &[u8]| {
        let mut package = OpcPackage::from_bytes(bytes, Default::default()).unwrap();
        let sheet = package
            .get_part_mut(&PackURI::new("/xl/worksheets/sheet1.xml").unwrap())
            .unwrap();
        let blob = [b"\xEF\xBB\xBF", sheet.blob()].concat();
        sheet.set_blob(blob);
        let mut bytes = Vec::new();
        package.write_to(&mut bytes).unwrap();
        litchi_ops::open_bytes(bytes).unwrap()
    };
    let picture = || NewNode::wire("picture").prop(Key::wire("src"), PNG);
    let shape = || NewNode::wire("shape").prop(Key::wire("text"), "Again");
    let plain = workbook();
    let pictured = plain.add("/Sheet1", picture()).unwrap().file;
    let charted = plain
        .add(
            "/Sheet1",
            NewNode::wire("chart")
                .prop(Key::wire("chartType"), "column")
                .prop(Key::wire("data"), "S:1,2"),
        )
        .unwrap()
        .file;

    // The first drawing of a sheet, and one added after the last left.
    let empty = marked(&plain.to_bytes().unwrap());
    for (kind, node) in [("picture", picture()), ("shape", shape())] {
        let added = empty.add("/Sheet1", node).unwrap().file;
        assert_eq!(reopen(&added, true).query(kind).unwrap().count(), 1);
    }
    for (source, kind) in [(&pictured, "picture"), (&charted, "chart")] {
        let file = marked(&source.to_bytes().unwrap());
        let path = format!("/Sheet1/{kind}[1]");
        let mut remove = BatchItem::new("remove");
        remove.path = Some(path.as_str().into());
        let mut set = BatchItem::new("set");
        set.path = Some("/Sheet1/A1".into());
        set.props = Some(litchi_ops::Props::from_wire([("value", "between")]));
        for (again, node) in [("picture", picture()), ("shape", shape())] {
            let single = file.remove(path.as_str()).unwrap();
            let single = reopen(&single, false)
                .set("/Sheet1/A1", props! { Key::wire("value") => "between" })
                .unwrap();
            let single = single.add("/Sheet1", node.clone()).unwrap().file;
            let mut add = BatchItem::new("add");
            add.parent = Some("/Sheet1".into());
            add.kind = Some(again.into());
            add.props = Some(node.props().clone());
            for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
                let commit = file.batch([&remove, &set, &add], mode).unwrap();
                for result in [&single, commit.file()] {
                    let result = reopen(result, true);
                    assert_eq!(result.query(again).unwrap().count(), 1, "{kind} {again}");
                    assert_eq!(
                        result
                            .get("/Sheet1/A1")
                            .unwrap()
                            .view()
                            .text()
                            .unwrap()
                            .as_deref(),
                        Some("between")
                    );
                }
                let restored = commit.patch().inverse().apply(commit.file()).unwrap();
                assert_eq!(restored.to_bytes().unwrap(), file.to_bytes().unwrap());
            }
        }
    }
}
