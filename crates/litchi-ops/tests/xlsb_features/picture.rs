//! Picture source replacement and property admission.

use super::{NewNode, PNG, prop, props, reopen, workbook};
use litchi_ops::{Code, Key};

const GIF: &str = "data:image/gif;base64,R0lGODlhAQABAIAAAAAAAP///ywAAAAAAQABAAACAUwAOw==";
const PATH: &str = "/Sheet1/picture[1]";

fn picture() -> NewNode<'static> {
    NewNode::wire("picture")
        .prop(Key::wire("src"), PNG)
        .prop(Key::wire("alt"), "Logo")
        .prop(Key::wire("rotation"), 22)
        .prop(Key::wire("anchor"), "C4:D9")
}

#[test]
fn replace_one_embedded_image_and_retain_its_anchor() {
    let original = workbook()
        .add("/Sheet1", picture())
        .unwrap()
        .file
        .add("/Sheet1", picture())
        .unwrap()
        .file;
    for eager in [false, true] {
        let file = reopen(&original, eager);
        let before = file.to_bytes().unwrap();
        let edit = file
            .edit(|edit| {
                edit.set(PATH, props! {Key::wire("image") => GIF})?;
                Ok(())
            })
            .unwrap();
        let changed = reopen(edit.file(), eager);
        assert_eq!(
            prop(&changed, PATH, "contentType").as_deref(),
            Some("image/gif")
        );
        assert_eq!(
            prop(&changed, "/Sheet1/picture[2]", "contentType").as_deref(),
            Some("image/png")
        );
        for key in ["name", "alt", "x", "y", "width", "height", "rotation"] {
            assert_eq!(prop(&changed, PATH, key), prop(&file, PATH, key), "{key}");
        }
        let same = changed.set(PATH, props! {Key::wire("path")=>GIF}).unwrap();
        assert_eq!(same.to_bytes().unwrap(), changed.to_bytes().unwrap());
        assert_eq!(
            edit.patch()
                .inverse()
                .apply(edit.file())
                .unwrap()
                .to_bytes()
                .unwrap(),
            before
        );
    }
}

#[test]
fn picture_conflicts_are_atomic_in_either_order() {
    let file = workbook().add("/Sheet1", picture()).unwrap().file;
    let before = file.to_bytes().unwrap();
    for props in [
        props! {Key::wire("image") => GIF, Key::wire("src") => PNG},
        props! {Key::wire("src") => PNG, Key::wire("path") => GIF},
        props! {Key::wire("flip") => "both", Key::wire("flipH") => false},
        props! {Key::wire("flipH") => false, Key::wire("flip") => "both"},
        props! {Key::wire("name") => "changed", Key::wire("src") => "data:,bad"},
    ] {
        assert!(file.set(PATH, props).is_err());
        assert_eq!(file.to_bytes().unwrap(), before);
    }
    for add in [
        picture().prop(Key::wire("x"), 3),
        picture()
            .prop(Key::wire("flipBoth"), true)
            .prop(Key::wire("flipV"), false),
        picture()
            .prop(Key::wire("flipV"), false)
            .prop(Key::wire("flipBoth"), true),
    ] {
        assert!(file.add("/Sheet1", add).is_err());
    }
}

#[test]
fn shared_relationships_stay_intact_even_with_an_encoded_reference() {
    use litchi_opc::{OpcPackage, PackURI};
    let original = workbook()
        .add("/Sheet1", picture())
        .unwrap()
        .file
        .add("/Sheet1", picture())
        .unwrap()
        .file;
    let mut package =
        OpcPackage::from_bytes(&original.to_bytes().unwrap(), Default::default()).unwrap();
    let drawing = PackURI::new("/xl/drawings/drawing1.xml").unwrap();
    let xml = std::str::from_utf8(package.get_part(&drawing).unwrap().blob()).unwrap();
    let shared = xml.replace("r:embed=\"rId2\"", "r:embed=\"rId&#49;\"");
    assert_ne!(shared, xml);
    package
        .replace_part_payloads(vec![(drawing, shared.into_bytes())])
        .unwrap();
    let mut before = Vec::new();
    package.write_to(&mut before).unwrap();
    let file = litchi_ops::open_bytes(before.clone()).unwrap();
    assert!(
        file.set(
            PATH,
            props! {Key::wire("src") => GIF, Key::wire("name") => "new"}
        )
        .is_err()
    );
    assert_eq!(file.to_bytes().unwrap(), before);
}

#[test]
fn excel_picture_readback_is_a_no_op_with_marker_offsets() {
    let bytes = include_bytes!(
        "../../../../test-data/microsoft-office/excel/excel-conditional-drawings.xlsb"
    );
    let file = litchi_ops::open_bytes(bytes.to_vec()).unwrap();
    let path = "/sheet[1]/picture[1]";
    for key in ["x", "y", "width", "height", "name", "alt"] {
        let v = prop(&file, path, key).unwrap();
        let same = file.set(path, props! {Key::wire(key)=>v}).unwrap();
        assert_eq!(same.to_bytes().unwrap(), bytes, "{key}");
    }
    let changed = file.set(path, props! {Key::wire("src")=>GIF}).unwrap();
    assert_eq!(
        prop(&reopen(&changed, false), path, "contentType").as_deref(),
        Some("image/gif")
    );
}

#[test]
fn path_edit_does_not_charge_unchanged_relationship_xml() {
    use super::{Code, EditOptions, SemanticLimits};
    use std::io::{Cursor, Write};

    let original = workbook()
        .add("/Sheet1", picture())
        .unwrap()
        .file
        .to_bytes()
        .unwrap();
    let mut input = zip::ZipArchive::new(Cursor::new(original)).unwrap();
    let dir = tempfile::tempdir().unwrap();
    let path = dir.path().join("pictures.xlsb");
    let mut output = zip::ZipWriter::new(std::fs::File::create(&path).unwrap());
    let options =
        zip::write::SimpleFileOptions::default().compression_method(zip::CompressionMethod::Stored);
    for i in 0..input.len() {
        let mut file = input.by_index(i).unwrap();
        let name = file.name().unwrap().into_owned();
        output.start_file(&name, options).unwrap();
        std::io::copy(&mut file, &mut output).unwrap();
        if name == "xl/drawings/_rels/drawing1.xml.rels" {
            output.write_all(&vec![b' '; 128 * 1024]).unwrap();
        }
    }
    drop(output.finish().unwrap());
    let file = litchi_ops::open(&path).unwrap();
    let rename = |maximum| {
        let limits = SemanticLimits::builder()
            .max_snapshot_bytes(maximum)
            .unwrap()
            .build()
            .unwrap();
        file.edit_with_options(EditOptions::new().semantic_limits(limits), |edit| {
            edit.set(PATH, props! {Key::wire("name")=>"Updated"})?;
            Ok(())
        })
    };
    let edit = rename(8192).unwrap();
    let used = edit.diagnostics().snapshot_bytes();
    assert_eq!(rename(used - 1).unwrap_err().code(), Code::LimitExceeded);
    assert!(rename(used).is_ok());
    assert_eq!(
        edit.patch()
            .inverse()
            .apply(edit.file())
            .unwrap()
            .to_bytes()
            .unwrap(),
        std::fs::read(path).unwrap()
    );
}

#[test]
fn only_unedited_handle_requires_current_source() {
    use litchi_opc::{PackageWriter, SourceBackedPackage};
    let dir = tempfile::tempdir().unwrap();
    let path = dir.path().join("pictures.xlsb");
    let bytes = workbook()
        .add("/Sheet1", picture())
        .unwrap()
        .file
        .to_bytes()
        .unwrap();
    std::fs::write(&path, &bytes).unwrap();
    let source = SourceBackedPackage::from_path(&path, Default::default()).unwrap();
    let materialized = source.to_opc_package_with_source_members().unwrap();
    assert!(materialized.exact_source_shared().is_none());
    assert_eq!(PackageWriter::to_bytes(&materialized).unwrap(), bytes);
    let file = litchi_ops::open(&path).unwrap();
    std::fs::write(&path, b"changed").unwrap();
    let saved = PackageWriter::to_bytes(&materialized).unwrap();
    let reopened = litchi_ops::open_bytes(saved).unwrap();
    assert_eq!(prop(&reopened, PATH, "alt").as_deref(), Some("Logo"));
    let err = file
        .set(PATH, props! {Key::wire("name")=>"new"})
        .unwrap_err();
    assert_eq!(err.code(), Code::IoError);
}

#[test]
fn redundant_picture_properties_must_agree_in_both_orders() {
    for reverse in [false, true] {
        for (anchor, key, value, accepted) in [
            ("B2:D5", "anchorMode", "twoCell", true),
            ("B2:D5", "anchorMode", "oneCell", false),
            ("B2:D5", "anchorMode", "absolute", false),
            ("oneCell", "anchorMode", "ONECELL", true),
            ("oneCell", "anchorMode", "twoCell", false),
            ("B2:D5", "x", "1", true),
            ("B2:D5", "y", "1", true),
            ("B2:D5", "width", "3", true),
            ("B2:D5", "height", "4", true),
            ("B2:D5", "x", "2", false),
            ("B2:D5", "width", "4", false),
        ] {
            let mut add = NewNode::wire("picture").prop(Key::wire("src"), PNG);
            let mut pair = [("anchor", anchor), (key, value)];
            if reverse {
                pair.reverse();
            }
            for (k, v) in pair {
                add = add.prop(Key::wire(k), v);
            }
            let outcome = workbook().add("/Sheet1", add);
            assert_eq!(outcome.is_ok(), accepted, "{pair:?}");
            if let Ok(added) = outcome {
                if anchor == "oneCell" {
                    assert_eq!(
                        prop(&added.file, PATH, "anchorMode").as_deref(),
                        Some("oneCell")
                    );
                } else {
                    for (key, v) in [("x", "1"), ("y", "1"), ("width", "3"), ("height", "4")] {
                        assert_eq!(prop(&added.file, PATH, key).as_deref(), Some(v));
                    }
                }
            }
        }
        let add = if reverse {
            picture()
                .prop(Key::wire("flipH"), true)
                .prop(Key::wire("flip"), "h")
        } else {
            picture()
                .prop(Key::wire("flip"), "h")
                .prop(Key::wire("flipH"), true)
        };
        let book = workbook().add("/Sheet1", add).unwrap().file;
        let props = if reverse {
            props! {Key::wire("flipBoth")=>true,Key::wire("flip")=>"both"}
        } else {
            props! {Key::wire("flip")=>"both",Key::wire("flipBoth")=>true}
        };
        let updated = book.set(PATH, props).unwrap();
        assert_eq!(prop(&updated, PATH, "flip").as_deref(), Some("both"));
    }
}

#[test]
fn formatted_picture_aliases_and_staged_readback() {
    let values = [
        ("crop.l", "cropLeft", "12.5", "5"),
        ("cropTop", "cropTop", "1", "6"),
        ("crop.r", "cropRight", "2", "7"),
        ("crop.b", "cropBottom", "3", "8"),
        ("opacity", "opacity", "0.75", "25%"),
        ("decorative", "decorative", "true", "false"),
        ("hyperlink", "hyperlink", "https://example.org/a", "none"),
        ("glow", "glow", "accent1-4-50", "none"),
        ("reflection", "reflection", "half", "tight"),
        ("softEdge", "softEdge", "2pt", "4pt"),
        ("shadow", "shadow", "#000000-4-45-3-40", "none"),
    ];
    let mut input = picture();
    for (key, _, v, _) in values {
        input = input.prop(Key::wire(key), v);
    }
    let file = workbook().add("/Sheet1", input).unwrap().file;
    for eager in [false, true] {
        let file = reopen(&file, eager);
        let before = file.to_bytes().unwrap();
        let crop = prop(&file, PATH, "crop").unwrap();
        assert_eq!(crop, "12.5,1,2,3");
        assert_eq!(
            file.set(PATH, props! {Key::wire("srcRect")=>crop})
                .unwrap()
                .to_bytes()
                .unwrap(),
            before
        );
        for (key, read, value, other) in values {
            assert_eq!(prop(&file, PATH, read).as_deref(), Some(value), "{key}");
            let set = |v: &'static str| props! {Key::wire(key)=>v};
            assert_eq!(
                file.set(PATH, set(value)).unwrap().to_bytes().unwrap(),
                before,
                "{key}"
            );
            let edit = file
                .edit(|e| {
                    e.set(PATH, set(other))?;
                    e.set(PATH, set(value))
                })
                .unwrap();
            assert_eq!(
                prop(edit.file(), PATH, read).as_deref(),
                Some(value),
                "{key}"
            );
            assert_eq!(
                edit.patch()
                    .inverse()
                    .apply(edit.file())
                    .unwrap()
                    .to_bytes()
                    .unwrap(),
                before
            );
        }
        let changed = file
            .set(
                PATH,
                props! {Key::wire("srcRect")=>"r=4,b=5",Key::wire("title")=>"logo"},
            )
            .unwrap();
        assert_eq!(prop(&changed, PATH, "crop").as_deref(), Some("12.5,1,4,5"));
        assert_eq!(prop(&changed, PATH, "title").as_deref(), Some("logo"));
        assert_eq!(
            changed
                .dump()
                .unwrap()
                .warnings()
                .iter()
                .filter(|e| e.message().contains("pictures"))
                .count(),
            1
        );
    }
}

#[test]
fn crop_conflicts_do_not_hide_other_assignments() {
    use litchi_ops::{
        BatchItem, Code, Props,
        batch::{Options, Unsupported},
    };
    let file = workbook().add("/Sheet1", picture()).unwrap().file;
    for (first, last) in [
        ("crop.b", "srcRect"),
        ("srcRect", "crop.b"),
        ("cropLeft", "crop.l"),
        ("crop.l", "cropLeft"),
    ] {
        let mut item = BatchItem::new("set");
        item.path = Some(PATH.into());
        item.props = Some(Props::from_wire([
            (first, "10"),
            ("alt", "ok"),
            (last, "20"),
        ]));
        let err = file.apply(&item).unwrap_err();
        assert_eq!(err.code(), Code::UnsupportedProperty);
        assert_eq!(err.property_wire(), Some(last));
        let edit = file
            .apply_with(&item, &Options::new().unsupported(Unsupported::Warn))
            .unwrap();
        assert_eq!(edit.value().warnings[0].property_wire(), Some(last));
        assert_eq!(prop(edit.file(), PATH, "alt").as_deref(), Some("ok"));
    }
    for (key, bad) in [("opacity", "101%"), ("srcRect", "1,2,3"), ("crop.l", "120")] {
        let err = file
            .set(
                PATH,
                props! {Key::wire(key)=>bad,Key::wire("alt")=>"changed"},
            )
            .unwrap_err();
        assert_eq!(err.code(), Code::InvalidValue);
        assert_eq!(err.property_wire(), Some(key));
    }
}

#[test]
fn an_equal_assignment_can_be_repeated_and_a_different_one_cannot() {
    let shape = NewNode::wire("shape").prop(Key::wire("text"), "a");
    let file = workbook().add("/Sheet1", picture()).unwrap().file;
    let file = file.add("/Sheet1", shape).unwrap().file;
    for path in [PATH, "/Sheet1/shape[1]"] {
        let twice = props! {Key::wire("shadow") => "red", Key::wire("Shadow") => "red"};
        let changed = file.set(path, twice).unwrap();
        assert!(prop(&changed, path, "shadow").is_some());
        let error = file
            .set(
                path,
                props! {Key::wire("shadow") => "red", Key::wire("Shadow") => "blue"},
            )
            .unwrap_err();
        assert_eq!(error.code(), Code::UnsupportedProperty);
        assert_eq!(error.property_wire(), Some("shadow"));
    }
}

#[test]
fn a_crop_without_a_visible_part_says_so() {
    let file = workbook().add("/Sheet1", picture()).unwrap().file;
    for (key, value) in [("crop", "50"), ("cropLeft", "100")] {
        let error = file
            .set(PATH, props! {Key::wire(key) => value})
            .unwrap_err();
        assert_eq!(error.code(), Code::InvalidValue);
        assert_eq!(error.property_wire(), Some(key));
        assert!(error.message().contains("opposite crop edges"), "{error}");
    }
}

#[test]
fn a_fill_with_a_placement_on_a_gradient_shape_is_refused_by_its_key() {
    use litchi_ops::batch::{Options, Unsupported};
    use litchi_ops::{BatchItem, BatchMode, Props};
    let shape = NewNode::wire("shape").prop(Key::wire("gradientFill"), "FF0000-0000FF");
    let file = workbook().add("/Sheet1", shape).unwrap().file;
    let mut item = BatchItem::new("set");
    item.path = Some("/Sheet1/shape[1]".into());
    item.props = Some(
        Props::from_props(props! {Key::wire("Fill") => "00FF00", Key::wire("x") => 2}).unwrap(),
    );
    let error = file.apply(&item).unwrap_err();
    assert_eq!(error.code(), Code::UnsupportedProperty);
    assert_eq!(error.property_wire(), Some("Fill"));
    for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
        let options = Options::new().unsupported(Unsupported::Warn).mode(mode);
        let changed = file
            .batch_with(std::slice::from_ref(&item), &options)
            .unwrap();
        let path = "/Sheet1/shape[1]";
        assert_eq!(prop(changed.file(), path, "x").as_deref(), Some("2"));
        assert!(prop(changed.file(), path, "gradientFill").is_some());
    }
}
