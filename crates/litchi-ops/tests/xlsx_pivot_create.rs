//! Worksheet-backed pivot creation through the public edit and batch routes.
#![cfg(feature = "xlsx")]

use litchi_core::FileFormat;
use litchi_ops::{BatchMode, Code, File, Key, NewNode, OpenOptions, SourceMode, batch, props};

fn source() -> File {
    let file = litchi_ops::create(FileFormat::Xlsx).unwrap();
    file.edit(|tx| {
        for (at, text) in [
            ("A1", "Sales region"),
            ("B1", "Year"),
            ("C1", "Price"),
            ("D1", "Channel"),
            ("A2", "West"),
            ("A3", "East"),
            ("A4", "West"),
            ("D2", "Retail"),
            ("D3", "Online"),
        ] {
            tx.set(
                format!("/Sheet1/{at}").as_str(),
                props! {Key::wire("value")=>text},
            )?;
        }
        for (at, n) in [
            ("B2", 2020),
            ("B3", 2021),
            ("B4", 2021),
            ("C2", 10),
            ("C3", 40),
            ("C4", 20),
        ] {
            tx.set(
                format!("/Sheet1/{at}").as_str(),
                props! {Key::wire("value")=>n},
            )?;
        }
        Ok(())
    })
    .unwrap()
    .into_file()
}

fn prop(file: &File, path: &str, key: &str) -> String {
    file.get(path)
        .unwrap()
        .view()
        .format()
        .unwrap()
        .find(|p| p.key() == key)
        .unwrap_or_else(|| panic!("missing {key} at {path}"))
        .value()
        .to_string()
}

fn pivot() -> NewNode<'static> {
    NewNode::wire("pivottable")
        .prop(Key::wire("source"), "A1:D4")
        .prop(Key::wire("rowFields"), "Sales region")
        .prop(Key::wire("values"), "Price")
}

#[test]
fn saved_cells_cache_relationships_and_undo() {
    let file = source();
    let before = file.to_bytes().unwrap();
    let edit = file
        .edit(|tx| {
            tx.add(
                "/Sheet1",
                pivot()
                    .prop(Key::wire("col"), "Year")
                    .prop(Key::wire("filter"), "Channel"),
            )?;
            tx.add(
                "/Sheet1",
                pivot()
                    .prop(Key::wire("pos"), "F10")
                    .prop(Key::wire("aggregate"), "avg"),
            )?;
            Ok(())
        })
        .unwrap();
    assert_eq!(
        edit.patch()
            .inverse()
            .apply(edit.file())
            .unwrap()
            .to_bytes()
            .unwrap(),
        before
    );
    let bytes = edit.file().to_bytes().unwrap();
    let package = litchi_opc::OpcPackage::from_bytes(&bytes, Default::default()).unwrap();
    assert_eq!(
        package
            .iter_parts()
            .filter(|p| p.partname().as_str().contains("/pivotCache/"))
            .count(),
        2
    );
    for mode in [SourceMode::Eager, SourceMode::Auto] {
        let file =
            litchi_ops::open_bytes_with(bytes.clone(), &OpenOptions::new().source_mode(mode))
                .unwrap();
        let a = "/Sheet1/pivottable[1]";
        let b = "/Sheet1/pivottable[2]";
        assert_eq!(prop(&file, a, "cacheId"), prop(&file, b, "cacheId"));
        assert_eq!(prop(&file, a, "location"), "F3:I7");
        assert_eq!(prop(&file, a, "filters"), "Channel");
        assert_eq!(prop(&file, b, "values"), "Price:avg");
        for (at, value) in [
            ("F1", "Channel"),
            ("G1", "(All)"),
            ("G5", "10"),
            ("H5", "20"),
            ("I5", "30"),
            ("I7", "70"),
            ("G11", "15"),
        ] {
            assert_eq!(
                prop(&file, &format!("/Sheet1/{at}"), "display"),
                value,
                "{at}"
            );
        }
        let dump = file.dump().unwrap();
        assert_eq!(
            dump.warnings()
                .iter()
                .filter(|w| w.message().contains("pivot tables"))
                .count(),
            1
        );
        litchi_ops::create(FileFormat::Xlsx)
            .unwrap()
            .batch(dump.items(), BatchMode::Atomic)
            .unwrap();
    }
}

#[test]
fn invalid_sources_axes_and_overlaps_are_atomic() {
    let file = source();
    let before = file.to_bytes().unwrap();
    for (key, value) in [
        ("position", "C3"),
        ("position", "XFD1"),
        ("cols", "Sales region"),
        ("filter", "absent"),
        ("aggregate", "bad"),
    ] {
        let err = file
            .add("/Sheet1", pivot().prop(Key::wire(key), value))
            .err()
            .unwrap();
        assert_eq!(err.code(), Code::InvalidValue, "{err}");
        assert_eq!(err.property_wire(), Some(key));
    }
    for name in ["", "YEAR"] {
        let bad = file
            .set("/Sheet1/A1", props! {Key::wire("value")=>name})
            .unwrap();
        assert!(bad.add("/Sheet1", pivot()).is_err());
    }
    let added = file.add("/Sheet1", pivot()).unwrap();
    assert_eq!(added.path.to_string(), "/sheet[1]/pivottable[1]");
    assert!(added.file.add("/Sheet1", pivot()).is_err());
    assert_eq!(file.to_bytes().unwrap(), before);
}

#[test]
fn staged_sources_multiple_values_and_noop_followup() {
    let input=br#"[
        {"command":"add","parent":"/","type":"sheet","props":{"name":"Report"}},
        {"command":"set","path":"/Sheet1/C2","props":{"value":30}},
        {"command":"add","parent":"/Report","type":"pivot","props":{"src":"'Sheet1'!$A$1:$D$4","rows":"Sales region, Year","values":"Price:sum,Price:average","layout":"tabular","style":"PivotStyleMedium9"}},
        {"command":"set","path":"/Report/pivottable[1]","props":{"style":"PivotStyleMedium9"}}
    ]"#;
    let items = batch::from_bytes(input, &batch::SourceLimits::default()).unwrap();
    let edit = source().batch(&items, BatchMode::Atomic).unwrap();
    assert_eq!(prop(edit.file(), "/Report/C5", "display"), "50");
    assert_eq!(prop(edit.file(), "/Report/D5", "display"), "25");
    assert_eq!(prop(edit.file(), "/Report/C8", "display"), "90");
    assert_eq!(prop(edit.file(), "/Report/D8", "display"), "30");
    assert!(matches!(&edit.value()[3],litchi_ops::ItemResult::Applied(a) if !a.changed));
}
