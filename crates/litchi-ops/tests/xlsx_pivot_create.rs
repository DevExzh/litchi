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
            ("F5", "East"),
            ("H5", "40"),
            ("F6", "West"),
            ("G6", "10"),
            ("H6", "20"),
            ("I6", "30"),
            ("I7", "70"),
            ("G11", "40"),
            ("G12", "15"),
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
    let unnamed = file
        .set("/Sheet1/D1", props! {Key::wire("value")=>""})
        .unwrap();
    let err = unnamed.add("/Sheet1", pivot()).err().unwrap();
    assert_eq!(err.property_wire(), Some("source"));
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
    assert_eq!(prop(edit.file(), "/Report/C7", "display"), "50");
    assert_eq!(prop(edit.file(), "/Report/D7", "display"), "25");
    assert_eq!(prop(edit.file(), "/Report/C8", "display"), "90");
    assert_eq!(prop(edit.file(), "/Report/D8", "display"), "30");
    assert!(matches!(&edit.value()[3],litchi_ops::ItemResult::Applied(a) if !a.changed));
}

#[test]
fn table_and_defined_name_resolve_on_the_source_sheet() {
    let input = include_bytes!("../../../test-data/ooxml/defined-names/pv-tablename.xlsx");
    let file = litchi_ops::open_bytes(input.to_vec()).unwrap();
    for (name, sum) in [("PivotSrc", "6"), ("Tabelle1", "66")] {
        let added = file
            .add(
                "/Tabelle2",
                NewNode::wire("pivot")
                    .prop(Key::wire("source"), name)
                    .prop(Key::wire("position"), "G3")
                    .prop(Key::wire("rows"), "Field1")
                    .prop(Key::wire("values"), "Field2"),
            )
            .unwrap();
        let result = litchi_ops::open_bytes(added.file.to_bytes().unwrap()).unwrap();
        assert_eq!(prop(&result, "/Tabelle2/pivottable[2]", "source"), name);
        assert_eq!(prop(&result, "/Tabelle2/H7", "display"), sum);
        assert_eq!(
            prop(&result, "/Tabelle2/pivottable[1]", "location"),
            "A3:D7"
        );
    }
}

#[test]
fn warning_retries_keep_the_other_settings_and_aggregate_order() {
    let file = source();
    for properties in [
        r#""values":"Price,Price:max","aggregate":"avg""#,
        r#""aggregate":"avg","values":"Price,Price:max""#,
    ] {
        let json = format!(
            r#"[{{"command":"add","parent":"/Sheet1","type":"pivottable","props":{{"source":"A1:D4","row":"Sales region","CoLs":"Year:quarter",{properties}}}}}]"#
        );
        let items = batch::from_bytes(json.as_bytes(), &batch::SourceLimits::default()).unwrap();
        let err = file.apply(&items[0]).unwrap_err();
        assert_eq!(err.code(), Code::UnsupportedProperty);
        assert_eq!(err.property_wire(), Some("CoLs"));
        for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
            let options = batch::Options::new()
                .mode(mode)
                .unsupported(batch::Unsupported::Warn);
            let commit = file.batch_with(&items, &options).unwrap();
            let litchi_ops::ItemResult::Applied(result) = &commit.value()[0] else {
                panic!("pivot failed")
            };
            assert_eq!(result.warnings[0].property_wire(), Some("CoLs"));
            assert_eq!(
                prop(commit.file(), "/Sheet1/pivottable[1]", "values"),
                "Price:avg,Price:max"
            );
            assert_eq!(prop(commit.file(), "/Sheet1/G4", "display"), "15");
        }
    }
    let err = file
        .add(
            "/Sheet1",
            NewNode::wire("pivot")
                .prop(Key::wire("source"), "A1:D4")
                .prop(Key::wire("valueFields"), "Price:sum,Price:min,Price:max"),
        )
        .err()
        .unwrap();
    assert_eq!(err.code(), Code::UnsupportedProperty);
    assert_eq!(err.property_wire(), Some("valueFields"));
}

#[test]
fn members_are_sorted_and_repeated_headings_numbered() {
    let file = source();
    let input = br#"[
        {"command":"set","path":"/Sheet1/D1","props":{"value":"YEAR"}},
        {"command":"set","path":"/Sheet1/B2","props":{"value":45300,"numFmt":"yyyy-mm-dd"}},
        {"command":"set","path":"/Sheet1/B3","props":{"value":45200,"numFmt":"yyyy-mm-dd"}},
        {"command":"set","path":"/Sheet1/B4","props":{"value":"late"}},
        {"command":"set","path":"/Sheet1/D2","props":{"value":"b"}},
        {"command":"set","path":"/Sheet1/D3","props":{"value":"A"}},
        {"command":"set","path":"/Sheet1/D4","props":{"value":7}},
        {"command":"add","parent":"/","type":"sheet","props":{"name":"Report"}},
        {"command":"add","parent":"/Report","type":"pivot","props":{"source":"Sheet1!A1:D4","rows":"Year","values":"Price:sum,Price:max","cols":"Sales region,year2"}},
        {"command":"add","parent":"/Report","type":"pivot","props":{"source":"Sheet1!A1:D5","rows":"YEAR2","values":"Price","position":"A20"}}
    ]"#;
    let items = batch::from_bytes(input, &batch::SourceLimits::default()).unwrap();
    let edit = file.batch(&items, BatchMode::Atomic).unwrap();
    let file = edit.file();
    // Dates keep the format of their source cells and precede text.
    for (at, value) in [
        ("D2", "East Sum of Price"),
        ("E2", "East Max of Price"),
        ("A5", "2023-10-01"),
        ("A6", "2024-01-09"),
        ("A7", "late"),
        ("A21", "7"),
        ("A22", "A"),
        ("A23", "b"),
        ("A24", "(blank)"),
    ] {
        assert_eq!(
            prop(file, &format!("/Report/{at}"), "display"),
            value,
            "{at}"
        );
    }
    let bytes = file.to_bytes().unwrap();
    let package = litchi_opc::OpcPackage::from_bytes(&bytes, Default::default()).unwrap();
    let name = litchi_opc::PackURI::new("/xl/pivotTables/pivotTable1.xml").unwrap();
    let xml = std::str::from_utf8(package.get_part(&name).unwrap().blob()).unwrap();
    for expected in [
        // East and West, then 7, A and b, as positions in the cache.
        r#"<items count="3"><item x="1"/><item x="0"/><item t="default"/></items>"#,
        r#"<items count="4"><item x="2"/><item x="1"/><item x="0"/><item t="default"/></items>"#,
        // Totals name the measure in i without another member.
        r#"<i t="default"><x/></i><i t="default" i="1"><x/></i>"#,
        r#"showRowHeaders="1" showColHeaders="1" showRowStripes="0" showColStripes="0" showLastColumn="1""#,
    ] {
        assert!(xml.contains(expected), "{expected}\n{xml}");
    }
}
