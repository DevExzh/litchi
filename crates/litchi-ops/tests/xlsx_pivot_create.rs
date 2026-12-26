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
        ("aggregate", "sum,bad"),
        ("cols", "9"),
        ("cols", "absent:month"),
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
        let error = result
            .set(
                "/Tabelle2/pivottable[2]",
                props! {Key::wire("LaYout")=>"tabular"},
            )
            .err()
            .unwrap();
        assert_eq!(
            (error.code(), error.property_wire()),
            (Code::UnsupportedProperty, Some("LaYout"))
        );
        let spaced = result
            .set(
                "/Tabelle2/pivottable[2]",
                props! {Key::wire("blankRows")=>true},
            )
            .unwrap();
        assert_eq!(
            prop(&spaced, "/Tabelle2/pivottable[2]", "blankRows"),
            "true"
        );
        assert_eq!(prop(&spaced, "/Tabelle2/H7", "display"), sum);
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
                .prop(
                    Key::wire("valueFields"),
                    "Price:sum,Price:min:normal:custom",
                ),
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

/// A workbook whose rows hold the given cells, `None` for a missing one, with
/// a date format on column B.
fn table(rows: &[[Option<&str>; 3]]) -> File {
    let file = litchi_ops::create(FileFormat::Xlsx).unwrap();
    file.edit(|tx| {
        for (y, row) in rows.iter().enumerate() {
            for (x, text) in row.iter().enumerate() {
                let Some(text) = text else { continue };
                let path = format!("/Sheet1/{}{}", ["A", "B", "C"][x], y + 1);
                let props = match text.parse::<f64>() {
                    Ok(n) => props! {Key::wire("value")=>n},
                    Err(_) => props! {Key::wire("value")=>*text},
                };
                tx.set(path.as_str(), props)?;
                if x == 1 && y > 0 {
                    let format = props! {Key::wire("numFmt")=>"yyyy-mm-dd hh:mm"};
                    tx.set(path.as_str(), format)?;
                }
            }
        }
        Ok(())
    })
    .unwrap()
    .into_file()
}

fn part(file: &File, name: &str) -> String {
    let bytes = file.to_bytes().unwrap();
    let package = litchi_opc::OpcPackage::from_bytes(&bytes, Default::default()).unwrap();
    let name = litchi_opc::PackURI::new(name).unwrap();
    let part = package.get_part(&name).unwrap();
    std::str::from_utf8(part.blob()).unwrap().to_owned()
}

fn report(rows: &str, values: &str) -> NewNode<'static> {
    NewNode::wire("pivottable")
        .prop(Key::wire("source"), "A1:C9")
        .prop(Key::wire("position"), "F3")
        .prop(Key::wire("rows"), rows.to_owned())
        .prop(Key::wire("values"), values.to_owned())
}

#[test]
fn every_field_with_a_default_subtotal_has_the_default_item() {
    let file = source();
    for subtotals in ["on", "off"] {
        let node = pivot()
            .prop(Key::wire("cols"), "Year")
            .prop(Key::wire("filters"), "Channel")
            .prop(Key::wire("subtotals"), subtotals);
        let added = file.add("/Sheet1", node).unwrap();
        let xml = part(&added.file, "/xl/pivotTables/pivotTable1.xml");
        let mut axes = 0;
        for field in xml.split("<pivotField ").skip(1) {
            let (attributes, content) = field.split_once('>').unwrap();
            if attributes.contains("axis=") {
                axes += 1;
                assert_eq!(
                    !attributes.contains(r#"defaultSubtotal="0""#),
                    content.contains(r#"<item t="default"/>"#),
                    "{xml}"
                );
            }
        }
        assert_eq!(axes, 3);
        let page = xml.split(r#"axis="axisPage""#).nth(1).unwrap();
        let page = page.split("</pivotField>").next().unwrap();
        assert!(page.ends_with(r#"<item t="default"/></items>"#), "{page}");
    }
}

#[test]
fn numbers_of_any_size_can_have_a_date_format() {
    let serials = ["0", "0.5", "1", "59", "60", "61", "-1", "10000000"];
    let mut rows = vec![[Some("K"), Some("T"), Some("V")]];
    rows.extend(serials.map(|n| [Some("a"), Some(n), Some("1")]));
    let file = table(&rows);
    for rows in ["K", "T"] {
        let added = file.add("/Sheet1", report(rows, "V")).unwrap();
        let cache = part(&added.file, "/xl/pivotCache/pivotCacheDefinition1.xml");
        for item in [
            r#"<d v="1899-12-30T00:00:00"/>"#,
            r#"<d v="1899-12-30T12:00:00"/>"#,
            r#"<d v="1899-12-31T00:00:00"/>"#,
            r#"<d v="1900-02-27T00:00:00"/>"#,
            r#"<d v="1900-02-28T00:00:00"/>"#,
            r#"<d v="1900-03-01T00:00:00"/>"#,
            r#"<n v="-1"/>"#,
            r#"<n v="10000000"/>"#,
        ] {
            assert!(cache.contains(item), "{item}\n{cache}");
        }
    }
    // The label shows what the source cell shows.
    let added = file.add("/Sheet1", report("T", "V")).unwrap();
    assert_eq!(
        prop(&added.file, "/Sheet1/F6", "display"),
        prop(&file, "/Sheet1/B3", "display")
    );
}

#[test]
fn headings_are_named_as_displayed() {
    let mut rows = vec![[Some("Ratio: a\nb"), Some("45200"), Some(" V ")]];
    rows.extend([[Some("x"), Some("45200"), Some("2")]; 8]);
    let file = table(&rows)
        .set("/Sheet1/B1", props! {Key::wire("numFmt")=>"yyyy-mm-dd"})
        .unwrap();
    for (rows, values, fields, expected) in [
        ("Ratio: a\nb", "V", "Ratio: a\nb", " V :sum"),
        (
            "2023-10-01",
            "Ratio: a\nb:count",
            "2023-10-01",
            "Ratio: a\nb:count",
        ),
        // Zero-based column numbers, repeated and empty names.
        ("1,,1,", "2", "2023-10-01", " V :sum"),
    ] {
        let added = file.add("/Sheet1", report(rows, values)).unwrap().file;
        let pivot = "/Sheet1/pivottable[1]";
        assert_eq!(prop(&added, pivot, "rows"), fields);
        assert_eq!(prop(&added, pivot, "values"), expected);
    }
}

#[test]
fn every_aggregate_name_is_accepted() {
    let file = source();
    let schema = include_str!("../../../test-data/officecli/schemas/help/xlsx/pivottable.json");
    let names = schema.split("One of ").nth(1).unwrap();
    let names = names.split(".\"").next().unwrap();
    assert_eq!(names.split(", ").count(), 11);
    let others = "average, stdDev, stdDevp, std, stdp, variance, countNum";
    let get = |values: &str, aggregate: &str| {
        let node = NewNode::wire("pivottable")
            .prop(Key::wire("source"), "A1:D4")
            .prop(Key::wire("rows"), "Year")
            .prop(Key::wire("values"), values.to_owned())
            .prop(Key::wire("aggregate"), aggregate.to_owned());
        let added = file.add("/Sheet1", node).unwrap_or_else(|e| panic!("{e}"));
        prop(&added.file, "/Sheet1/pivottable[1]", "values")
    };
    for name in names.split(", ") {
        assert_eq!(get(&format!("Price:{name}"), ""), format!("Price:{name}"));
        assert_eq!(get("Price", name), format!("Price:{name}"));
    }
    for name in others.split(", ") {
        get(&format!("Price:{name}:normal"), "");
    }
    assert_eq!(
        get("Price,Year:max,Price,Price", "sum,min,count"),
        "Price:sum,Year:max,Price:count,Price:count"
    );
    for values in [
        "Price:sum:running_total",
        "Price:percent",
        "Price:sum:name=Net",
        "Price:sum:normal:Net",
    ] {
        let node = NewNode::wire("pivottable")
            .prop(Key::wire("source"), "A1:D4")
            .prop(Key::wire("value"), values);
        let error = file.add("/Sheet1", node).err().unwrap();
        assert_eq!(error.code(), Code::UnsupportedProperty, "{values}");
        assert_eq!(error.property_wire(), Some("value"));
    }
}

#[test]
fn captions_that_are_taken_are_numbered() {
    let mut rows = vec![[Some("A"), Some("K"), Some("Sum of A")]];
    rows.extend([[Some("2"), None, Some("3")]; 8]);
    let node = report("K", "A,A,Sum of A,A:max");
    let added = table(&rows).add("/Sheet1", node).unwrap().file;
    for (at, caption) in [
        ("G4", "Sum of A2"),
        ("H4", "Sum of A3"),
        ("I4", "Sum of Sum of A"),
        ("J4", "Max of A"),
    ] {
        assert_eq!(prop(&added, &format!("/Sheet1/{at}"), "display"), caption);
    }
}

#[test]
fn rows_and_columns_through_a_report_or_its_source_stay() {
    let file = source();
    assert!(file.remove("/Sheet1/row[2]").is_ok());
    let file = file.add(
        "/",
        NewNode::wire("sheet").prop(Key::wire("name"), "Report"),
    );
    let node = NewNode::wire("pivottable")
        .prop(Key::wire("source"), "Sheet1!A1:D4")
        .prop(Key::wire("rows"), "Year")
        .prop(Key::wire("values"), "Price");
    let file = file.unwrap().file.add("/Report", node).unwrap().file;
    for path in [
        "/Sheet1/row[2]",
        "/Sheet1/col[2]",
        "/Report/row[2]",
        "/Report/col[1]",
    ] {
        let error = file.remove(path).err().unwrap();
        assert_eq!(error.code(), Code::UnsupportedCapability, "{path}");
    }
}

#[test]
fn source_references_are_read_as_excel_writes_them() {
    let input = include_bytes!("../../../test-data/ooxml/defined-names/pv-tablename.xlsx");
    let file = litchi_ops::open_bytes(input.to_vec()).unwrap();
    let node = |source: &str| {
        NewNode::wire("pivot")
            .prop(Key::wire("src"), source.to_owned())
            .prop(Key::wire("position"), "G3")
            .prop(Key::wire("rows"), "Field1")
            .prop(Key::wire("values"), "Field2")
    };
    let added = file.add("/Tabelle2", node("Tabelle1[#All]")).unwrap().file;
    assert_eq!(
        prop(&added, "/Tabelle2/pivottable[2]", "source"),
        "Tabelle1"
    );
    let name = NewNode::wire("namedrange")
        .prop(Key::wire("name"), "Moving")
        .prop(Key::wire("ref"), "OFFSET(Tabelle1!$A$1,0,0,3,2)");
    let named = file.add("/", name).unwrap().file;
    let error = named.add("/Tabelle2", node("Moving")).err().unwrap();
    assert_eq!(error.code(), Code::UnsupportedProperty);
    assert_eq!(error.property_wire(), Some("src"));
    let error = file.add("/Tabelle2", node("A1:B3[#All]")).err().unwrap();
    assert_eq!(error.code(), Code::InvalidValue);

    let added = source()
        .add(
            "/Sheet1",
            NewNode::wire("pivot")
                .prop(Key::wire("source"), " Sheet1 ! A1:D4 ")
                .prop(Key::wire("values"), "Price"),
        )
        .unwrap();
    assert_eq!(
        prop(&added.file, "/Sheet1/pivottable[1]", "source"),
        "Sheet1!A1:D4"
    );
}

#[test]
fn numbers_within_one_second_keep_their_own_values() {
    let seconds = [0.6, 1.4];
    for order in [[0, 1], [1, 0]] {
        let serials = order.map(|i| (seconds[i] / 86_400.0).to_string());
        let mut rows = vec![[Some("K"), Some("T"), Some("V")]];
        rows.extend(
            serials
                .iter()
                .map(|n| [Some("a"), Some(n.as_str()), Some("1")]),
        );
        rows.extend([[Some("a"), None, None]; 6]);
        let file = table(&rows);
        let add =
            |rows: &str, values: &str| file.add("/Sheet1", report(rows, values)).unwrap().file;
        let number = |file: &File, at: &str| {
            let node = file.get(format!("/Sheet1/{at}").as_str()).unwrap();
            let text = node.view().text().unwrap().unwrap().into_owned();
            text.parse::<f64>().unwrap() * 86_400.0
        };
        let cache = |file: &File| part(file, "/xl/pivotCache/pivotCacheDefinition1.xml");

        // As a value: the cache holds the numbers themselves.
        let file = add("K", "T:sum,T:min,T:max,T:average,T:count");
        for (at, expected) in [("G5", 2.0), ("H5", 0.6), ("I5", 1.4), ("J5", 1.0)] {
            assert!(
                (number(&file, at) - expected).abs() < 1e-6,
                "{at} {order:?}"
            );
        }
        assert_eq!(prop(&file, "/Sheet1/K5", "display"), "2");
        assert!(!cache(&file).contains("<d "));
        for serial in &serials {
            assert!(cache(&file).contains(&format!(r#"<n v="{serial}"/>"#)));
        }

        // As a row field: one member for the second, as Excel saves it.
        let file = add("T", "V");
        assert!(cache(&file).contains(r#"<d v="1899-12-30T00:00:01"/>"#));
        assert_eq!(prop(&file, "/Sheet1/G4", "display"), "2");
        assert_eq!(prop(&file, "/Sheet1/G6", "display"), "2");

        // As both: a row for each number, in ascending order.
        let file = add("T", "T:sum,T:count");
        for (at, expected) in [
            ("F5", 0.6),
            ("F6", 1.4),
            ("G5", 0.6),
            ("G6", 1.4),
            ("G8", 2.0),
        ] {
            assert!(
                (number(&file, at) - expected).abs() < 1e-6,
                "{at} {order:?}"
            );
        }
        assert_eq!(prop(&file, "/Sheet1/H6", "display"), "1");
    }
}

#[test]
fn exact_headings_win_over_trimmed_ones() {
    let mut rows = vec![[Some("K "), Some("K"), Some("A:sum")]];
    rows.extend([[Some("x"), Some("1"), Some("2")]; 8]);
    let file = table(&rows);
    for name in ["K ", "K"] {
        let added = file.add("/Sheet1", report(name, "A:sum:sum")).unwrap().file;
        assert_eq!(prop(&added, "/Sheet1/pivottable[1]", "rows"), name);
    }
    let error = file.add("/Sheet1", report("K", "A:sum")).err().unwrap();
    assert!(
        format!("{error:?} {error}").contains("A:sum:sum"),
        "{error}"
    );
}
