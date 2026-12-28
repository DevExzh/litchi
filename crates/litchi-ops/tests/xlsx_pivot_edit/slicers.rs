//! Worksheet slicer views, links and reversible edits.
use super::*;

const VIEW: &str = "/Report/slicer[1]";
const ADD: &str = r#"{"command":"add","parent":"/Report","type":"slicer","props":{"pivotTable":"/Report/pivottable[1]","column":"region","columnCount":2,"name":"Regions","rowHeight":250000,"position":"H2"}}"#;

fn sample() -> File {
    run(&sales(), &format!("[{PIVOT},{ADD}]"))
}

#[test]
fn links_buttons_and_two_replays() {
    let file = sample();
    assert_eq!(file.query("slicer").unwrap().count(), 1);
    let field = prop(&file, VIEW, "pivotTable").unwrap();
    let file = run(
        &file,
        &format!(
            r#"[{{"command":"add","parent":"/Report","type":"slicer","props":{{"tableName":"{field}","field":"Channel"}}}}]"#
        ),
    );
    let opened = litchi_ops::open_bytes(file.to_bytes().unwrap()).unwrap();
    assert_eq!(
        prop(&opened, VIEW, "pivotTable"),
        prop(&opened, PATH, "name")
    );
    assert_eq!(prop(&opened, VIEW, "field").as_deref(), Some("Region"));
    assert_eq!(prop(&opened, VIEW, "itemCount").as_deref(), Some("3"));
    assert_eq!(
        prop(&opened, "/Report/slicer[2]", "rowHeight").as_deref(),
        Some("225425")
    );
    let id = prop(&file, VIEW, "pivotCacheId").unwrap();
    assert!(
        part(&file, "/xl/pivotCache/pivotCacheDefinition1.xml")
            .contains(&format!("pivotCacheId=\"{id}\""))
    );
    assert!(part(&file, "/xl/drawings/drawing1.xml").contains("mc:Fallback"));
    let dump = opened.dump().unwrap();
    for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
        let replay = litchi_ops::create(FileFormat::Xlsx)
            .unwrap()
            .batch(dump.items(), mode)
            .unwrap();
        assert_eq!(
            replay.file().query("slicer").unwrap().count(),
            2,
            "{:?}",
            dump.warnings()
        );
        for key in [
            "name",
            "caption",
            "field",
            "rowHeight",
            "columnCount",
            "position",
            "pivotTable",
            "itemCount",
        ] {
            assert_eq!(
                prop(replay.file(), VIEW, key),
                prop(&opened, VIEW, key),
                "{key}"
            );
        }
    }
}

#[test]
fn staged_values_and_exact_undo() {
    let file = sample();
    let before = file.to_bytes().unwrap();
    let equal =
        r#""caption":"Region","columnCount":2,"rowHeight":250000,"position":"H2","name":"Regions""#;
    let change =
        r#""name":"Other","position":"K9","rowHeight":350000,"columnCount":4,"caption":"A & B""#;
    let set = |v: &str| format!(r#"{{"command":"set","path":"{VIEW}","props":{{{v}}}}}"#);
    let same = run(&file, &format!("[{}]", set(equal)));
    assert!(same.to_bytes().unwrap() == before);
    let changed = run(&file, &format!("[{}]", set(change)));
    assert_eq!(prop(&changed, VIEW, "position").as_deref(), Some("K9"));
    assert_eq!(prop(&changed, VIEW, "caption").as_deref(), Some("A & B"));
    let xml = part(&changed, "/xl/drawings/drawing1.xml");
    assert_eq!(xml.matches("name=\"Other\"").count(), 2);
    let restored = run(&file, &format!("[{},{}]", set(change), set(equal)));
    for key in ["position", "name", "rowHeight", "columnCount", "caption"] {
        assert_eq!(prop(&restored, VIEW, key), prop(&file, VIEW, key));
    }
    assert!(file.remove(PATH).is_err());
    assert!(file.set(PATH, props! {Key::wire("rows")=>"Year"}).is_err());
    let edit = file.edit(|tx| tx.remove(VIEW)).unwrap();
    assert!(parts(edit.file(), "slicer").is_empty());
    assert!(edit.file().remove(PATH).is_ok());
    assert!(
        edit.patch()
            .inverse()
            .apply(edit.file())
            .unwrap()
            .to_bytes()
            .unwrap()
            == before
    );
}

fn warns(file: &File, key: &str, value: &str) {
    for props in [
        format!(r#""{key}":"{value}","caption":"New""#),
        format!(r#""caption":"New","{key}":"{value}""#),
    ] {
        let text = format!(r#"[{{"command":"set","path":"{VIEW}","props":{{{props}}}}}]"#);
        let items = batch::from_bytes(text.as_bytes(), &Default::default()).unwrap();
        let err = file.apply(&items[0]).err().unwrap();
        assert_eq!(err.code(), Code::UnsupportedProperty);
        assert_eq!(err.property_wire(), Some(key));
        for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
            let options = batch::Options::new()
                .mode(mode)
                .unsupported(batch::Unsupported::Warn);
            let result = file.batch_with(&items, &options).unwrap();
            let ItemResult::Applied(item) = &result.value()[0] else {
                panic!("refused {props}")
            };
            assert_eq!(item.warnings[0].property_wire(), Some(key));
            assert_eq!(prop(result.file(), VIEW, "caption").as_deref(), Some("New"));
        }
    }
}

#[test]
fn warnings_and_invalid_values() {
    let file = sample();
    for key in ["column", "pivotCacheId", "ItemCount", "cache", "unknown"] {
        warns(&file, key, "value");
    }
    for (key, n) in [("rowHeight", 0), ("columnCount", 20001)] {
        let e = file
            .set(
                VIEW,
                props! {Key::wire(key)=>n, Key::wire("caption")=>"New"},
            )
            .err()
            .unwrap();
        assert_eq!(e.code(), Code::InvalidValue);
    }
}

#[test]
fn excel_views_keep_their_other_parts() {
    let file = fixture("microsoft-office/excel/excel-pivot-controls.xlsx");
    let path = "/Sheet2/slicer[1]";
    assert_eq!(prop(&file, path, "itemCount").as_deref(), Some("2"));
    assert_eq!(
        prop(&file, path, "pivotCacheId").as_deref(),
        Some("2018148052")
    );
    let updated = file
        .set(
            path,
            props! {Key::wire("caption")=>"Places",Key::wire("columnCount")=>2},
        )
        .unwrap();
    for uri in [
        "/xl/drawings/drawing2.xml",
        "/xl/slicerCaches/slicerCache1.xml",
        "/xl/workbook.xml",
    ] {
        assert!(part(&file, uri) == part(&updated, uri), "{uri}");
    }
    let rest = updated.remove(path).unwrap();
    assert_eq!(parts(&rest, "slicerCache").len(), 1);
    assert_eq!(prop(&rest, path, "name").as_deref(), Some("Product"));
}

#[test]
fn damaged_sibling_cache_does_not_hide_a_view() {
    let file = fixture("microsoft-office/excel/excel-pivot-controls.xlsx");
    use std::io::{Cursor, Write as _};
    let mut z = zip::ZipArchive::new(Cursor::new(file.to_bytes().unwrap())).unwrap();
    let mut out = zip::ZipWriter::new(Cursor::new(Vec::new()));
    for i in 0..z.len() {
        let part = z.by_index(i).unwrap();
        if part.name().unwrap() == "xl/slicerCaches/slicerCache2.xml" {
            out.start_file(
                part.name().unwrap(),
                zip::write::SimpleFileOptions::default(),
            )
            .unwrap();
            out.write_all(b"<broken>").unwrap();
        } else {
            out.raw_copy_file(part).unwrap();
        }
    }
    let damaged = litchi_ops::open_bytes(out.finish().unwrap().into_inner()).unwrap();
    assert_eq!(
        prop(&damaged, "/Sheet2/slicer[1]", "field").as_deref(),
        Some("Region")
    );
    assert_eq!(
        prop(&damaged, "/Sheet2/slicer[2]", "name").as_deref(),
        Some("Product")
    );
    assert_eq!(prop(&damaged, "/Sheet2/slicer[2]", "itemCount"), None);
}

#[test]
fn shared_cache_lives_until_the_last_view() {
    let file = sample();
    let before = part(&file, "/xl/slicerCaches/slicerCache1.xml");
    let second = ADD.replace("Regions", "Brands").replace("H2", "M2");
    let next = run(&file, &format!("[{second}]"));
    assert_eq!(parts(&next, "slicerCache").len(), 1);
    let next = next.remove(VIEW).unwrap();
    assert_eq!(prop(&next, VIEW, "name").as_deref(), Some("Brands"));
    assert_eq!(part(&next, "/xl/slicerCaches/slicerCache1.xml"), before);
    let final_file = next.remove(VIEW).unwrap();
    assert!(parts(&final_file, "slicer").is_empty());
    assert!(!part(&final_file, "/xl/workbook.xml").contains("Slicer_Region"));
}

#[test]
fn existing_names_and_missing_fields_blame_the_input_key() {
    let second = PIVOT
        .replace("A1:E6", "B1:E6")
        .replace("Region", "Channel")
        .replace(r#""filters":"Channel""#, r#""name":"Other""#)
        .replace("B2", "B20");
    let file = run(&sales(), &format!("[{PIVOT},{second},{ADD}]"));
    let next = ADD
        .replace("Regions", "Channels")
        .replace("region", "Channel");
    let file = run(&file, &format!("[{next}]"));
    warns(&file, "NAME", "Channels");
    warns(&file, "tableName", "Other");
    warns(&file, "style", "CustomStyle");
}

fn page_slicer(item: &str, hidden: bool) -> String {
    let file = run(&sales(), &format!("[{PIVOT}]"));
    let file = markup::edited(
        &file,
        &[("/xl/pivotTables/pivotTable1.xml", &|xml| {
            let mut xml = xml.replace("<pageField ", &format!("<pageField {item} "));
            if hidden {
                let i = xml.find("axis=\"axisPage\"").unwrap();
                xml.replace_range(i.., &xml[i..].replacen("<item x=", "<item h=\"1\" x=", 1));
            }
            xml
        })],
    );
    let file = run(&file, &format!("[{}]", ADD.replace("region", "Channel")));
    part(&file, "/xl/slicerCaches/slicerCache1.xml")
}

#[test]
fn page_item_is_an_index_into_the_pivot_items() {
    // The pivot lists Online (cache index one) before Retail.
    let xml = page_slicer("item=\"0\"", false);
    assert!(
        xml.contains(r#"<i x="1" s="1"/>"#) && xml.contains(r#"<i x="0" s="0"/>"#),
        "{xml}"
    );
    let hidden = page_slicer("hier=\"-1\"", true);
    assert!(
        hidden.contains(r#"<i x="1" s="0"/>"#) && hidden.contains(r#"<i x="0" s="1"/>"#),
        "{hidden}"
    );
}

#[test]
fn buttons_follow_the_pivot_or_the_sorted_shared_values() {
    let file = run(&sales(), &format!("[{PIVOT},{ADD}]"));
    let buttons = |f: &File, n| {
        part(f, &format!("/xl/slicerCaches/slicerCache{n}.xml"))
            .split("<i x=\"")
            .skip(1)
            .map(|s| s.as_bytes()[0] - b'0')
            .collect::<Vec<_>>()
    };
    assert_eq!(buttons(&file, 1), [1, 2, 0]);
    let file = run(
        &file,
        &format!(
            "[{}]",
            ADD.replace("region", "Units").replace("Regions", "Units")
        ),
    );
    assert_eq!(buttons(&file, 2), [0, 1, 3, 2]);
}

#[test]
fn bare_pivot_name_resolves_on_the_host_before_equality() {
    let first = PIVOT.replace("\"position\":", "\"name\":\"Sales\",\"position\":");
    let second = first
        .replace("Sales", "Other")
        .replace("/Report", "/Sheet1")
        .replace("B2", "H9");
    let add = ADD.replace("\"parent\":\"/Report\"", "\"parent\":\"/Sheet1\"");
    let f = run(&sales(), &format!("[{first},{second},{add}]"));
    let f = markup::edited(
        &f,
        &[("/xl/pivotTables/pivotTable2.xml", &|s| {
            s.replace("Other", "Sales")
        })],
    );
    let path = "/Sheet1/slicer[1]";
    let changed = f
        .set(path, props! {Key::wire("pivotTable")=>"Sales"})
        .unwrap();
    let cache = parts(&changed, "slicerCache").pop().unwrap();
    assert!(part(&changed, &cache).contains("tabId=\"1\""));
    let same = changed
        .set(path, props! {Key::wire("source")=>"Sales"})
        .unwrap();
    assert!(same.to_bytes().unwrap() == changed.to_bytes().unwrap());
}

#[test]
fn schema_lists_the_slicer_aliases() {
    let schema = litchi_ops::schema(FileFormat::Xlsx);
    let slicer = schema.element_named("slicer").unwrap();
    for (name, alias) in [
        ("pivotTable", "pivot"),
        ("pivotTable", "source"),
        ("pivotTable", "tableName"),
        ("field", "column"),
    ] {
        assert!(
            slicer
                .property(Key::wire(name))
                .unwrap()
                .aliases()
                .any(|a| a == alias),
            "{alias}"
        );
    }
}

#[test]
fn dependent_pivot_message_names_the_control_without_requiring_excel() {
    let file = sample();
    let e = file.remove(PATH).err().unwrap();
    assert!(
        e.message().contains("slicer") && !e.message().contains("in Excel"),
        "{e}"
    );
}

#[test]
fn a_cache_connected_to_two_reports_is_reused() {
    let first = PIVOT.replace("\"position\":", "\"name\":\"Sales\",\"position\":");
    let second = first.replace("Sales", "Other").replace("B2", "B20");
    let file = run(&sales(), &format!("[{first},{second},{ADD}]"));
    let file = markup::edited(
        &file,
        &[("/xl/slicerCaches/slicerCache1.xml", &|s| {
            s.replace(
                "</pivotTables>",
                r#"<pivotTable tabId="2" name="Other"/></pivotTables>"#,
            )
        })],
    );
    let next = ADD
        .replace("Regions", "Also")
        .replace("pivottable[1]", "pivottable[2]");
    let f = run(&file, &format!("[{next}]"));
    assert_eq!(parts(&f, "slicerCache").len(), 1);
}

fn table_slicer() -> File {
    let file = sample();
    markup::edited(
        &file,
        &[
            ("/xl/slicerCaches/slicerCache1.xml", &|s| {
                let start = s.find("<pivotTables>").unwrap();
                format!(
                    r#"{}<extLst><ext xmlns:x15="http://schemas.microsoft.com/office/spreadsheetml/2010/11/main"><x15:tableSlicerCache tableId="1" column="1"/></ext></extLst></slicerCacheDefinition>"#,
                    &s[..start]
                )
            }),
            ("/xl/workbook.xml", &|s| {
                s.replace(
                    "BBE1A952-AA13-448e-AADC-164F8A28A991",
                    "46BE6895-7355-4a93-B00E-2C351335B9C9",
                )
            }),
            ("/xl/worksheets/sheet2.xml", &|s| {
                s.replace(
                    "A8765BA9-456A-4dab-B4F3-ACF838C121DE",
                    "3A4CF648-6AED-40f4-86FF-DC5316D8AED3",
                )
            }),
        ],
    )
}

#[test]
fn table_slicers_are_refused_before_editing_any_part() {
    let f = table_slicer();
    let next = ADD
        .replace("Regions", "Channels")
        .replace("region", "Channel");
    for file in [f.clone(), run(&f, &format!("[{next}]"))] {
        let before = file.to_bytes().unwrap();
        let error = file.remove(VIEW).err().unwrap();
        assert!(error.message().contains("table slicer"), "{error}");
        let error = file
            .set(VIEW, props! {Key::wire("Caption")=>"Other"})
            .err()
            .unwrap();
        assert_eq!(error.code(), Code::UnsupportedProperty);
        assert_eq!(error.property_wire(), Some("Caption"));
        assert!(before == file.to_bytes().unwrap());
    }
}

#[test]
fn table_and_pivot_views_keep_separate_owners() {
    let f = table_slicer();
    let view = part(&f, "/xl/slicers/slicer1.xml");
    let cache = part(&f, "/xl/slicerCaches/slicerCache1.xml");
    let next = ADD
        .replace("Regions", "Channels")
        .replace("region", "Channel");
    let both = run(&f, &format!("[{next}]"));
    assert_eq!(parts(&both, "/slicers/").len(), 2);
    let path = "/Report/slicer[2]";
    let edited = both
        .set(path, props! {Key::wire("caption")=>"Change"})
        .unwrap();
    assert_eq!(prop(&edited, path, "caption").as_deref(), Some("Change"));
    let left = edited.remove(path).unwrap();
    for file in [&both, &edited, &left] {
        assert_eq!(part(file, "/xl/slicers/slicer1.xml"), view);
        assert_eq!(part(file, "/xl/slicerCaches/slicerCache1.xml"), cache);
    }
    assert_eq!(parts(&left, "/slicers/").len(), 1);
}

#[test]
fn removing_the_last_host_frees_the_remote_pivot() {
    let add = ADD.replace("\"parent\":\"/Report\"", "\"parent\":\"/Other\"");
    let f = run(
        &sales(),
        &format!(
            "[{{\"command\":\"add\",\"parent\":\"/\",\"type\":\"sheet\",\"props\":{{\"name\":\"Other\"}}}},{PIVOT},{add}]"
        ),
    );
    let before = f.to_bytes().unwrap();
    let edit = f.edit(|tx| tx.remove("/Other")).unwrap();
    let left = edit.file();
    assert!(parts(left, "slicer").is_empty());
    assert!(parts(left, "drawing").is_empty());
    assert!(!part(left, "/xl/workbook.xml").contains("Slicer_Region"));
    left.remove(PATH).unwrap();
    assert!(
        edit.patch()
            .inverse()
            .apply(left)
            .unwrap()
            .to_bytes()
            .unwrap()
            == before
    );
}

#[test]
fn host_removal_keeps_views_and_caches_on_other_sheets() {
    let add = ADD
        .replace("\"parent\":\"/Report\"", "\"parent\":\"/Other\"")
        .replace("Regions", "OtherView");
    let f = run(
        &sample(),
        &format!(
            "[{{\"command\":\"add\",\"parent\":\"/\",\"type\":\"sheet\",\"props\":{{\"name\":\"Other\"}}}},{add}]"
        ),
    );
    let cache = part(&f, "/xl/slicerCaches/slicerCache1.xml");
    let f = f.remove("/Other").unwrap();
    assert_eq!(parts(&f, "/slicers/").len(), 1);
    assert_eq!(part(&f, "/xl/slicerCaches/slicerCache1.xml"), cache);
    assert!(f.remove(PATH).is_err());
    f.remove("/Report").unwrap();
}

#[test]
fn activation_does_not_rewrite_creation_version_or_layout() {
    let xml = part(&sample(), "/xl/pivotTables/pivotTable1.xml");
    assert!(
        xml.contains("createdVersion=\"3\"") && !xml.contains("hideValuesRow"),
        "{xml}"
    );
}

#[test]
fn restored_slicers_do_not_warn_about_their_own_parts() {
    let file = sample();
    let dump = file.dump().unwrap();
    for w in dump.warnings() {
        assert!(
            !w.message().contains("shapes")
                && !w.message().contains("drawing")
                && !w.message().contains("Slicer_Region"),
            "{w}"
        );
    }
    let resized = markup::edited(
        &file,
        &[("/xl/drawings/drawing1.xml", &|s| {
            s.replace("<xdr:col>10</xdr:col>", "<xdr:col>12</xdr:col>")
        })],
    );
    assert!(
        resized
            .dump()
            .unwrap()
            .warnings()
            .iter()
            .any(|w| w.message().contains("slicer"))
    );
}

#[test]
fn unrelated_shapes_and_unsupported_slicer_styles_still_warn() {
    let file = sample();
    let extra = markup::edited(
        &file,
        &[("/xl/drawings/drawing1.xml", &|s| {
            s.replace("</xdr:twoCellAnchor>","</xdr:twoCellAnchor><xdr:twoCellAnchor><xdr:grpSp/><xdr:clientData/></xdr:twoCellAnchor>")
        })],
    );
    assert!(
        extra
            .dump()
            .unwrap()
            .warnings()
            .iter()
            .any(|w| w.message().contains("shapes"))
    );
    let styled = markup::edited(
        &file,
        &[("/xl/slicers/slicer1.xml", &|s| {
            s.replacen("rowHeight=", r#"style="Custom" rowHeight="#, 1)
        })],
    );
    let dump = styled.dump().unwrap();
    assert!(
        dump.warnings()
            .iter()
            .any(|w| w.message().contains("slicers"))
    );
    assert!(
        !dump
            .items()
            .iter()
            .any(|i| i.kind.as_deref() == Some("slicer"))
    );
}

#[test]
fn new_part_reports_its_position_in_relationship_order() {
    use litchi_opc::{OpcPackage, PackURI, PackageWriter};
    let mut package =
        OpcPackage::from_bytes(&table_slicer().to_bytes().unwrap(), Default::default()).unwrap();
    let sheet = package
        .get_part_mut(&PackURI::new("/xl/worksheets/sheet2.xml").unwrap())
        .unwrap();
    let id = sheet
        .rels()
        .iter()
        .find(|r| r.reltype().ends_with("/slicer"))
        .unwrap()
        .r_id()
        .to_owned();
    let rel = sheet.rels_mut().remove(&id).unwrap();
    sheet.rels_mut().add_relationship(
        rel.reltype().into(),
        rel.target_ref().into(),
        "rId90".into(),
        false,
    );
    let xml = String::from_utf8(sheet.blob().to_vec()).unwrap();
    sheet.set_blob(xml.replace(&id, "rId90").into_bytes());
    let file = litchi_ops::open_bytes(PackageWriter::to_bytes(&package).unwrap()).unwrap();
    let added = file
        .add(
            "/Report",
            litchi_ops::NewNode::wire("slicer")
                .prop(Key::wire("pivotTable"), PATH)
                .prop(Key::wire("field"), "Channel")
                .prop(Key::wire("name"), "Channels"),
        )
        .unwrap();
    assert_eq!(
        prop(&added.file, &added.path.to_string(), "name").as_deref(),
        Some("Channels")
    );
    assert_eq!(added.path.to_string(), VIEW.replace("/Report", "/sheet[2]"));
}

#[test]
fn an_empty_prefixed_extension_list_preserves_opaque_siblings() {
    let file = run(&sales(), &format!("[{PIVOT}]"));
    let file = markup::edited(
        &file,
        &[("/xl/workbook.xml", &|xml| {
            xml.replace("</workbook>",r#"<m:extLst xmlns:m="http://schemas.openxmlformats.org/spreadsheetml/2006/main" /> <!--opaque--></workbook>"#)
        })],
    );
    let before = part(&file, "/xl/workbook.xml");
    assert!(before.contains("<!--opaque-->"));
    let added = run(&file, &format!("[{ADD}]"));
    let book = part(&added, "/xl/workbook.xml");
    assert_eq!(book.matches("<m:extLst").count(), 1);
    assert!(book.contains("</m:extLst> <!--opaque-->"));
    assert_eq!(added.query("slicer").unwrap().count(), 1);
}

#[test]
fn a_private_list_with_the_same_name_does_not_hide_the_cache_link() {
    const EXTRA: &str = r#"<u:slicerCaches xmlns:u="urn:private"/>"#;
    let file = markup::edited(
        &sample(),
        &[("/xl/workbook.xml", &|s| {
            s.replace("<x14:slicerCaches>", &format!("{EXTRA}<x14:slicerCaches>"))
        })],
    );
    let removed = file.remove(VIEW).unwrap();
    assert!(part(&removed, "/xl/workbook.xml").contains(EXTRA));
    assert!(parts(&removed, "/slicerCaches/").is_empty());
}
