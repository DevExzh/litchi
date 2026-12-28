//! Reports in the markup of other writers: filter columns, character
//! references, quotes and extensions.

use super::*;

const SHEET: &str = "/xl/worksheets/sheet2.xml";
const SOURCE: &str = "/xl/worksheets/sheet1.xml";
const BOOK: &str = "/xl/workbook.xml";
const TABLE: &str = "/xl/pivotTables/pivotTable1.xml";
const CACHE: &str = "/xl/pivotCache/pivotCacheDefinition1.xml";

fn add(props: &str) -> String {
    format!(
        r#"{{"command":"add","parent":"/Report","type":"pivottable","props":{{"source":"Sheet1!A1:E6","values":"Price",{props}}}}}"#
    )
}

/// The file with the text of some parts replaced.
pub(super) fn edited(file: &File, edits: &[(&str, &dyn Fn(String) -> String)]) -> File {
    let bytes = file.to_bytes().unwrap();
    let mut package = litchi_opc::OpcPackage::from_bytes(&bytes, Default::default()).unwrap();
    for (name, edit) in edits {
        let name = litchi_opc::PackURI::new(*name).unwrap();
        let part = package.get_part_mut(&name).unwrap();
        let old = String::from_utf8(part.blob().to_vec()).unwrap();
        let new = edit(old.clone());
        assert_ne!(old, new, "{name}");
        part.set_blob(new.into_bytes());
    }
    litchi_ops::open_bytes(litchi_opc::PackageWriter::to_bytes(&package).unwrap()).unwrap()
}

/// Three filters above a table at B8, with these attributes of the location
/// and of the definition. The cells A4:J7 above the table hold own text.
fn filtered(counts: &str, order: &str) -> File {
    arranged("Year,Channel,Units", counts, order)
}

/// The same for these filters. More filters need more rows above the table.
fn arranged(filters: &str, counts: &str, order: &str) -> File {
    let count = filters.split(',').count();
    let pivot = add(&format!(
        r#""rows":"Region","filters":"{filters}","position":"B4""#
    ));
    let file = run(&sales(), &format!("[{pivot}]"));
    let stored = &format!(r#"rowPageCount="{count}" colPageCount="1""#);
    assert!(part(&file, TABLE).contains(stored));
    let file = edited(
        &file,
        &[(TABLE, &|xml| {
            let xml = xml
                .replace(r#" pageWrap="0""#, "")
                .replace(r#" pageOverThenDown="0""#, "")
                .replace(r#" pageOverThenDown="false""#, "");
            assert!(!xml.contains("pageOverThenDown") && !xml.contains("pageWrap"));
            xml.replace(stored, counts).replace(
                "<pivotTableDefinition ",
                &format!("<pivotTableDefinition {order} "),
            )
        })],
    );
    let top = count as u32 + 5;
    let commands: Vec<_> = rows(4..top)
        .map(|cell| {
            format!(r#"{{"command":"set","path":"/Report/{cell}","props":{{"value":"own"}}}}"#)
        })
        .collect();
    let file = run(&file, &format!("[{}]", commands.join(",")));
    let location = format!("B{top}:C{}", top + 4);
    assert_eq!(prop(&file, PATH, "location").as_deref(), Some(&*location));
    file
}

fn rows(rows: std::ops::Range<u32>) -> impl Iterator<Item = String> {
    rows.flat_map(|row| ('A'..='J').map(move |column| format!("{column}{row}")))
}

fn above() -> impl Iterator<Item = String> {
    rows(4..8)
}

/// Whether a cell is one of the filters with these names or its selection.
fn is_filter(names: &[&str], cell: &str) -> bool {
    names.iter().any(|name| {
        let (column, row) = name.split_at(1);
        let next = char::from(column.as_bytes()[0] + 1);
        cell == *name || *cell == format!("{next}{row}")
    })
}

const DOWN: &str = "";
const OVER: &str = r#"pageOverThenDown="1""#;

#[test]
fn filters_side_by_side_leave_the_cells_between_them() {
    let one = r#"rowPageCount="1" colPageCount="3""#;
    let square = r#"rowPageCount="2" colPageCount="2""#;
    let column = r#"rowPageCount="3" colPageCount="1""#;
    for (counts, order, names) in [
        (square, DOWN, ["B5", "B6", "E5"]),
        (square, OVER, ["B5", "E5", "B6"]),
        (one, DOWN, ["B6", "E6", "H6"]),
        (one, OVER, ["B6", "E6", "H6"]),
        (column, DOWN, ["B4", "B5", "B6"]),
        (column, OVER, ["B4", "B5", "B6"]),
        // The second count follows from the first.
        (r#"rowPageCount="2""#, DOWN, ["B5", "B6", "E5"]),
        (r#"colPageCount="2""#, OVER, ["B5", "E5", "B6"]),
        (r#"colPageCount="3""#, DOWN, ["B6", "E6", "H6"]),
        // Without counts the filters are in one column if they do not wrap.
        ("", DOWN, ["B4", "B5", "B6"]),
        ("", r#"pageWrap="0""#, ["B4", "B5", "B6"]),
        ("", r#"pageWrap="3""#, ["B4", "B5", "B6"]),
    ] {
        let after = filtered(counts, order).remove(PATH).unwrap();
        for cell in above() {
            let gone = is_filter(&names, &cell);
            let left = prop(&after, &format!("/Report/{cell}"), "display");
            assert_eq!(
                left.as_deref(),
                (!gone).then_some("own"),
                "{counts} {order} {cell}"
            );
        }
    }
    // A formula that reads a free cell does not read the report.
    let file = run(
        &filtered(r#"rowPageCount="2" colPageCount="2""#, DOWN),
        r#"[{"command":"set","path":"/Sheet1/G1","props":{"formula":"GETPIVOTDATA(\"Price\",Report!D5)"}}]"#,
    );
    assert!(file.remove(PATH).is_ok());
}

#[test]
fn filter_counts_that_contradict_each_other_refuse_the_removal() {
    for (counts, order) in [
        (r#"rowPageCount="3" colPageCount="3""#, OVER),
        (r#"rowPageCount="2" colPageCount="3""#, OVER),
        (r#"rowPageCount="3" colPageCount="2""#, OVER),
        (r#"rowPageCount="3" colPageCount="2""#, DOWN),
        ("", r#"pageWrap="2""#),
        // More places than filters, or none.
        (r#"rowPageCount="4" colPageCount="1""#, DOWN),
        (r#"rowPageCount="1" colPageCount="4""#, OVER),
        (r#"rowPageCount="0" colPageCount="0""#, DOWN),
        // Filters that go across first are not in one column.
        ("", OVER),
    ] {
        let file = filtered(counts, order);
        let error = file.remove(PATH).err().unwrap();
        assert_eq!(error.code(), Code::UnsupportedCapability, "{counts}");
        assert!(error.message().contains("rowPageCount"), "{error}");
        for cell in above() {
            let left = prop(&file, &format!("/Report/{cell}"), "display");
            assert_eq!(left.as_deref(), Some("own"), "{counts} {order} {cell}");
        }
        // The cells go with the sheet, whatever the counts say.
        assert!(file.remove("/Report").is_ok(), "{counts} {order}");
    }
}

#[test]
fn the_wrap_setting_arranges_four_filters_in_two_columns() {
    let file = |order| arranged("Year,Channel,Units,Price", r#"colPageCount="2""#, order);
    for (order, names) in [
        (r#"pageWrap="2""#, ["B6", "B7", "E6", "E7"]),
        (r#"pageWrap="3""#, ["B5", "B6", "B7", "E5"]),
    ] {
        let after = file(order).remove(PATH).unwrap();
        for cell in rows(4..9) {
            let left = prop(&after, &format!("/Report/{cell}"), "display");
            let own = (!is_filter(&names, &cell)).then_some("own");
            assert_eq!(left.as_deref(), own, "{order} {cell}");
        }
    }
    let error = file(DOWN).remove(PATH).err().unwrap();
    assert_eq!(error.code(), Code::UnsupportedCapability);
}

#[test]
fn numeric_character_references_do_not_hide_a_formula() {
    let pivot = add(r#""rows":"Region","position":"B4""#);
    let file = run(
        &sales(),
        &format!(
            r#"[{pivot},{{"command":"set","path":"/Sheet1/G1","props":{{"formula":"GETPIVOTDATA(\"Price\",'Report'!B4)"}}}}]"#
        ),
    );
    for (double, single) in [("\"", "'"), ("&#34;", "&#39;"), ("&#x22;", "&#x27;")] {
        let file = edited(
            &file,
            &[(SOURCE, &|xml| {
                let start = xml.find("GETPIVOTDATA").unwrap();
                let end = start + xml[start..].find('<').unwrap();
                let call = format!("GETPIVOTDATA({double}Price{double},{single}Report{single}!B4)");
                format!("{}{call}{}", &xml[..start], &xml[end..])
            })],
        );
        let Err(error) = file.remove(PATH) else {
            panic!("the formula with {double} was not seen");
        };
        assert!(error.message().contains("GETPIVOTDATA"), "{error}");
    }
}

#[test]
fn formulas_that_read_another_workbook_do_not_read_the_report() {
    let pivot = add(r#""rows":"Region","position":"B4""#);
    let file = run(
        &sales(),
        &format!(
            r#"[{pivot},{{"command":"set","path":"/Sheet1/G1","props":{{"formula":"GETPIVOTDATA(\"Price\",Report!B4)"}}}}]"#
        ),
    );
    for (reference, used) in [
        ("[1]Report!B4", false),
        ("'[1]Report'!B4", false),
        ("[0]Report!B4", true),
        ("'[0]Report'!B4", true),
    ] {
        let file = edited(
            &file,
            &[(SOURCE, &|xml| xml.replace("Report!B4", reference))],
        );
        assert_eq!(file.remove(PATH).is_err(), used, "{reference}");
    }
}

#[test]
fn single_quotes_in_the_workbook_do_not_keep_the_cache() {
    let pivot = add(r#""rows":"Region","position":"B4""#);
    let file = edited(
        &run(&sales(), &format!("[{pivot}]")),
        &[(BOOK, &|xml| xml.replace('"', "'"))],
    );
    for path in [PATH, "/Report"] {
        let after = file.remove(path).unwrap();
        assert_eq!(parts(&after, "pivot"), Vec::<String>::new(), "{path}");
        assert!(!part(&after, BOOK).contains("pivotCache"), "{path}");
    }
}

#[test]
fn a_cache_that_only_an_extension_lists_keeps_its_relationship() {
    let pivot = add(r#""rows":"Region","position":"B4""#);
    let file = edited(
        &run(&sales(), &format!("[{pivot}]")),
        &[(BOOK, &|xml| {
            let start = xml.find("<pivotCaches").unwrap();
            let end = xml.find("</pivotCaches>").unwrap() + "</pivotCaches>".len();
            let list = xml[start..end]
                .replace("<pivotCaches", "<x15:pivotCaches")
                .replace("</pivotCaches>", "</x15:pivotCaches>");
            format!(
                r#"{}{}"#,
                &xml[..start],
                xml[end..].replace(
                    "</workbook>",
                    &format!(
                        r#"<extLst><ext uri="{{841E416B-1EF1-43b6-AB56-02D37102CBD5}}" xmlns:x15="http://schemas.microsoft.com/office/spreadsheetml/2010/11/main">{list}</ext></extLst></workbook>"#
                    )
                )
            )
        })],
    );
    let after = file.remove(PATH).unwrap();
    assert_eq!(parts(&after, "pivotTables").len(), 0);
    assert_eq!(parts(&after, "pivotCache").len(), 2);
    let bytes = after.to_bytes().unwrap();
    let package = litchi_opc::OpcPackage::from_bytes(&bytes, Default::default()).unwrap();
    let main = package.main_document_part().unwrap();
    let text = std::str::from_utf8(main.blob()).unwrap();
    let at = text.find("<x15:pivotCaches").unwrap();
    let id = text[at..].split("r:id=\"").nth(1).unwrap();
    let id = id.split('"').next().unwrap();
    assert!(main.rels().iter().any(|rel| rel.r_id() == id));
}

#[test]
fn an_extended_format_blocks_only_the_pivot_it_covers() {
    let first = add(r#""rows":"Region","position":"B4""#);
    let second = add(r#""rows":"Channel","position":"H4""#);
    let pivots = run(&sales(), &format!("[{first},{second}]"));
    let covering = |range: &str, quote: char| {
        edited(
            &pivots,
            &[(SHEET, &|xml| {
                let end = xml.rfind("</").unwrap();
                format!(
                    r#"{}<extLst><ext uri="{{78C0D931-6437-407d-A8EE-F0AAD7539E65}}" xmlns:x14="http://schemas.microsoft.com/office/spreadsheetml/2009/9/main"><x14:conditionalFormattings><x14:conditionalFormatting xmlns:xm="http://schemas.microsoft.com/office/excel/2006/main" pivot={quote}1{quote}><x14:cfRule type="dataBar" id="{{0E8B2A70-0F6C-4B6E-9A43-7E4D3C0C5D11}}"><x14:dataBar><x14:cfvo type="autoMin"/><x14:cfvo type="autoMax"/></x14:dataBar></x14:cfRule><xm:sqref>{range}</xm:sqref></x14:conditionalFormatting></x14:conditionalFormattings></ext></extLst>{}"#,
                    &xml[..end],
                    &xml[end..]
                )
            })],
        )
    };
    let at = |index: usize| format!("/Report/pivottable[{index}]");
    for quote in ['"', '\''] {
        let file = covering("I5:I6", quote);
        let left = file.remove(at(1).as_str()).unwrap();
        assert!(part(&left, SHEET).contains("<xm:sqref>I5:I6</xm:sqref>"));
        let error = file.remove(at(2).as_str()).err().unwrap();
        assert!(error.message().contains("conditional format"), "{error}");
    }
    let both = covering("C5:C6 I5:I6", '"');
    assert!(both.remove(at(1).as_str()).is_err());
    assert!(both.remove(at(2).as_str()).is_err());
    assert!(
        covering("unknown", '"').remove(at(1).as_str()).is_err(),
        "an unreadable range could cover any report"
    );
}

#[test]
fn a_slicer_without_a_pivot_keeps_the_cache_it_names() {
    let unlisted = |xml: String| {
        let start = xml.find("<pivotTables>").unwrap();
        let end = xml.find("</pivotTables>").unwrap() + "</pivotTables>".len();
        format!("{}{}", &xml[..start], &xml[end..])
    };
    let file = fixture("microsoft-office/excel/excel-pivot-controls.xlsx");
    let chart = parts(&file, "/charts/chart")
        .into_iter()
        .find(|name| part(&file, name).contains("pivotSource"))
        .unwrap();
    for quote in ['"', '\''] {
        let number = format!("pivotCacheId={quote}2018148052{quote}");
        let requoted = |xml: String| {
            xml.replace("pivotCacheId=\"2018148052\"", &number)
                .replace("</pivotCacheDefinition>", " </pivotCacheDefinition>")
        };
        let file = edited(
            &file,
            &[
                ("/xl/slicerCaches/slicerCache1.xml", &unlisted),
                ("/xl/slicerCaches/slicerCache2.xml", &unlisted),
                ("/xl/timelineCaches/timelineCache1.xml", &unlisted),
                (&chart, &|xml| {
                    xml.replace("[Workbook", "[Other")
                        .replace("PivotTable1</c:name>", "Another</c:name>")
                }),
                (CACHE, &requoted),
            ],
        );
        let after = file.remove("/Sheet2/pivottable[1]").unwrap();
        assert_eq!(parts(&after, "/pivotTables/").len(), 0);
        assert_eq!(parts(&after, "/pivotCache/").len(), 2, "{quote}");
    }
}

#[test]
fn a_chart_names_its_pivot_with_the_workbook_in_the_quotes() {
    let file = fixture("microsoft-office/excel/excel-pivot-controls.xlsx");
    let unlisted = |xml: String| xml.replace("name=\"PivotTable1\"", "name=\"Another\"");
    let chart = parts(&file, "/charts/chart")
        .into_iter()
        .find(|name| part(&file, name).contains("pivotSource"))
        .unwrap();
    for (source, used) in [
        ("[b.xlsx]Sheet2!PivotTable1", true),
        ("'[b.xlsx]Sheet2'!PivotTable1", true),
        ("&#39;[b.xlsx]Sheet2&#x27;!PivotTable1", true),
        ("[b.xlsx]'Sheet2'!PivotTable1", true),
        ("'[b.xlsx]Sheet3'!PivotTable1", false),
        ("'[b.xlsx]Sheet2'!Another", false),
    ] {
        let file = edited(
            &file,
            &[
                ("/xl/slicerCaches/slicerCache1.xml", &unlisted),
                ("/xl/slicerCaches/slicerCache2.xml", &unlisted),
                ("/xl/timelineCaches/timelineCache1.xml", &unlisted),
                (&chart, &|xml| {
                    let start = xml.find("<c:pivotSource>").unwrap();
                    let start = start + xml[start..].find("<c:name>").unwrap() + "<c:name>".len();
                    let end = start + xml[start..].find("</c:name>").unwrap();
                    format!("{}{source}{}", &xml[..start], &xml[end..])
                }),
            ],
        );
        match file.remove("/Sheet2/pivottable[1]") {
            Ok(_) => assert!(!used, "{source}"),
            Err(error) => {
                assert!(used, "{source}: {error}");
                assert!(error.message().contains("pivot chart"), "{error}");
            },
        }
    }
}

#[test]
fn linked_controls_must_be_removed_first() {
    let file = fixture("microsoft-office/excel/excel-pivot-controls.xlsx");
    let error = file.remove("/Sheet2/pivottable[1]").err().unwrap();
    assert!(
        error.message().contains("slicer") || error.message().contains("timeline"),
        "{error}"
    );
}
