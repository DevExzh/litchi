//! Edits crossing ODF worksheet wrapper boundaries.

use super::{File, FileFormat, Must, layout_file, part, prop, workbook};
use litchi_ops::{
    BatchItem, BatchMode, Code, Key, NewNode, Placement, Props,
    batch::{Options, Unsupported},
    props,
};

fn set(path: &'static str, key: &'static str, value: &'static str) -> BatchItem<'static> {
    let mut item = BatchItem::new("set");
    item.path = Some(path.into());
    item.props = Some(Props::new().with(Key::wire(key), value));
    item
}

#[test]
fn adjacent_lines_extend_and_join_only_their_own_group() {
    for order in [[3, 4, 5, 6], [6, 5, 4, 3], [4, 6, 3, 5]] {
        let mut file = workbook()
            .set("/Sheet1", props! {Key::wire("rowGroups")=>"9:9,10:10"})
            .must();
        for n in order {
            file = file
                .set(
                    format!("/Sheet1/row[{n}]").as_str(),
                    props! {Key::wire("outline")=>1},
                )
                .must();
        }
        assert_eq!(
            prop(&file, "/Sheet1", "rowGroups").as_deref(),
            Some("3:6,9:9,10:10")
        );
        for path in ["/Sheet1/row[4]", "/Sheet1/row[7]"] {
            let changed = file.set(path, props! {Key::wire("collapsed")=>true}).must();
            assert_eq!(
                prop(&changed, "/Sheet1", "rowGroups").as_deref(),
                Some("3:6!,9:9,10:10")
            );
            assert_eq!(prop(&changed, "/Sheet1/row[7]", "outlineLevel"), None);
            assert_eq!(
                prop(&changed, "/Sheet1/row[7]", "collapsed").as_deref(),
                Some("true")
            );
            assert_eq!(
                changed.to_bytes().must(),
                changed
                    .set(path, props! {Key::wire("collapsed")=>true})
                    .must()
                    .to_bytes()
                    .must()
            );
        }
    }
    let mut file = workbook();
    for (column, n) in [("B", 1), ("E", 2), ("C", 2), ("D", 2), ("F", 1)] {
        file = file
            .set(
                format!("/Sheet1/col[{column}]").as_str(),
                props! {Key::wire("outline")=>n},
            )
            .must();
    }
    assert_eq!(
        prop(&file, "/Sheet1", "colGroups").as_deref(),
        Some("B:F,C:E")
    );
    let file = file
        .set("/Sheet1/col[G]", props! {Key::wire("collapsed")=>true})
        .must();
    assert_eq!(
        prop(&file, "/Sheet1", "colGroups").as_deref(),
        Some("B:F!,C:E")
    );
}

#[test]
fn titles_before_values_and_formulas_in_one_batch() {
    let file = litchi_ops::create(FileFormat::Ods).must();
    let items = [
        set("/Sheet1", "printTitleRows", "1:1"),
        set("/Sheet1/A1", "value", "h"),
        set("/Sheet1/A2", "value", "5"),
        set("/Sheet1/row[2]", "outline", "1"),
        set("/Sheet1/B2", "value", "6"),
        set("/Sheet1/B8", "formula", "A2+1"),
    ];
    for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
        let commit = file.batch(items.clone(), mode).must();
        let after = commit.file();
        assert_eq!(
            prop(after, "/Sheet1", "printTitleRows").as_deref(),
            Some("1:1")
        );
        assert_eq!(prop(after, "/Sheet1", "rowGroups").as_deref(), Some("2:2"));
        assert_eq!(prop(after, "/Sheet1/A1", "value").as_deref(), Some("h"));
        assert!(prop(after, "/Sheet1/B8", "formula").is_some());
        assert_eq!(prop(after, "/Sheet1/B2", "value").as_deref(), Some("6"));
        assert_eq!(
            commit
                .patch()
                .inverse()
                .apply(after)
                .must()
                .to_bytes()
                .must(),
            file.to_bytes().must()
        );
    }
}

#[test]
fn equal_cells_compact_across_groups_without_losing_wrappers() {
    let original = layout_file(
        "",
        concat!(
            "<table:table-header-rows><table:table-row><table:table-cell/></table:table-row></table:table-header-rows>",
            "<!--keep--><table:table-row-group><table:table-rows>",
            r#"<table:table-row table:number-rows-repeated="3" table:visibility="collapse"><table:table-cell/></table:table-row>"#,
            "</table:table-rows></table:table-row-group>"
        ),
    );
    let file = original
        .set("/Data/A1:A5", props! {Key::wire("value")=>"same"})
        .must();
    assert_eq!(prop(&file, "/Data", "rowGroups").as_deref(), Some("2:4"));
    assert_eq!(
        prop(&file, "/Data/row[4]", "hidden").as_deref(),
        Some("true")
    );
    assert_eq!(prop(&file, "/Data/row[5]", "hidden"), None);
    assert!(part(&file, "content.xml").contains("<!--keep-->"));
    let file = file
        .add(
            "/Data",
            NewNode::wire("cell")
                .prop(Key::wire("ref"), "B3")
                .prop(Key::wire("value"), "x"),
        )
        .must()
        .file;
    let file = file.remove("/Data/B3").must();
    assert_eq!(prop(&file, "/Data/B3", "value"), None);
    let row = NewNode::wire("row").at(Placement::Position(litchi_core::Position::new(2)));
    let file = file.add("/Data", row).must().file;
    assert_eq!(prop(&file, "/Data", "rowGroups").as_deref(), Some("2:5"));
    assert_eq!(prop(&file, "/Data/A3", "value"), None);
    let file = file.remove("/Data/row[3]").must();
    assert_eq!(prop(&file, "/Data", "rowGroups").as_deref(), Some("2:4"));
    assert_eq!(prop(&file, "/Data/A3", "value").as_deref(), Some("same"));
}

fn flat() -> File {
    let xml = r#"<?xml version="1.0" encoding="UTF-8"?>
<office:document xmlns:office="urn:oasis:names:tc:opendocument:xmlns:office:1.0"
 xmlns:table="urn:oasis:names:tc:opendocument:xmlns:table:1.0"
 xmlns:text="urn:oasis:names:tc:opendocument:xmlns:text:1.0"
 office:mimetype="application/vnd.oasis.opendocument.spreadsheet" office:version="1.3">
 <office:body><office:spreadsheet>
  <table:table table:name="Data">
   <table:table-column/>
   <table:table-column/>
   <text:soft-page-break/>
   <table:table-row table:number-rows-repeated="3">
    <table:table-cell office:value-type="string">
     <text:p> a b </text:p>
    </table:table-cell>
   </table:table-row>
  </table:table>
 </office:spreadsheet></office:body>
</office:document>"#;
    litchi_ops::open_bytes(xml.as_bytes().to_vec()).must()
}

#[test]
fn indentation_and_first_soft_break_survive_title_edits() {
    let file = flat()
        .set(
            "/Data",
            props! {Key::wire("printTitleRows")=>"1:2",Key::wire("colGroups")=>"A:B"},
        )
        .must();
    let xml = String::from_utf8(file.to_bytes().must()).unwrap();
    assert!(xml.contains("<table:table-header-rows><text:soft-page-break/>"));
    assert!(xml.contains("<text:p> a b </text:p>"));
    let changed = file
        .set("/Data/B3", props! {Key::wire("value")=>"test"})
        .must();
    assert_eq!(
        prop(&changed, "/Data", "printTitleRows").as_deref(),
        Some("1:2")
    );
}

#[test]
fn clear_filter_and_fix_automatic_size() {
    let file = workbook()
        .set("/Sheet1", props! {Key::wire("autoFilter")=>"A1:D5"})
        .must();
    for clear in ["none", "", "false"] {
        let cleared = file
            .set("/Sheet1", props! {Key::wire("autoFilter")=>clear})
            .must();
        assert_eq!(prop(&cleared, "/Sheet1", "autoFilter"), None);
    }
    for (path, key) in [("/Sheet1/col[A]", "width"), ("/Sheet1/row[2]", "height")] {
        for props in [
            props! {Key::wire(key)=>"72pt",Key::wire("autofit")=>true},
            props! {Key::wire("autofit")=>true,Key::wire(key)=>"72pt"},
        ] {
            let sized = file.set(path, props).must();
            let fixed = sized.set(path, props! {Key::wire(key)=>"72pt"}).must();
            assert_eq!(prop(&fixed, path, "autofit").as_deref(), Some("false"));
            assert_eq!(
                fixed.to_bytes().must(),
                fixed
                    .set(path, props! {Key::wire(key)=>"72pt"})
                    .must()
                    .to_bytes()
                    .must()
            );
        }
    }
}

#[test]
fn warning_skips_only_unrepresentable_keys() {
    let file = workbook();
    let path = "/Sheet1/row[7]";
    let mut item = set(path, "CoLLapsed", "true");
    item.props
        .as_mut()
        .unwrap()
        .push(Key::wire("height"), "18pt");
    let options = Options::new().unsupported(Unsupported::Warn);
    let error = file.apply(&item).unwrap_err();
    assert_eq!(error.code(), Code::UnsupportedProperty);
    assert_eq!(error.property_wire(), Some("CoLLapsed"));
    let single = file.apply_with(&item, &options).must();
    assert_eq!(
        single.value().warnings[0].property_wire(),
        Some("CoLLapsed")
    );
    for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
        let commit = file.batch_with([item.clone()], &options.mode(mode)).must();
        assert_eq!(prop(commit.file(), path, "height").as_deref(), Some("18pt"));
    }
    let error = file
        .apply_with(set("/Sheet1", "rowGroups", "2:5,4:8"), &options)
        .unwrap_err();
    assert_eq!(error.code(), Code::InvalidValue);
    assert_eq!(error.property_wire(), Some("rowGroups"));
}

#[test]
fn a_disjoint_title_does_not_hide_an_outline_from_the_dump() {
    let input = layout_file(
        "",
        concat!(
            "<table:table-header-rows><table:table-row><table:table-cell/></table:table-row></table:table-header-rows>",
            "<table:table-row><table:table-cell/></table:table-row>",
            "<table:table-row-group><table:table-header-rows><table:table-row><table:table-cell/></table:table-row></table:table-header-rows></table:table-row-group>"
        ),
    );
    let dump = input.dump().must();
    assert_eq!(dump.warnings().len(), 1);
    let replay = litchi_ops::create(FileFormat::Ods)
        .must()
        .batch(dump.items(), BatchMode::Atomic)
        .must();
    assert_eq!(
        prop(replay.file(), "/Data", "rowGroups").as_deref(),
        Some("3:3")
    );
}

#[test]
fn another_sheet_can_own_the_expected_anonymous_filter_name() {
    let source=part(&workbook(),"content.xml").replace("</office:spreadsheet>",concat!(
        r#"<table:table table:name="Other"><table:table-column/><table:table-row><table:table-cell/></table:table-row></table:table>"#,
        r#"<table:database-ranges><table:database-range table:name="__Anonymous_Sheet_DB__0" table:target-range-address="Other.A1:Other.B2" table:display-filter-buttons="true"/></table:database-ranges>"#,
        "</office:spreadsheet>"
    ));
    let book = litchi_ods::Builder::new()
        .content_xml(source)
        .build()
        .unwrap();
    let updated = litchi_ops::open_bytes(book.as_bytes().to_vec())
        .must()
        .set("/Sheet1", props! {Key::wire("autoFilter")=>"A1:C3"})
        .must();
    assert_eq!(
        prop(&updated, "/Other", "autoFilter").as_deref(),
        Some("A1:B2")
    );
    assert_eq!(
        prop(&updated, "/Sheet1", "autoFilter").as_deref(),
        Some("A1:C3")
    );
    assert_eq!(
        part(&updated, "content.xml")
            .matches("__Anonymous_Sheet_DB__0")
            .count(),
        1
    );
}

#[test]
fn column_wrappers_do_not_prevent_row_insertion_or_removal() {
    for key in ["colGroups", "printTitleCols"] {
        let file = workbook()
            .set("/Sheet1", props! {Key::wire(key)=>"A:B"})
            .must();
        let added = file
            .add("/Sheet1", NewNode::wire("row").at(Placement::Start))
            .must()
            .file;
        assert_eq!(prop(&added, "/Sheet1/A2", "value").as_deref(), Some("1"));
        let restored = added.remove("/Sheet1/row[1]").must();
        assert_eq!(prop(&restored, "/Sheet1/A1", "value").as_deref(), Some("1"));
        assert_eq!(prop(&restored, "/Sheet1", key).as_deref(), Some("A:B"));
    }
}

#[test]
fn setting_the_displayed_fixed_width_again_preserves_the_original_measurement() {
    let path = "/Sheet1/col[A]";
    let file = workbook()
        .set(path, props! {Key::wire("width")=>"2cm"})
        .must();
    let width = serde_json::to_value(file.get(path).must().view()).unwrap();
    let again = file
        .set(
            path,
            props! {Key::wire("width")=>width["format"]["width"].as_str().unwrap()},
        )
        .must();
    assert_eq!(file.to_bytes().must(), again.to_bytes().must());
}

#[test]
fn indented_cell_siblings_keep_their_source_paragraphs() {
    let source = String::from_utf8(flat().to_bytes().must())
        .unwrap()
        .replace(
            r#"<table:table-row table:number-rows-repeated="3">"#,
            "<table:table-row-group><table:table-row>",
        )
        .replace(
            "</table:table-row>",
            "</table:table-row></table:table-row-group>",
        );
    let sibling = source
        .split_once("<table:table-cell ")
        .unwrap()
        .1
        .split_once("</table:table-cell>")
        .unwrap()
        .0;
    let file = litchi_ops::open_bytes(source.as_bytes().to_vec()).must();
    let updated = file
        .set("/Data/B1", props! {Key::wire("value")=>"new"})
        .must();
    let xml = String::from_utf8(updated.to_bytes().must()).unwrap();
    assert!(xml.contains(sibling));
    assert!(!xml.contains("xml:space"));
    assert_eq!(prop(&updated, "/Data/B1", "value").as_deref(), Some("new"));
    updated.add("/Data", NewNode::wire("row")).must();
}

#[test]
fn nested_subtotals_choose_the_innermost_ending_group() {
    for (key, original, summary, level, expected) in [
        ("rowGroups", "3:7,4:5", "row[6]", Some("1"), "3:7,4:5!"),
        ("rowGroups", "3:5,4:5", "row[6]", None, "3:5,4:5!"),
        (
            "rowGroups",
            "3:9,4:7,5:6",
            "row[7]",
            Some("2"),
            "3:9,4:7,5:6!",
        ),
        (
            "rowGroups",
            "3:9,4:7,5:6",
            "row[8]",
            Some("1"),
            "3:9,4:7!,5:6",
        ),
        ("rowGroups", "3:7,4:7,5:7", "row[8]", None, "3:7,4:7,5:7!"),
        (
            "colGroups",
            "C:I,D:G,E:G",
            "col[H]",
            Some("1"),
            "C:I,D:G,E:G!",
        ),
        ("colGroups", "C:G,D:G,E:F", "col[H]", None, "C:G,D:G!,E:F"),
    ] {
        let file = workbook()
            .set("/Sheet1", props! {Key::wire(key)=>original})
            .must();
        let path = format!("/Sheet1/{summary}");
        let changed = file
            .set(path.as_str(), props! {Key::wire("collapsed")=>true})
            .must();
        assert_eq!(prop(&changed, "/Sheet1", key).as_deref(), Some(expected));
        assert_eq!(prop(&changed, &path, "outlineLevel").as_deref(), level);
        assert_eq!(prop(&changed, &path, "collapsed").as_deref(), Some("true"));
        let reset = changed
            .set(path.as_str(), props! {Key::wire("collapsed")=>false})
            .must();
        assert_eq!(prop(&reset, "/Sheet1", key).as_deref(), Some(original));
    }
}

#[test]
fn clearing_plain_lines_is_a_noop_and_joining_keeps_the_right_summary() {
    let file = workbook();
    for props in [
        props! {Key::wire("outline")=>0,Key::wire("collapsed")=>false},
        props! {Key::wire("collapsed")=>false,Key::wire("outline")=>0},
    ] {
        assert_eq!(
            file.set("/Sheet1/row[2]", props).must().to_bytes().must(),
            file.to_bytes().must()
        );
    }
    for (groups, expected) in [("3:6!,8:9", "3:9"), ("3:6,8:9!", "3:9!")] {
        let joined = file
            .set("/Sheet1", props! {Key::wire("rowGroups")=>groups})
            .must()
            .set("/Sheet1/row[7]", props! {Key::wire("outline")=>1})
            .must();
        assert_eq!(
            prop(&joined, "/Sheet1", "rowGroups").as_deref(),
            Some(expected)
        );
    }
}

#[test]
fn splitting_indented_repetitions_keeps_sibling_paragraphs() {
    let cells = r#"<table:table-cell office:value-type="string"><text:p>a</text:p></table:table-cell>
   <table:table-cell office:value-type="string" table:number-columns-repeated="3">
    <text:p>q</text:p>
    <text:p>next</text:p>
   </table:table-cell>"#;
    let cells = cells.replace(">a<", ">café\r\nb<");
    let rows = format!(
        "<table:table-row>{cells}</table:table-row>\n<table:table-row table:number-rows-repeated=\"3\">{cells}</table:table-row>"
    );
    for content in [
        rows.clone(),
        format!("<table:table-row-group>{rows}</table:table-row-group>"),
    ] {
        let xml = format!(
            r#"<office:document xmlns:office="urn:oasis:names:tc:opendocument:xmlns:office:1.0"
 xmlns:table="urn:oasis:names:tc:opendocument:xmlns:table:1.0"
 xmlns:text="urn:oasis:names:tc:opendocument:xmlns:text:1.0"
 office:mimetype="application/vnd.oasis.opendocument.spreadsheet" office:version="1.3">
 <office:body><office:spreadsheet><table:table table:name="Data">
  <table:table-column table:number-columns-repeated="4"/>
  {content}
 </table:table></office:spreadsheet></office:body>
</office:document>"#
        );
        let file = litchi_ops::open_bytes(xml.into_bytes()).must();
        for row in [1, 3] {
            let path = format!("/Data/C{row}");
            let changed = file
                .set(path.as_str(), props! {Key::wire("value")=>"X"})
                .must();
            let changed = super::reopen(&changed, true);
            assert_eq!(prop(&changed, &path, "value").as_deref(), Some("X"));
            assert_eq!(
                prop(&changed, &format!("/Data/A{row}"), "value").as_deref(),
                Some("café\nb")
            );
            for col in ["B", "D"] {
                assert_eq!(
                    prop(&changed, &format!("/Data/{col}{row}"), "value").as_deref(),
                    Some("q\nnext")
                );
            }
            assert_eq!(
                prop(&changed, "/Data/C2", "value").as_deref(),
                Some("q\nnext")
            );
        }
    }
}

#[test]
fn filter_follows_renamed_and_moved_sheet() {
    let file = workbook()
        .set("/Sheet1", props! {Key::wire("autoFilter")=>"A1:B4"})
        .must()
        .add("/", NewNode::wire("sheet"))
        .must()
        .file;
    let commit = file
        .edit(|tx| {
            tx.set(
                "/Sheet1",
                props! { Key::wire("NaMe")=>"Sue's Data", Key::wire("printTitleRows")=>"1:1" },
            )?;
            tx.move_to("/sheet[1]", Placement::End)?;
            tx.add("/Sheet2", NewNode::wire("row").at(Placement::Start))?;
            Ok(())
        })
        .must();
    let moved = super::reopen(commit.file(), false);
    assert_eq!(
        prop(&moved, "/sheet[2]", "autoFilter").as_deref(),
        Some("A1:B4")
    );
    assert_eq!(
        prop(&moved, "/sheet[2]", "printTitleRows").as_deref(),
        Some("1:1")
    );
    assert_eq!(prop(&moved, "/Sheet2", "autoFilter"), None);
    let removed = moved.remove("/sheet[2]").must();
    assert!(!part(&removed, "content.xml").contains("target-range-address"));
    assert_eq!(
        commit
            .patch()
            .inverse()
            .apply(commit.file())
            .must()
            .to_bytes()
            .must(),
        file.to_bytes().must()
    );
}

#[test]
fn named_database_and_relative_fields_follow_logical_columns() {
    let xml = r#"<office:document-content xmlns:office="urn:oasis:names:tc:opendocument:xmlns:office:1.0" xmlns:table="urn:oasis:names:tc:opendocument:xmlns:table:1.0" office:version="1.3"><office:body><office:spreadsheet>
<table:table table:name="Data" table:print-ranges="Data.B2:Data.D6"><table:table-column table:number-columns-repeated="4"/><table:table-row table:number-rows-repeated="2"/><table:table-row table:visibility="filter"/><table:table-row table:visibility="collapse"/><table:table-row table:number-rows-repeated="2"/></table:table>
<table:table table:name="Summary"><table:table-row><table:table-cell table:formula="of:=SUM(Database)+[Data.$C$4]+Data!$C$4+LEN(&quot;Data!C4&quot;)"/></table:table-row></table:table>
<table:named-expressions><table:named-range table:name="Total" table:base-cell-address="$Data.$A$1" table:cell-range-address="$Data.$B$2:.$D$6"/></table:named-expressions>
<table:database-ranges><table:database-range table:name="Database" table:target-range-address="Data.B2:Data.D6" table:display-filter-buttons="true"><table:filter><table:filter-condition table:field-number="1" table:operator="=" table:value="val"/></table:filter><table:sort><table:sort-by table:field-number="2" table:order="descending"/></table:sort><table:subtotal-rules><table:subtotal-rule table:group-by-field-number="1"><table:subtotal-field table:field-number="2" table:function="sum"/></table:subtotal-rule></table:subtotal-rules></table:database-range></table:database-ranges>
</office:spreadsheet></office:body></office:document-content>"#;
    let input = litchi_ods::Builder::new()
        .content_xml(xml.replace('\n', ""))
        .build()
        .unwrap();
    let file = litchi_ops::open_bytes(input.as_bytes().to_vec()).must();
    let change = file
        .add(
            "/Data",
            NewNode::wire("col").at(Placement::Position(litchi_core::Position::new(2))),
        )
        .must()
        .file;
    let changed = part(&change, "content.xml");
    for expected in [
        "Data.B2:Data.E6",
        "$Data.$B$2:.$E$6",
        r#"SUM(Database)+[Data.$D$4]+Data!$D$4+LEN(&quot;Data!C4&quot;)"#,
        r#"filter-condition table:field-number="2""#,
        r#"sort-by table:field-number="3""#,
        r#"subtotal-rule table:group-by-field-number="2""#,
        r#"subtotal-field table:field-number="3""#,
    ] {
        assert!(
            changed.contains(expected),
            "{expected} missing in {changed}"
        );
    }
    let before = part(&change.remove("/Data/row[1]").must(), "content.xml");
    assert!(before.contains("Data.B1:Data.E5"));
    assert!(before.contains("$Data.$B$1:.$E$5"));
    let removed = part(&change.remove("/Data/row[2]").must(), "content.xml");
    assert!(
        removed.contains(r#"table:name="Database" table:target-range-address="Data.B2:Data.E5""#)
    );
    assert!(!removed.contains("display-filter-buttons"));
    assert!(!removed.contains("filter-condition"));
    assert!(!removed.contains(r#"visibility="filter""#));
    assert!(removed.contains(r#"visibility="collapse""#));
}

#[test]
fn copying_a_filtered_sheet_has_an_independent_database_name() {
    let file = workbook()
        .set("/Sheet1", props! {Key::wire("autoFilter")=>"A1:B3"})
        .must();
    let mut item = BatchItem::new("add");
    item.parent = Some("/".into());
    item.from = Some("/Sheet1".into());
    let copied = file.apply(&item).must();
    let copied = copied.file();
    assert_eq!(
        prop(copied, "/Sheet2", "autoFilter").as_deref(),
        Some("A1:B3")
    );
    let changed = copied.remove("/Sheet2/row[2]").must();
    assert_eq!(
        prop(&changed, "/Sheet1", "autoFilter").as_deref(),
        Some("A1:B3")
    );
    assert_eq!(
        prop(&changed, "/Sheet2", "autoFilter").as_deref(),
        Some("A1:B2")
    );
}

#[test]
fn inserting_before_a_validation_moves_the_binding_and_its_base() {
    let file = workbook()
        .add(
            "/Sheet1/B2:B3",
            NewNode::wire("dataValidation")
                .prop(Key::wire("type"), "whole")
                .prop(Key::wire("operator"), "between")
                .prop(Key::wire("formula1"), "1")
                .prop(Key::wire("formula2"), "10"),
        )
        .must()
        .file
        .set("/Sheet1", props! {Key::wire("autoFilter")=>"A1:C3"})
        .must();
    let after = file
        .add("/Sheet1", NewNode::wire("row").at(Placement::Start))
        .must()
        .file;
    assert_eq!(
        prop(&after, "/Sheet1/dataValidation[1]", "ref").as_deref(),
        Some("B3:B4")
    );
    assert!(part(&after, "content.xml").contains("table:base-cell-address=\"Sheet1.B3\""));
}

#[test]
fn unsupported_filter_rename_skips_only_the_spelled_key() {
    let file = layout_file(r#" table:future="keep""#, "<table:table-row/>")
        .set("/Data", props! {Key::wire("autoFilter")=>"A1:B3"})
        .must();
    for assignments in [
        [("NaMe", "After"), ("tabColor", "#11AA44")],
        [("tabColor", "#11AA44"), ("NaMe", "After")],
    ] {
        let mut item = BatchItem::new("set");
        item.path = Some("/Data".into());
        item.props = Some(Props::from_wire(assignments));
        let options = Options::new().unsupported(Unsupported::Warn);
        let single = file.apply_with(&item, &options).must();
        assert_eq!(single.value().warnings[0].property_wire(), Some("NaMe"));
        for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
            let commit = file.batch_with([&item], &options.mode(mode)).must();
            assert_eq!(
                prop(commit.file(), "/Data", "tabColor").as_deref(),
                Some("#11AA44")
            );
            assert!(part(commit.file(), "content.xml").contains(r#"table:future="keep""#));
        }
    }
}
