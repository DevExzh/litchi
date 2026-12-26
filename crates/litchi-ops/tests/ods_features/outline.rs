use super::{FileFormat, Must, layout_file, part, prop, reopen};
use litchi_ops::{BatchMode, Key, props};

#[test]
fn nested_groups_split_repeats_and_titles_and_replay_after_cells() {
    let rows = concat!(
        r#"<table:table-row table:number-rows-repeated="5"><table:table-cell office:value-type="string"><text:p>Title</text:p></table:table-cell></table:table-row>"#,
        r#"<!--keep--><table:table-row table:number-rows-repeated="1048571"><table:table-cell/></table:table-row>"#
    );
    let file = layout_file("", rows);
    let before = file.to_bytes().must();
    let props = props! {
        Key::wire("printTitleRows") => "$1:$3",
        Key::wire("printTitleCols") => "A:C",
        Key::wire("rowGroups") => "2:6,3:4!",
        Key::wire("colGroups") => "B:E,C:C!"
    };
    let commit = file.edit(|edit| edit.set("/Data", props.clone())).must();
    let edited = reopen(commit.file(), true);
    assert_eq!(
        commit
            .patch()
            .inverse()
            .apply(commit.file())
            .must()
            .to_bytes()
            .must(),
        before
    );
    assert_eq!(
        edited.set("/Data", props).must().to_bytes().must(),
        edited.to_bytes().must()
    );
    assert!(part(&edited, "content.xml").contains("<!--keep-->"));
    let dump = edited.dump().must();
    let copy = litchi_ops::create(FileFormat::Ods)
        .must()
        .batch(dump.items(), BatchMode::Atomic)
        .must()
        .into_file();
    for book in [&edited, &copy] {
        assert_eq!(
            prop(book, "/Data", "printTitleRows").as_deref(),
            Some("1:3")
        );
        assert_eq!(
            prop(book, "/Data", "printTitleCols").as_deref(),
            Some("A:C")
        );
        for path in ["/Data/row[3]", "/Data/col[C]"] {
            assert_eq!(prop(book, path, "outlineLevel").as_deref(), Some("2"));
            assert_eq!(prop(book, path, "collapsed").as_deref(), Some("true"));
        }
        assert_eq!(
            prop(book, "/Data/row[6]", "outlineLevel").as_deref(),
            Some("1")
        );
        assert_eq!(prop(book, "/Data/row[7]", "outlineLevel"), None);
        assert_eq!(
            prop(book, "/Data/col[D]", "collapsed").as_deref(),
            Some("true")
        );
    }
    for row in 1..=5 {
        let path = format!("/Data/A{row}");
        assert_eq!(prop(&copy, &path, "value"), prop(&file, &path, "value"));
    }
    assert_eq!(copy.dump().must().items(), dump.items());
}

#[test]
fn local_groups_preserve_spans_siblings_and_original_state() {
    let rows = r#"<table:table-row-group table:display="false"><table:table-row table:number-rows-repeated="6"><table:table-cell table:number-columns-spanned="2"/><table:covered-table-cell/></table:table-row></table:table-row-group>"#;
    let file = layout_file("", rows);
    let path = "/Data/row[3]";
    assert!(file.set(path, props! {Key::wire("outline") => 8}).is_err());
    for props in [
        props! { Key::wire("outline")=>2,Key::wire("collapsed")=>true },
        props! { Key::wire("collapsed")=>true,Key::wire("outlineLevel")=>2 },
    ] {
        let edited = file.set(path, props.clone()).must();
        assert_eq!(prop(&edited, path, "outlineLevel").as_deref(), Some("2"));
        assert_eq!(prop(&edited, path, "collapsed").as_deref(), Some("true"));
        assert_eq!(
            edited.to_bytes().must(),
            edited.set(path, props).must().to_bytes().must()
        );
        let cleared = edited.set(path, props! {Key::wire("outline")=>0}).must();
        assert_eq!(prop(&cleared, path, "outlineLevel"), None);
        for other in ["/Data/row[2]", "/Data/row[4]"] {
            assert_eq!(prop(&cleared, other, "collapsed").as_deref(), Some("true"));
        }
        assert_eq!(cleared.query("mergeCell").must().count(), 6);
    }
    for props in [
        props! { Key::wire("group")=>2,Key::wire("outline")=>1 },
        props! { Key::wire("outline")=>0,Key::wire("collapsed")=>true },
    ] {
        assert!(file.set(path, props).is_err());
    }
}

#[test]
fn independent_axes_and_empty_sheet_padding() {
    let file = litchi_ops::create(FileFormat::Ods).must();
    let sheet = "/sheet[1]";
    let file = file
        .set(
            sheet,
            props! {
                Key::wire("printTitleRows") => "2:4",
                Key::wire("printTitleCols") => "$B:$E"
            },
        )
        .must()
        .set(
            "/Sheet1/col[D]",
            props! {
                Key::wire("outline") => 1,
                Key::wire("hidden") => true,
                Key::wire("width") => "2cm",
            },
        )
        .must();
    assert_eq!(
        prop(&file, "/Sheet1/col[D]", "hidden").as_deref(),
        Some("true")
    );
    assert_eq!(prop(&file, "/Sheet1/col[C]", "hidden"), None);
    assert_eq!(prop(&file, "/Sheet1/col[E]", "width"), None);
    assert_eq!(prop(&file, sheet, "printTitleCols").as_deref(), Some("B:E"));
    assert_eq!(prop(&file, sheet, "printTitleRows").as_deref(), Some("2:4"));
    for value in ["A:XFE", "A:A:B", "D:B", "1:2"] {
        assert!(
            file.set(sheet, props! {Key::wire("printTitleCols") => value})
                .is_err()
        );
    }
    let cleared = file
        .set(sheet, props! {Key::wire("printTitleRows") => "none"})
        .must();
    assert_eq!(prop(&cleared, sheet, "printTitleRows"), None);
    assert_eq!(
        prop(&cleared, sheet, "printTitleCols").as_deref(),
        Some("B:E")
    );
}

#[test]
fn auto_filter_sheet_and_child_agree_and_replay() {
    let file = super::workbook()
        .set("/Sheet1", props! { Key::wire("autoFilter") => "A1:D5" })
        .must();
    let sheet = "/Sheet1";
    assert_eq!(prop(&file, sheet, "autoFilter").as_deref(), Some("A1:D5"));
    assert_eq!(
        prop(&file, "/Sheet1/autofilter", "range").as_deref(),
        Some("A1:D5")
    );
    let again = file
        .set(sheet, props! {Key::wire("autoFilter")=>"$A$1:$D$5"})
        .must();
    assert_eq!(file.to_bytes().must(), again.to_bytes().must());
    let dump = file.dump().must();
    let copy = litchi_ops::create(FileFormat::Ods)
        .must()
        .batch(dump.items(), BatchMode::Atomic)
        .must()
        .into_file();
    assert_eq!(prop(&copy, sheet, "autoFilter").as_deref(), Some("A1:D5"));
    let cleared = copy
        .set(
            sheet,
            props! {Key::wire("autoFilter")=>litchi_ops::PropValue::Null},
        )
        .must();
    assert_eq!(prop(&cleared, sheet, "autoFilter"), None);
}

#[test]
fn flat_outline_and_filter_warnings_are_sheet_local() {
    let xml = concat!(
        r#"<office:document xmlns:office="urn:oasis:names:tc:opendocument:xmlns:office:1.0" "#,
        r#"xmlns:table="urn:oasis:names:tc:opendocument:xmlns:table:1.0" office:version="1.3" "#,
        r#"office:mimetype="application/vnd.oasis.opendocument.spreadsheet"><office:body><office:spreadsheet>"#,
        r#"<table:table table:name="Data"><table:table-column/><table:table-row><table:table-cell/></table:table-row></table:table>"#,
        r#"<table:table table:name="Other"><table:table-column/><table:table-row><table:table-cell/></table:table-row></table:table>"#,
        r#"<table:database-ranges><table:database-range table:name="First" table:target-range-address="Data.A1:Data.C3" table:display-filter-buttons="true"/>"#,
        r#"<table:database-range table:name="Second" table:target-range-address="Data.F1:Data.G3" table:display-filter-buttons="true"/>"#,
        r#"</table:database-ranges></office:spreadsheet></office:body></office:document>"#
    );
    let file = litchi_ops::open_bytes(xml.as_bytes().to_vec()).must();
    let updated = file
        .set(
            "/Other",
            props! {
                Key::wire("printTitleRows") => "1:2",
                Key::wire("rowGroups") => "2:7!",
                Key::wire("autoFilter") => "A1:A5"
            },
        )
        .must();
    assert_eq!(
        prop(&updated, "/Other/row[2]", "collapsed").as_deref(),
        Some("true")
    );
    assert_eq!(
        prop(&updated, "/Other", "autoFilter").as_deref(),
        Some("A1:A5")
    );
    assert_eq!(prop(&updated, "/Data", "autoFilter"), None);
    assert!(
        updated
            .set("/Data", props! {Key::wire("autoFilter")=>"A1:A5"})
            .is_err()
    );
    let dump = updated.dump().must();
    assert_eq!(dump.warnings().len(), 1);
    assert!(dump.warnings()[0].to_string().contains("auto-filter"));
}

#[test]
fn repetition_and_visibility_belong_to_the_original_run() {
    let path = "/Data/row[3]";
    let xml = r#"<table:table-row table:visibility="collapse" table:style-name="ro1" table:number-rows-repeated="8"><table:table-cell/></table:table-row>"#;
    let file = layout_file("", xml);
    let same = file
        .set(
            path,
            props! {
                Key::wire("height") => "18pt",
                Key::wire("hidden") => true,
                Key::wire("outline") => 0
            },
        )
        .must();
    assert_eq!(file.to_bytes().must(), same.to_bytes().must());
    let alias = layout_file(
        r#" xmlns:t="urn:oasis:names:tc:opendocument:xmlns:table:1.0""#,
        &xml.replace("table:number-rows", "t:number-rows"),
    );
    assert!(alias.set(path, props! {Key::wire("outline") => 1}).is_err());
}

#[test]
fn excel_print_titles_are_local_and_follow_each_axis() {
    let row = Key::wire("printTitleRows");
    let col = Key::wire("printTitleCols");
    let file = super::workbook()
        .add("/", super::NewNode::wire("sheet"))
        .must()
        .file;
    for settings in [
        props! {row.clone()=>"1:2", col.clone()=>"A:B"},
        props! {col.clone()=>"A:B", row.clone()=>"1:2"},
    ] {
        let both = file.set("/Sheet1", settings.clone()).must();
        let xml = part(&both, "content.xml");
        let first = xml.split_once("</table:table>").unwrap().0;
        assert!(first.contains(r#"table:name="Print_Titles""#));
        assert!(first.contains(r#"table:expression="of:=[Sheet1.$A:.$B]~[Sheet1.$1:.$2]""#));
        assert_eq!(xml.matches("Print_Titles").count(), 1);
        assert_eq!(
            both.to_bytes().must(),
            both.set("/Sheet1", settings).must().to_bytes().must()
        );
        let cols = both.set("/Sheet1", props! {row.clone()=>"none"}).must();
        assert!(part(&cols, "content.xml").contains(r#"table:expression="of:=[Sheet1.$A:.$B]""#));
        let none = cols.set("/Sheet1", props! {col.clone()=>"none"}).must();
        assert!(!part(&none, "content.xml").contains("Print_Titles"));
    }
}

#[test]
fn titles_from_excel_survive_a_change_to_the_other_axis() {
    let other = r#"<table:named-expression table:name="OtherName" table:expression="of:=2"/>"#;
    let names = format!(
        r#"<table:named-expressions>{other}<table:named-expression table:name="Print_Titles" table:expression="of:=[S.$B:.$C]~[S.$2:.$3]" table:base-cell-address="S.$A$1"/></table:named-expressions>"#
    );
    let file = super::structure::input(
        "",
        "",
        "<table:table-row><table:table-cell/></table:table-row>",
        &names,
        "",
    );
    assert_eq!(prop(&file, "/S", "printTitleCols").as_deref(), Some("B:C"));
    assert_eq!(prop(&file, "/S", "printTitleRows").as_deref(), Some("2:3"));
    let changed = file
        .set("/S", props! {Key::wire("printTitleRows")=>"1:1"})
        .must();
    let xml = part(&changed, "content.xml");
    assert!(xml.contains("of:=[S.$B:.$C]~[S.$1:.$1]"));
    assert!(xml.contains(other));
}

#[test]
fn a_local_print_range_can_be_replaced_without_moving_other_names() {
    let row = "<table:table-row><table:table-cell/></table:table-row>";
    let range =
        r#"<table:named-range table:name="Print_Titles" table:cell-range-address="$S.$2:.$3"/>"#;
    let names = format!("<table:named-expressions>{range}</table:named-expressions>");
    let file = super::structure::input("", "", &format!("{names}{row}"), "", &names);
    let file = file
        .set("/S", props! {Key::wire("printTitleCols")=>"A:B"})
        .must();
    let xml = part(&file, "content.xml");
    assert!(xml.contains(&names));
    assert_eq!(xml.matches("Print_Titles").count(), 2);
    assert!(
        xml.find("</table:table-row>").unwrap() < xml.find("of:=[S.$A:.$B]~[S.$2:.$3]").unwrap()
    );
}

#[test]
fn copying_and_removing_the_last_title_line_retarget_the_local_name() {
    let file = super::workbook()
        .set(
            "/Sheet1",
            props! {
                Key::wire("printTitleCols")=>"A:A", Key::wire("printTitleRows")=>"1:1"
            },
        )
        .must();
    let mut copy = litchi_ops::BatchItem::new("add");
    copy.parent = Some("/".into());
    copy.from = Some("/Sheet1".into());
    copy.props = Some(litchi_ops::Props::from_wire([("name", "Copy")]));
    let book = file.apply(copy).must().into_file();
    assert!(part(&book, "content.xml").contains("of:=[Copy.$A:.$A]~[Copy.$1:.$1]"));
    let one = book.remove("/Copy/row[1]").must();
    let xml = part(&one, "content.xml");
    assert!(xml.contains("of:=[Sheet1.$A:.$A]~[Sheet1.$1:.$1]"));
    assert!(xml.contains(r#"table:expression="of:=[Copy.$A:.$A]""#));
    let none = one.remove("/Copy/col[A]").must();
    assert_eq!(
        part(&none, "content.xml").matches("Print_Titles").count(),
        1
    );
}

#[test]
fn excel_saves_single_axis_titles_as_a_full_grid_range() {
    for (address, key, expected) in [
        ("S.$A$1:S.$XFD$2", "printTitleRows", "1:2"),
        ("S.$B$1:S.$B$1048576", "printTitleCols", "B:B"),
    ] {
        let names = format!(
            r#"<table:named-expressions><table:named-range table:name="Print_Titles" table:cell-range-address="{address}" table:base-cell-address="S.$A$1"/></table:named-expressions>"#
        );
        let file = super::structure::input(
            "",
            "",
            "<table:table-row><table:table-cell/></table:table-row>",
            &names,
            "",
        );
        assert_eq!(prop(&file, "/S", key).as_deref(), Some(expected));
        assert_eq!(
            file.set("/S", props! {Key::wire(key)=>expected})
                .must()
                .to_bytes()
                .must(),
            file.to_bytes().must()
        );
    }
}

#[test]
fn calc_unqualified_print_titles_are_editable_without_normalizing_on_readback() {
    let names = r#"<table:named-expressions><table:named-expression table:name="Print_Titles" table:expression="[S.$B:.$C]~[S.$2:.$3]" table:base-cell-address="S.$A$1"/></table:named-expressions>"#;
    let rows = r#"<table:table-row/><table:table-header-rows><table:table-row table:number-rows-repeated="2"/></table:table-header-rows>"#;
    let book = super::structure::input("", "", rows, names, "");
    let again = book
        .set("/S", props! {Key::wire("printTitleRows")=>"2:3"})
        .must();
    assert_eq!(book.to_bytes().must(), again.to_bytes().must());
    let edited = book
        .set("/S", props! {Key::wire("printTitleRows")=>"1:2"})
        .must();
    assert!(part(&edited, "content.xml").contains("[S.$B:.$C]~[S.$1:.$2]"));
}

#[test]
fn moving_either_sheet_keeps_print_titles_local() {
    let file = super::workbook()
        .add("/", super::NewNode::wire("sheet"))
        .must()
        .file
        .set("/Sheet1", props! {Key::wire("printTitleRows")=>"1:2"})
        .must();
    for (path, pos) in [
        ("/Sheet1", litchi_ops::Placement::End),
        ("/Sheet2", litchi_ops::Placement::Start),
    ] {
        let moved = file.move_to(path, pos).must();
        assert_eq!(
            prop(&moved, "/sheet[2]", "printTitleRows").as_deref(),
            Some("1:2")
        );
        assert_eq!(prop(&moved, "/sheet[1]", "printTitleRows"), None);
        assert!(part(&moved, "content.xml").contains("[Sheet1.$1:.$2]"));
    }
}

#[test]
fn excel_single_title_range_can_move_copy_and_disappear() {
    for (address, copied, line) in [
        ("S.$A$2:S.$XFD$2", "Copy.$A$2:Copy.$XFD$2", "row[2]"),
        ("S.$B$1:S.$B$1048576", "Copy.$B$1:Copy.$B$1048576", "col[B]"),
    ] {
        let names = format!(
            r#"<table:named-expressions><table:named-range table:name="Print_Titles" table:cell-range-address="{address}" table:base-cell-address="S.$A$1"/></table:named-expressions>"#
        );
        let rows = r#"<table:table-row table:number-rows-repeated="4"><table:table-cell table:number-columns-repeated="4"/></table:table-row>"#;
        let file = super::structure::input("", "", rows, &names, "");
        let mut copy = litchi_ops::BatchItem::new("add");
        copy.parent = Some("/".into());
        copy.from = Some("/S".into());
        copy.props = Some(litchi_ops::Props::from_wire([("name", "Copy")]));
        let book = file.apply(copy).must().into_file();
        let xml = part(&book, "content.xml");
        assert!(xml.contains(copied) && xml.contains(address), "{xml}");
        let removed = book.remove(format!("/Copy/{line}").as_str()).must();
        let xml = part(&removed, "content.xml");
        assert_eq!(xml.matches("Print_Titles").count(), 1);
        assert!(xml.contains(address));
        assert!(
            !part(
                &file.remove(format!("/S/{line}").as_str()).must(),
                "content.xml"
            )
            .contains("Print_Titles")
        );
    }
}

#[test]
fn inserted_title_lines_share_the_header_boundaries() {
    let file = super::workbook()
        .set(
            "/Sheet1",
            props! {
                Key::wire("printTitleRows")=>"2:3",Key::wire("printTitleCols")=>"B:C"
            },
        )
        .must();
    let add = |kind: &'static str, index| {
        let mut item = litchi_ops::BatchItem::new("add");
        item.parent = Some("/Sheet1".into());
        item.kind = Some(kind.into());
        item.index = Some(index);
        item
    };
    for (items, key, want, reference) in [
        (
            vec![add("row", 1)],
            "printTitleRows",
            "2:4",
            "[Sheet1.$2:.$4]",
        ),
        (
            vec![add("col", 1)],
            "printTitleCols",
            "B:D",
            "[Sheet1.$B:.$D]",
        ),
        (
            vec![add("row", 1), add("row", 2)],
            "printTitleRows",
            "2:5",
            "[Sheet1.$2:.$5]",
        ),
    ] {
        let tx = file.batch(items, BatchMode::Atomic).must();
        let book = tx.file();
        assert_eq!(prop(book, "/Sheet1", key).as_deref(), Some(want));
        let xml = part(book, "content.xml");
        assert!(xml.contains(reference), "{xml}");
        assert_eq!(
            tx.patch().inverse().apply(book).must().to_bytes().must(),
            file.to_bytes().must()
        );
    }
}

#[test]
fn a_move_into_a_header_and_an_insert_after_a_blank_keep_the_name_in_sync() {
    let file = super::workbook()
        .set("/Sheet1", props! {Key::wire("printTitleRows")=>"2:3"})
        .must();
    let moved = file
        .move_to(
            "/Sheet1/row[1]",
            litchi_ops::Placement::Position(litchi_core::Position::new(1)),
        )
        .must();
    assert_eq!(
        prop(&moved, "/Sheet1", "printTitleRows").as_deref(),
        Some("1:3")
    );
    assert!(part(&moved, "content.xml").contains("[Sheet1.$1:.$3]"));
    let empty = litchi_ops::create(FileFormat::Ods)
        .must()
        .set("/Sheet1", props! {Key::wire("printTitleRows")=>"2:3"})
        .must();
    let book = empty
        .add(
            "/Sheet1",
            super::NewNode::wire("row").at(litchi_ops::Placement::Position(
                litchi_core::Position::new(1),
            )),
        )
        .must()
        .file;
    assert_eq!(
        prop(&book, "/Sheet1", "printTitleRows").as_deref(),
        Some("2:4")
    );
    assert!(part(&book, "content.xml").contains("[Sheet1.$2:.$4]"));
}

#[test]
fn replace_or_clear_unusable_local_print_titles() {
    let other = r#"<table:named-expression table:name="Keep" table:expression="of:=2"/>"#;
    for definition in [
        r#"expression="of:=[$S.#REF!]""#,
        r##"expression="#REF!""##,
        r#"expression="[$A:$B]~[#REF!]""#,
        r#"expression="of:=[S.$1:.$2]~[S.$4:.$5]""#,
        r#"expression="of:=OFFSET([.A1];0;0)""#,
        r#"expression="of:=[Other.$1:.$2]""#,
        r#"cell-range-address="S.$A$1:.$C$2""#,
    ] {
        let kind = if definition.starts_with("expression") {
            "expression"
        } else {
            "range"
        };
        let names = format!(
            r#"<table:named-expressions>{other}<table:named-{kind} table:name="Print_Titles" table:{definition}/></table:named-expressions>"#
        );
        let file = super::structure::input("", "", "<table:table-row/>", &names, "");
        for (key, input, reference) in [
            ("printTitleRows", "1:2", "[S.$1:.$2]"),
            ("printTitleCols", "A:B", "[S.$A:.$B]"),
            ("printTitleRows", "none", ""),
            ("printTitleCols", "none", ""),
        ] {
            let settings = props! {Key::wire(key)=>input};
            let tx = file.edit(|edit| edit.set("/S", settings.clone())).must();
            let book = tx.file();
            let xml = part(book, "content.xml");
            assert!(xml.contains(other) && !xml.contains(definition), "{xml}");
            assert_eq!(
                xml.matches("Print_Titles").count(),
                usize::from(input != "none")
            );
            assert!(xml.contains(reference));
            assert_eq!(
                book.to_bytes().must(),
                book.set("/S", settings).must().to_bytes().must()
            );
            assert_eq!(
                tx.patch().inverse().apply(book).must().to_bytes().must(),
                file.to_bytes().must()
            );
        }
    }
}

#[test]
fn name_only_print_titles_follow_the_original_lines() {
    use litchi_ops::{NewNode, Placement};
    let at = |i| Placement::Position(litchi_core::Position::new(i));
    let body = concat!(
        r#"<table:table-row table:number-rows-repeated="6"><table:table-cell/>"#,
        r#"<table:table-cell office:value-type="float" office:value="2"/>"#,
        r#"<table:table-cell table:number-columns-repeated="4"/></table:table-row>"#
    );
    for (kind, key, second, fifth, one, two, moved, shifted, top) in [
        (
            "row",
            "printTitleRows",
            "row[2]",
            "row[5]",
            "2:2",
            "2:3",
            "6:6",
            "3:4",
            "1:2",
        ),
        (
            "col",
            "printTitleCols",
            "col[B]",
            "col[E]",
            "B:B",
            "B:C",
            "F:F",
            "C:D",
            "A:B",
        ),
    ] {
        for range in [false, true] {
            let title = |label: &str| {
                let (a, b) = label.split_once(':').unwrap();
                let decl = if range {
                    let address = if kind == "row" {
                        format!("S.$A${a}:S.$XFD${b}")
                    } else {
                        format!("S.${a}$1:S.${b}$1048576")
                    };
                    format!(
                        r#"<table:named-range table:name="Print_Titles" table:cell-range-address="{address}" table:base-cell-address="S.$A$1"/>"#
                    )
                } else {
                    format!(
                        r#"<table:named-expression table:name="Print_Titles" table:expression="of:=[S.${a}:.${b}]" table:base-cell-address="S.$A$1"/>"#
                    )
                };
                let names = format!("<table:named-expressions>{decl}</table:named-expressions>");
                super::structure::input("", "", body, &names, "")
            };
            let check = |book: &super::File, want: &str| {
                assert_eq!(
                    prop(book, "/S", key).as_deref(),
                    Some(want),
                    "{}",
                    part(book, "content.xml")
                );
            };
            let single = title(one);
            let pair = title(two);
            let path = format!("/S/{second}");
            check(&single.move_to(path.as_str(), at(5)).must(), moved);
            check(&pair.move_to(path.as_str(), at(2)).must(), two);
            check(
                &pair.move_to(format!("/S/{fifth}").as_str(), at(1)).must(),
                shifted,
            );
            check(
                &pair.add("/S", NewNode::wire(kind).at(at(1))).must().file,
                shifted,
            );
            check(
                &title(top)
                    .add("/S", NewNode::wire(kind).at(at(0)))
                    .must()
                    .file,
                two,
            );
            check(&pair.remove(path.as_str()).must(), one);
            assert_eq!(prop(&single.remove(path.as_str()).must(), "/S", key), None);
        }
    }
}

#[test]
fn inserting_at_a_header_boundary_with_and_without_a_local_name() {
    use litchi_ops::{NewNode, Placement};
    for (kind, key, band, expected) in [
        ("row", "printTitleRows", "2:2", "2:3"),
        ("row", "printTitleRows", "2:3", "2:4"),
        ("col", "printTitleCols", "B:B", "B:C"),
        ("col", "printTitleCols", "B:C", "B:D"),
    ] {
        let file = super::workbook()
            .set("/Sheet1", props! {Key::wire(key)=>band})
            .must();
        let mut xml = part(&file, "content.xml");
        let start = xml.find("<table:named-expressions>").unwrap();
        let end =
            xml.find("</table:named-expressions>").unwrap() + "</table:named-expressions>".len();
        xml.replace_range(start..end, "");
        for book in [file, super::structure::packed(&xml).must()] {
            let node = NewNode::wire(kind).at(Placement::Position(litchi_core::Position::new(1)));
            let edited = book.add("/Sheet1", node).must().file;
            assert_eq!(prop(&edited, "/Sheet1", key).as_deref(), Some(expected));
        }
    }
}
