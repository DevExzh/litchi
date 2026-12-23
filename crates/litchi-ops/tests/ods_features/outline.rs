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
            Some("false")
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
