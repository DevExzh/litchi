use super::{fixture, open_owner, property};
use litchi_ops::{Code, Key, NewNode, Placement, props};

#[test]
fn inserted_axes_own_their_layout_and_blanks() {
    let bytes = fixture();
    for eager in [true, false] {
        let file = open_owner(&bytes, eager);
        let result = file
            .edit(|tx| {
                tx.add(
                    "/Data",
                    NewNode::wire("column").with_props(props! {
                        Key::wire("width")=>13.5,Key::wire("name")=>"B",Key::wire("hidden")=>true
                    })?,
                )?;
                tx.add(
                    "/Data",
                    NewNode::wire("row")
                        .at(Placement::Start)
                        .prop(Key::wire("hidden"), true)
                        .prop(Key::wire("height"), "24pt")
                        .prop(Key::wire("cols"), 3),
                )?;
                Ok::<_, litchi_ops::Error>(())
            })
            .unwrap();
        let saved = result.file().to_bytes().unwrap();
        let book = litchi_ops::open_bytes(saved.clone()).unwrap();
        for (path, key, value) in [
            ("row[1]", "height", "24pt"),
            ("row[1]", "hidden", "true"),
            ("row[4]", "height", "30pt"),
            ("col[B]", "hidden", "true"),
            ("col[B]", "width", "13.5"),
            ("col[C]", "width", "20"),
        ] {
            let path = format!("/Data/{path}");
            assert_eq!(property(&book, &path, key).as_deref(), Some(value));
            assert_eq!(
                book.set(path.as_str(), props! {Key::wire(key)=>value})
                    .unwrap()
                    .to_bytes()
                    .unwrap(),
                saved
            );
        }
        let cell = book
            .add(
                "/Data/row[1]",
                NewNode::wire("cell")
                    .with_props(props! {Key::wire("value")=>7})
                    .unwrap(),
            )
            .unwrap();
        assert_eq!(cell.path.to_string(), "/sheet[1]/D1");
        assert_eq!(
            result
                .patch()
                .inverse()
                .apply(result.file())
                .unwrap()
                .to_bytes()
                .unwrap(),
            bytes
        );
    }
}

#[test]
fn append_includes_layout_only_lines_and_checks_position() {
    let file = open_owner(&fixture(), true);
    let col = file
        .add(
            "/Data",
            NewNode::wire("col")
                .with_props(props! {Key::wire("hidden")=>false})
                .unwrap(),
        )
        .unwrap();
    assert_eq!(col.path.to_string(), "/sheet[1]/col[F]");
    let again = col.file.add("/Data", NewNode::wire("col")).unwrap();
    assert_eq!(again.path.to_string(), "/sheet[1]/col[G]");
    let added = file
        .add(
            "/Data",
            NewNode::wire("row")
                .with_props(props! {Key::wire("cols")=>0})
                .unwrap(),
        )
        .unwrap();
    assert_eq!(added.path.to_string(), "/sheet[1]/row[4]");
    assert_eq!(
        added
            .file
            .add("/Data", NewNode::wire("row"))
            .unwrap()
            .path
            .to_string(),
        "/sheet[1]/row[5]"
    );
    for (added, key) in [(&added, "height"), (&col, "width")] {
        let path = added.path.to_string();
        let value = property(&added.file, &path, key).unwrap();
        let same = added
            .file
            .set(&added.path, props! {Key::wire(key)=>value})
            .unwrap();
        assert!(
            same.to_bytes().unwrap() == added.file.to_bytes().unwrap(),
            "{key}"
        );
    }
    for (kind, key, value, code) in [
        ("column", "name", "C", Code::InvalidArgument),
        ("col", "width", "4cm", Code::UnsupportedProperty),
        ("row", "cols", "257", Code::InvalidValue),
        ("row", "height", "-2", Code::InvalidValue),
        ("row", "name", "C", Code::UnsupportedProperty),
    ] {
        let error = file
            .add(
                "/Data",
                NewNode::wire(kind)
                    .at(Placement::Start)
                    .with_props(props! {
                        Key::wire("hidden")=>true,Key::wire(key)=>value
                    })
                    .unwrap(),
            )
            .unwrap_err();
        assert_eq!(error.code(), code, "{key}={value}: {error}");
    }
}

#[test]
fn blanks_keep_the_sheet_default_height() {
    let file = open_owner(
        include_bytes!(
            "../../../../test-data/microsoft-office/excel/excel-conditional-drawings.xls"
        ),
        true,
    );
    for count in [0, 1, 3] {
        let added = file
            .add(
                "/sheet[1]",
                NewNode::wire("row")
                    .at(Placement::Start)
                    .prop(Key::wire("cols"), count),
            )
            .unwrap();
        let row = "/sheet[1]/row[1]";
        assert_eq!(
            property(&added.file, row, "height").as_deref(),
            Some("16pt")
        );
        assert_eq!(property(&added.file, row, "customHeight"), None);
    }
}

#[test]
fn append_ignores_the_default_column_sentinel() {
    let file = open_owner(
        include_bytes!(
            "../../../../test-data/libreoffice-core/chart2/qa/extras/data/xls/chart.xls"
        ),
        true,
    );
    let column = || NewNode::wire("column").prop(Key::wire("width"), 20);
    let appended = file.add("/sheet[1]", column()).unwrap();
    assert_eq!(appended.path.to_string(), "/sheet[1]/col[D]");
    let explicit = file
        .add(
            "/sheet[1]",
            column().at(Placement::Position(litchi_core::Position::new(3))),
        )
        .unwrap();
    assert!(appended.file.to_bytes().unwrap() == explicit.file.to_bytes().unwrap());
}
