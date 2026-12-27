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

#[test]
fn row_run_is_compact_and_reversible() {
    use litchi_ops::{BatchItem, BatchMode, Props};
    let book = litchi_ops::create(litchi_core::FileFormat::Xls).unwrap();
    let mut single = book.clone();
    let mut items = Vec::new();
    for i in 0..64 {
        let mut item = BatchItem::new("add");
        item.parent = Some("/Sheet1".into());
        item.kind = Some("row".into());
        let props = Props::from_props(
            props! {Key::wire("cols")=>3,Key::wire("height")=>if i%2==0{"24pt"}else{"20pt"}},
        )
        .unwrap();
        item.props = Some(props.clone());
        items.push(item);
        single = single
            .add("/Sheet1", NewNode::wire("row").with_props(props).unwrap())
            .unwrap()
            .file;
    }
    for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
        let grouped = book.batch(&items, mode).unwrap();
        assert_eq!(grouped.diagnostics().commits(), 1);
        same_streams(grouped.file(), &single);
        assert!(
            grouped.diagnostics().snapshot_bytes() < 600_000,
            "{}",
            grouped.diagnostics().snapshot_bytes()
        );
        let undone = grouped.patch().inverse().apply(grouped.file()).unwrap();
        assert!(undone.to_bytes().unwrap() == book.to_bytes().unwrap());
        assert!(
            grouped.patch().apply(&undone).unwrap().to_bytes().unwrap()
                == grouped.file().to_bytes().unwrap()
        );
    }
}

#[test]
fn long_row_batches_cross_native_and_storage_boundaries() {
    use litchi_ops::{BatchItem, BatchMode, Props};
    let book = litchi_ops::create(litchi_core::FileFormat::Xls).unwrap();
    let mut item = BatchItem::new("add");
    item.parent = Some("/Sheet1".into());
    item.kind = Some("row".into());
    item.props =
        Some(Props::from_props(props! {Key::wire("cols")=>3,Key::wire("height")=>"24pt"}).unwrap());
    let grouped = book.batch(vec![item; 1536], BatchMode::Atomic).unwrap();
    assert_eq!(grouped.value().len(), 1536);
    let retained = grouped.diagnostics().snapshot_bytes();
    // The patch keeps JSON values. They are larger when a build turns on
    // `preserve_order` of serde_json.
    let limit = if size_of::<serde_json::Value>() <= 32 {
        11
    } else {
        13
    };
    assert!(retained < limit * 1024 * 1024, "{retained}");
    let last = "/Sheet1/row[1536]";
    assert_eq!(
        property(grouped.file(), last, "height").as_deref(),
        Some("24pt")
    );
    assert!(
        grouped
            .patch()
            .inverse()
            .apply(grouped.file())
            .unwrap()
            .to_bytes()
            .unwrap()
            == book.to_bytes().unwrap()
    );
}

#[test]
fn repeated_indices_and_invalid_rows_keep_batch_order() {
    use litchi_ops::{BatchItem, BatchMode, Props};
    let book = open_owner(&fixture(), true);
    let row = |height: &'static str| {
        let mut item = BatchItem::new("add");
        item.parent = Some("/Data".into());
        item.kind = Some("row".into());
        item.index = Some(1);
        item.props = Some(Props::new().with(Key::wire("height"), height));
        item
    };
    let items = [row("15pt"), row("16pt"), row("-1pt"), row("18pt")];
    assert_eq!(
        book.batch(&items, BatchMode::Atomic).unwrap_err().item(),
        Some(2)
    );
    let batch = book.batch(&items, BatchMode::BestEffort).unwrap();
    for (n, height) in [(2, "18pt"), (3, "16pt"), (4, "15pt")] {
        assert_eq!(
            property(batch.file(), &format!("/Data/row[{n}]"), "height").as_deref(),
            Some(height)
        );
    }
}

fn layout_book(height: u16, hidden: bool) -> litchi_ops::File {
    let mut builder = litchi_xls::Builder::new();
    let tab = builder.add_worksheet("Data").unwrap();
    builder
        .set_worksheet_layout(
            tab,
            litchi_xls::writer::WorksheetLayoutOptions {
                default_row_height_twips: height,
                default_row_height_unsynced: true,
                empty_rows_hidden: hidden,
                ..Default::default()
            },
        )
        .unwrap();
    litchi_ops::open_bytes(builder.build().unwrap().to_bytes().unwrap()).unwrap()
}

#[test]
fn inserted_rows_inherit_custom_height_and_visibility() {
    for (height, hidden) in [(460, false), (400, true)] {
        let book = layout_book(height, hidden);
        for (cols, visible) in [(2, None), (1, Some(true)), (0, Some(false)), (0, None)] {
            let mut row = NewNode::wire("row").prop(Key::wire("cols"), cols);
            if let Some(v) = visible {
                row = row.prop(Key::wire("hidden"), !v);
            }
            let added = book.add("/Data", row).unwrap().file;
            let path = "/Data/row[1]";
            assert_eq!(
                property(&added, path, "height"),
                Some(format!("{}pt", height / 20))
            );
            assert_eq!(
                property(&added, path, "customHeight").as_deref(),
                Some("true")
            );
            assert_eq!(
                property(&added, path, "hidden").is_some(),
                visible.map_or(hidden, |v| !v)
            );
        }
    }
}

#[test]
fn tiny_defaults_allow_a_visible_row_in_excel() {
    for height in [0, 1, 2, 4, 10, 13] {
        let book = layout_book(height, true);
        for hidden in [None, Some(true), Some(false)] {
            let mut row = NewNode::wire("row").prop(Key::wire("cols"), 3);
            if let Some(flag) = hidden {
                row = row.prop(Key::wire("hidden"), flag);
            }
            let saved = book.add("/Data", row).unwrap().file.to_bytes().unwrap();
            let reopened = open_owner(&saved, false);
            assert_eq!(
                property(&reopened, "/Data/row[1]", "hidden").is_some(),
                hidden.unwrap_or(true)
            );
            assert_eq!(
                property(&reopened, "/Data/row[1]", "height").as_deref(),
                Some("12.75pt")
            );
        }
    }
}

#[test]
fn one_twip_is_rejected_at_admission() {
    let book = open_owner(&fixture(), true);
    let err = book
        .add(
            "/Data",
            NewNode::wire("row").prop(Key::wire("HeiGhT"), "0.05pt"),
        )
        .unwrap_err();
    assert_eq!(err.code(), Code::InvalidValue);
    assert_eq!(err.property_wire(), Some("HeiGhT"));
}

#[test]
fn grouped_rows_respect_intermediate_anchor_positions() {
    use litchi_ops::{BatchItem, BatchMode, Props};
    let book = open_owner(
        include_bytes!("../../../../test-data/ole/xls/SimpleWithComments.xls"),
        true,
    );
    let mut row = BatchItem::new("add");
    row.index = Some(0);
    row.kind = Some("row".into());
    row.parent = Some("/sheet[1]".into());
    row.props = Some(Props::new().with(Key::wire("height"), "18pt"));
    let single = book.batch([row.clone()], BatchMode::Atomic).unwrap();
    let items = [row.clone(), row];
    let error = book.batch(&items, BatchMode::Atomic).unwrap_err();
    assert_eq!(error.item(), Some(1));
    let best = book.batch(&items, BatchMode::BestEffort).unwrap();
    assert!(best.file().to_bytes().unwrap() == single.file().to_bytes().unwrap());
}

fn same_streams(left: &litchi_ops::File, right: &litchi_ops::File) {
    let bytes = |file: &litchi_ops::File| {
        let mut ole = litchi_cfb::OleFile::open(
            std::io::Cursor::new(file.to_bytes().unwrap()),
            Default::default(),
        )
        .unwrap();
        ole.list_streams()
            .into_iter()
            .map(|path| {
                let names: Vec<_> = path.iter().map(String::as_str).collect();
                let bytes = ole.open_stream(&names).unwrap();
                (path, bytes)
            })
            .collect::<std::collections::BTreeMap<_, _>>()
    };
    assert!(bytes(left) == bytes(right));
}

#[test]
fn mini_stream_rows_match_individual_insertions() {
    use litchi_ops::{BatchItem, BatchMode, Props};
    let original =
        include_bytes!("../../../../test-data/poi/test-data/spreadsheet/1900DateWindowing.xls");
    let book = open_owner(original, true);
    let mut single = book.file.clone();
    let mut items = Vec::new();
    for height in ["23pt", "18pt"] {
        let mut item = BatchItem::new("add");
        item.parent = Some("/sheet[1]".into());
        item.index = Some(0);
        item.kind = Some("row".into());
        let props = Props::new()
            .with(Key::wire("height"), height)
            .with(Key::wire("cols"), 1);
        item.props = Some(props.clone());
        items.push(item);
        single = single
            .add(
                "/sheet[1]",
                NewNode::wire("row")
                    .at(Placement::Start)
                    .with_props(props)
                    .unwrap(),
            )
            .unwrap()
            .file;
    }
    let grouped = book.batch(items, BatchMode::Atomic).unwrap();
    same_streams(grouped.file(), &single);
    assert!(
        grouped
            .patch()
            .inverse()
            .apply(grouped.file())
            .unwrap()
            .to_bytes()
            .unwrap()
            == original
    );
}

#[test]
fn explicitly_visible_rows_require_a_visible_height_in_either_order() {
    let file = layout_book(255, false);
    for cols in [0, 3] {
        let row = NewNode::wire("row").prop(Key::wire("cols"), cols);
        let visible = file
            .add(
                "/Data",
                row.clone()
                    .prop(Key::wire("height"), "0.7pt")
                    .prop(Key::wire("hidden"), false),
            )
            .unwrap()
            .file;
        let path = "/Data/row[1]";
        assert_eq!(property(&visible, path, "height").as_deref(), Some("0.7pt"));
        for p in [
            props! {Key::wire("HeiGhT")=>"0.65pt",Key::wire("hidden")=>false},
            props! {Key::wire("hidden")=>false,Key::wire("HeiGhT")=>"0.65pt"},
        ] {
            for error in [
                file.add("/Data", row.clone().with_props(p.clone()).unwrap())
                    .unwrap_err(),
                visible.set(path, p).unwrap_err(),
            ] {
                assert_eq!(error.code(), Code::UnsupportedProperty);
                assert_eq!(error.property_wire(), Some("HeiGhT"));
            }
        }
    }
}
