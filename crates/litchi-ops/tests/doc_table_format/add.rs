//! DOC table creation, positional insertion and replay.
use super::{Props, read};
use litchi_core::FileFormat;
use litchi_ops::{
    BatchItem, BatchMode, Code, ItemResult,
    batch::{Options, Unsupported},
    create, open_bytes,
};
const TABLE: &str = "/body/tbl[1]";

fn table<'a>(props: Props<'a>) -> BatchItem<'a> {
    let mut item = BatchItem::new("add");
    item.parent = Some("/body".into());
    item.kind = Some("table".into());
    item.props = Some(props);
    item
}

#[test]
fn grid_and_layout_survive_replay_and_undo() {
    let original = create(FileFormat::Doc)
        .unwrap()
        .set("/body/p[1]", Props::from_wire([("text", "After")]))
        .unwrap();
    let mut item = table(Props::from_wire([
        ("layout", "autofit"),
        ("width", "6000"),
        ("align", "center"),
        ("indent", "120"),
        ("cellSpacing", "30"),
        ("padding", "80"),
        ("colWidths", "2400,3600"),
        ("data", "One,Two;Three,四"),
    ]));
    item.index = Some(0);
    let edit = original.batch(&[item], BatchMode::Atomic).unwrap();
    assert_eq!(
        edit.patch()
            .inverse()
            .apply(edit.file())
            .unwrap()
            .to_bytes()
            .unwrap(),
        original.to_bytes().unwrap()
    );
    let saved = open_bytes(edit.file().to_bytes().unwrap()).unwrap();
    let check = |file: &litchi_ops::File| {
        for (key, value) in [
            ("colWidths", "2400dxa,3600dxa"),
            ("layout", "autofit"),
            ("width", "6000dxa"),
            ("align", "center"),
            ("indent", "120dxa"),
            ("cellSpacing", "30"),
            ("rows", "2"),
            ("cols", "2"),
        ] {
            assert_eq!(read(file, TABLE, key).as_deref(), Some(value), "{key}");
        }
        for (path, key, value) in [
            ("/body/tbl[1]/tr[1]/tc[1]", "width", "2400dxa"),
            ("/body/tbl[1]/tr[2]/tc[2]", "padding.left", "80"),
            ("/body/tbl[1]/tr[2]/tc[2]", "width", "3600dxa"),
        ] {
            assert_eq!(read(file, path, key).as_deref(), Some(value), "{key}");
        }
        assert_eq!(
            file.get("/body/tbl[1]/tr[2]/tc[2]")
                .unwrap()
                .view()
                .text()
                .unwrap()
                .as_deref(),
            Some("四")
        );
        assert_eq!(
            file.get("/body/p[1]")
                .unwrap()
                .view()
                .text()
                .unwrap()
                .as_deref(),
            Some("After")
        );
    };
    check(&saved);
    let dump = saved.dump().unwrap();
    for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
        let replay = create(FileFormat::Doc)
            .unwrap()
            .batch(dump.items(), mode)
            .unwrap();
        check(replay.file());
    }
}

#[test]
fn an_equal_follow_up_keeps_the_table_and_warn_skips_only_the_named_key() {
    for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
        for (key, value) in [
            ("wIDth", "601%"),
            ("DiRecTion", "rtl"),
            ("DaTa", "one,two,three"),
            ("CoLwidths", "1200"),
        ] {
            let mut set = BatchItem::new("set");
            set.path = Some(TABLE.into());
            set.props = Some(Props::from_wire([("align", "right")]));
            let add = table(Props::from_wire([
                ("rows", "2"),
                ("cols", "2"),
                (key, value),
                ("align", "right"),
            ]));
            let result = create(FileFormat::Doc)
                .unwrap()
                .batch_with(
                    &[add, set],
                    &Options::new().mode(mode).unsupported(Unsupported::Warn),
                )
                .unwrap();
            let ItemResult::Applied(item) = &result.value()[0] else {
                panic!("{key}")
            };
            assert_eq!(item.warnings[0].property_wire(), Some(key));
            assert_eq!(
                read(result.file(), TABLE, "align").as_deref(),
                Some("right")
            );
        }
    }
    for (key, value) in [("cols", "0"), ("align", "garbage"), ("width", "bogus")] {
        let add = table(Props::from_wire([("data", "a,b"), (key, value)]));
        let err = create(FileFormat::Doc)
            .unwrap()
            .batch_with(&[add], &Options::new().unsupported(Unsupported::Warn))
            .unwrap_err();
        assert_eq!(err.code(), Code::InvalidValue);
    }
}

#[test]
fn layout_and_widths_are_idempotent_and_follow_staged_changes() {
    let file = open_bytes(super::document(2)).unwrap();
    let old = read(&file, TABLE, "colWidths").unwrap();
    let change = |widths, layout, reverse| {
        let mut pairs = [("colWidths", widths), ("layout", layout)];
        if reverse {
            pairs.reverse();
        }
        let mut item = BatchItem::new("set");
        item.path = Some(TABLE.into());
        item.props = Some(Props::from_wire(pairs));
        item
    };
    for rev in [true, false] {
        let initial = change(old.as_str(), "fixed", rev);
        let modified = change("2400,4600", "autofit", rev);
        assert_eq!(
            file.apply(initial.clone())
                .unwrap()
                .file()
                .to_bytes()
                .unwrap(),
            file.to_bytes().unwrap()
        );
        let result = file
            .batch(&[modified.clone(), modified, initial], BatchMode::Atomic)
            .unwrap();
        assert_eq!(read(result.file(), TABLE, "colWidths"), Some(old.clone()));
        assert_eq!(
            read(result.file(), TABLE, "layout").as_deref(),
            Some("fixed")
        );
    }
}

#[test]
fn replay_inserts_tables_around_the_original_paragraphs() {
    let blank = create(FileFormat::Doc).unwrap();
    let mut a = table(Props::from_wire([("data", "First,1")]));
    let b = table(Props::from_wire([("data", "Second,2")]));
    a.index = Some(0);
    let original = blank.batch(&[a, b], BatchMode::Atomic).unwrap().into_file();
    let dump = original.dump().unwrap();
    for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
        let file = blank.batch(dump.items(), mode).unwrap().into_file();
        assert_eq!(file.text().unwrap(), original.text().unwrap());
        assert_eq!(file.dump().unwrap().items(), dump.items());
    }
}

#[test]
fn replay_keeps_preferred_widths_when_word_apportions_the_spacing() {
    let file = create(FileFormat::Doc)
        .unwrap()
        .batch(
            &[table(Props::from_wire([
                ("data", "left,right"),
                ("colWidths", "2200,4000"),
                ("cellSpacing", "30"),
            ]))],
            BatchMode::Atomic,
        )
        .unwrap()
        .into_file();
    let mut bytes = file.to_bytes().unwrap();
    // The grid of the resaved table includes the spacing. The TC80s
    // still specify the original preferred widths.
    let def = [8, 0xd6, 48, 0, 2, 0, 0, 0x98, 8, 0x38, 0x18];
    let start = bytes.windows(def.len()).position(|w| w == def).unwrap();
    bytes[start + 7..start + 9].copy_from_slice(&2228i16.to_le_bytes());
    let file = open_bytes(bytes).unwrap();
    let replay = create(FileFormat::Doc)
        .unwrap()
        .batch(file.dump().unwrap().items(), BatchMode::Atomic)
        .unwrap();
    assert_eq!(
        read(replay.file(), TABLE, "colWidths").as_deref(),
        Some("2200dxa,4000dxa")
    );
}

#[test]
fn warning_names_layout_on_an_uneditable_row_and_keeps_the_next_item() {
    let source = include_bytes!("../../../../test-data/ole/doc/table-merged-cells.doc");
    let mut blocked = BatchItem::new("set");
    blocked.path = Some(TABLE.into());
    blocked.props = Some(Props::from_wire([("LayOut", "fixed")]));
    let add = table(Props::from_wire([("data", "left,right")]));
    let file = open_bytes(source.to_vec()).unwrap();
    for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
        let result = file
            .batch_with(
                &[blocked.clone(), add.clone()],
                &Options::new().mode(mode).unsupported(Unsupported::Warn),
            )
            .unwrap();
        let ItemResult::Applied(applied) = &result.value()[0] else {
            panic!("expected a warning")
        };
        assert_eq!(applied.warnings[0].property_wire(), Some("LayOut"));
        assert!(result.file().get("/body/tbl[2]").is_ok());
    }
}

#[test]
fn insertion_refusals_explain_the_block_boundary() {
    for (bytes, index, reason) in [
        (
            include_bytes!("../../../../test-data/microsoft-office/word/word-tables-layout.doc")
                .as_slice(),
            4,
            "table",
        ),
        (
            include_bytes!("../../../../test-data/unified-ops/acceptance-fixtures/edits.doc")
                .as_slice(),
            3,
            "tracked",
        ),
        (
            include_bytes!("../../../../test-data/govdocs1/doc/168065.doc").as_slice(),
            33,
            "tracked",
        ),
        (
            include_bytes!("../../../../test-data/govdocs1/doc/522584.doc").as_slice(),
            0,
            "property modifiers",
        ),
    ] {
        let mut item = table(Props::from_wire([("data", "a,b")]));
        item.index = Some(index);
        let file = open_bytes(bytes.to_vec()).unwrap();
        let err = file.batch(&[item], BatchMode::Atomic).unwrap_err();
        assert!(err.message().contains(reason), "{err}");
        assert!(err.suggestion().is_some(), "{err}");
        assert_eq!(file.to_bytes().unwrap(), bytes);
    }
}

#[test]
fn binary_line_styles_survive_add_set_and_replay() {
    use litchi_doc::parts::tap::BorderType;
    let file = create(FileFormat::Doc)
        .unwrap()
        .batch(
            &[table(Props::from_wire([
                ("data", "one,two"),
                ("border.all", "wave;8;FF0000"),
            ]))],
            BatchMode::Atomic,
        )
        .unwrap()
        .into_file()
        .set(
            TABLE,
            Props::from_wire([
                ("border.top", "triple;4"),
                ("border.left", "thinThickSmallGap;8"),
                ("border.bottom", "1pt wavyDouble"),
                ("border.right", "threeDEngrave;8"),
            ]),
        )
        .unwrap();
    let dump = file.dump().unwrap();
    for f in [
        file,
        create(FileFormat::Doc)
            .unwrap()
            .batch(dump.items(), BatchMode::Atomic)
            .unwrap()
            .into_file(),
    ] {
        let doc = litchi_doc::Package::from_bytes(&f.to_bytes().unwrap()).unwrap();
        let tables = doc.document().tables().unwrap();
        let t = tables[0].properties().unwrap();
        assert_eq!(t.border_top.unwrap().border_type, BorderType::Triple);
        assert_eq!(
            t.border_left.unwrap().border_type,
            BorderType::ThinThickSmall
        );
        assert_eq!(t.border_bottom.unwrap().border_type, BorderType::DoubleWave);
        assert_eq!(t.border_right.unwrap().border_type, BorderType::Engrave);
        assert_eq!(t.border_vertical.unwrap().border_type, BorderType::Wave);
        assert_eq!(t.border_vertical.unwrap().color, Some((255, 0, 0)));
    }
}

#[test]
fn table_art_warns_by_wire_name_but_an_unknown_border_is_invalid() {
    for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
        let mut set = BatchItem::new("set");
        set.path = Some(TABLE.into());
        set.props = Some(Props::from_wire([
            ("BorDer.Top", "apples;8"),
            ("align", "right"),
        ]));
        let add = table(Props::from_wire([
            ("data", "a,b"),
            ("BoRder.ALL", "apples;8"),
        ]));
        let result = create(FileFormat::Doc)
            .unwrap()
            .batch_with(
                &[add, set],
                &Options::new().mode(mode).unsupported(Unsupported::Warn),
            )
            .unwrap();
        for (item, key) in result.value().iter().zip(["BoRder.ALL", "BorDer.Top"]) {
            let ItemResult::Applied(applied) = item else {
                panic!("{item:?}")
            };
            assert_eq!(applied.warnings[0].property_wire(), Some(key));
        }
        assert_eq!(
            read(result.file(), TABLE, "align").as_deref(),
            Some("right")
        );
        let err = result
            .file()
            .set(TABLE, Props::from_wire([("border.top", "garbage;8")]))
            .unwrap_err();
        assert_eq!(err.code(), Code::InvalidValue);
    }
}

#[test]
fn percent_width_is_independent_of_the_column_grid() {
    for order in [false, true] {
        let mut props = [
            ("width", "50%"),
            ("colWidths", "2200,3800"),
            ("data", "left,right"),
        ];
        if order {
            props.reverse();
        }
        let file = create(FileFormat::Doc)
            .unwrap()
            .batch(&[table(Props::from_wire(props))], BatchMode::Atomic)
            .unwrap()
            .into_file();
        assert_eq!(read(&file, TABLE, "width").as_deref(), Some("50%"));
        let changed = file
            .set(TABLE, Props::from_wire([("width", "33.34%")]))
            .unwrap();
        let again = changed
            .set(TABLE, Props::from_wire([("width", "33.34%")]))
            .unwrap();
        assert_eq!(again.to_bytes().unwrap(), changed.to_bytes().unwrap());
        for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
            let back = create(FileFormat::Doc)
                .unwrap()
                .batch(changed.dump().unwrap().items(), mode)
                .unwrap();
            assert_eq!(read(back.file(), TABLE, "width").as_deref(), Some("33.34%"));
            assert_eq!(
                read(back.file(), TABLE, "colWidths").as_deref(),
                Some("2200dxa,3800dxa")
            );
        }
    }
}

#[test]
fn table_budget_keeps_a_replayable_prefix() {
    let mut b = litchi_doc::Builder::new();
    for i in 0..100 {
        let t = b.add_table_in_flow(3, 3).unwrap();
        b.set_table_cell_text(t, 0, 0, &format!("Table {i}"))
            .unwrap();
    }
    let file = open_bytes(b.build().unwrap().to_bytes().unwrap()).unwrap();
    let dump = file.dump().unwrap();
    let count = dump
        .items()
        .iter()
        .filter(|item| item.kind.as_deref() == Some("table"))
        .count();
    assert!(count > 0);
    for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
        let back = create(FileFormat::Doc)
            .unwrap()
            .batch(dump.items(), mode)
            .unwrap();
        let saved = litchi_doc::Package::from_bytes(&back.file().to_bytes().unwrap()).unwrap();
        let tables = saved.document().tables().unwrap();
        assert_eq!(tables.len(), count);
        for (i, t) in tables.iter().enumerate() {
            assert_eq!(
                t.cell(0, 0).unwrap().unwrap().text().unwrap(),
                format!("Table {i}")
            );
        }
    }
}

#[test]
fn thick_table_lines_default_to_the_same_width_as_paragraphs() {
    let file = create(FileFormat::Doc)
        .unwrap()
        .batch(
            &[table(Props::from_wire([
                ("data", "a,b"),
                ("border.all", "thick"),
            ]))],
            BatchMode::Atomic,
        )
        .unwrap()
        .into_file()
        .set(
            TABLE,
            Props::from_wire([("border.top", "medium"), ("border.right", "thick;4")]),
        )
        .unwrap();
    let doc = litchi_doc::Package::from_bytes(&file.to_bytes().unwrap()).unwrap();
    let tables = doc.document().tables().unwrap();
    let t = tables[0].properties().unwrap();
    assert_eq!(t.border_bottom.unwrap().width, 12);
    assert_eq!(t.border_top.unwrap().width, 12);
    assert_eq!(t.border_right.unwrap().width, 4);
}
