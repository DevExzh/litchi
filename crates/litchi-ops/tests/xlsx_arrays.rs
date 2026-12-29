//! Classic worksheet array formulas at the unified edit boundary.
#![cfg(feature = "xlsx")]

use litchi_core::FileFormat;
use litchi_ops::{BatchMode, File, Key, NewNode, create, open_bytes, props};

fn prop(book: &File, key: &str) -> Option<String> {
    book.get("/Sheet1/B1")
        .unwrap()
        .view()
        .format()
        .unwrap()
        .find(|p| p.key() == key)
        .map(|p| p.value().to_string())
}

fn inputs() -> File {
    create(FileFormat::Xlsx)
        .unwrap()
        .set("/Sheet1/A1", props! {Key::wire("value") => 3})
        .unwrap()
        .set("/Sheet1/A2", props! {Key::wire("value") => 5})
        .unwrap()
}

#[test]
fn range_owns_every_result_and_round_trips() {
    let book = inputs();
    let before = book.to_bytes().unwrap();
    let commit = book
        .edit(|tx| {
            tx.add(
                "/Sheet1",
                NewNode::wire("cell")
                    .prop(Key::wire("arrayformula"), "A1:A2*2")
                    .prop(Key::wire("ref"), "B1:B2"),
            )?;
            Ok::<_, litchi_ops::Error>(())
        })
        .unwrap();
    assert_eq!(
        commit
            .patch()
            .inverse()
            .apply(commit.file())
            .unwrap()
            .to_bytes()
            .unwrap(),
        before
    );
    let bytes = commit.file().to_bytes().unwrap();
    let book = open_bytes(bytes.clone()).unwrap();
    assert_eq!(prop(&book, "arrayformula").as_deref(), Some("true"));
    assert_eq!(prop(&book, "arrayref").as_deref(), Some("B1:B2"));
    assert_eq!(prop(&book, "formula").as_deref(), Some("A1:A2*2"));
    assert_eq!(book.query("cell[arrayformula=true]").unwrap().count(), 1);
    #[cfg(feature = "eval")]
    {
        assert_eq!(prop(&book, "cachedValue").as_deref(), Some("6"));
        assert_eq!(
            book.get("/Sheet1/B2")
                .unwrap()
                .view()
                .text()
                .unwrap()
                .as_deref(),
            Some("10")
        );
    }
    assert_eq!(
        book.set(
            "/Sheet1/B1:B2",
            props! {Key::wire("arrayformula") => "A1:A2*2"}
        )
        .unwrap()
        .to_bytes()
        .unwrap(),
        bytes
    );
    for path in ["/Sheet1/B1", "/Sheet1/B2"] {
        assert!(book.set(path, props! {Key::wire("value") => 11}).is_err());
        assert!(book.remove(path).is_err());
        assert!(
            book.set(path, props! {Key::wire("arrayformula") => "1+2"})
                .is_err()
        );
    }
    let dump = book.dump().unwrap();
    for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
        let copy = create(FileFormat::Xlsx)
            .unwrap()
            .batch(dump.items(), mode)
            .unwrap();
        assert_eq!(prop(copy.file(), "arrayref").as_deref(), Some("B1:B2"));
    }
    let changed = book
        .set(
            "/Sheet1/B1",
            props! {Key::wire("ref") => "B1:B2", Key::wire("arrayformula") => "SUM(A1:A2)"},
        )
        .unwrap();
    assert_eq!(prop(&changed, "formula").as_deref(), Some("SUM(A1:A2)"));
    assert_eq!(
        prop(&changed.remove("/Sheet1/B1:B2").unwrap(), "formula"),
        None
    );
    assert_eq!(
        prop(
            &changed
                .set("/Sheet1/B1:B2", props! {Key::wire("clear") => true})
                .unwrap(),
            "formula"
        ),
        None
    );
}

#[test]
fn scalar_array_and_conflicts() {
    let book = inputs()
        .set("/Sheet1/B1", props! {Key::wire("arrayformula") => "A1*2"})
        .unwrap();
    assert_eq!(prop(&book, "arrayref").as_deref(), Some("B1"));
    #[cfg(feature = "eval")]
    assert_eq!(prop(&book, "cachedValue").as_deref(), Some("6"));
    for conflict in [
        props! {Key::wire("arrayformula") => "A1", Key::wire("formula") => "A2"},
        props! {Key::wire("formula") => "A2", Key::wire("arrayformula") => "A1"},
    ] {
        assert!(book.set("/Sheet1/B1", conflict).is_err());
    }
}

#[test]
fn uncached_followers_and_separate_batch_items_remain_protected() {
    use litchi_ops::{BatchItem, Code};
    let book = inputs()
        .set(
            "/Sheet1/B1:B2",
            props! {Key::wire("arrayformula") => "TRANSPOSE(A1:B1)"},
        )
        .unwrap();
    assert_eq!(prop(&book, "cachedValue"), None);
    let err = book
        .set("/Sheet1/B2", props! {Key::wire("clear") => true})
        .unwrap_err();
    assert_eq!(err.code(), Code::UnsupportedProperty);
    assert!(err.to_string().contains("B1:B2"));
    assert!(book.remove("/Sheet1/B2").is_err());
    let items = ["/Sheet1/B1", "/Sheet1/B2"].map(|path| {
        let mut item = BatchItem::new("remove");
        item.path = Some(path.into());
        item
    });
    assert!(book.batch(items, BatchMode::Atomic).is_err());
    let items = ["A1:A2*2", "TRANSPOSE(A1:B1)"].map(|text| {
        let mut item = BatchItem::new("set");
        item.path = Some("/Sheet1/B1:B2".into());
        item.props = Some(
            litchi_ops::Props::from_props(props! {Key::wire("arrayformula") => text}).unwrap(),
        );
        item
    });
    for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
        let edited = book.batch(&items, mode).unwrap();
        assert_eq!(prop(edited.file(), "formula"), prop(&book, "formula"));
        assert_eq!(prop(edited.file(), "cachedValue"), None);
    }
}

#[test]
fn warnings_keep_independent_formatting() {
    use litchi_ops::batch::{Options, Unsupported};
    use litchi_ops::{BatchItem, Code, ItemResult};
    let warn = Options::new().unsupported(Unsupported::Warn);
    let book = inputs()
        .set(
            "/Sheet1/B1:B2",
            props! {Key::wire("arrayformula") => "A1:A2+1"},
        )
        .unwrap();
    let mut item = BatchItem::new("set");
    item.path = Some("/Sheet1/B1".into());
    for props in [
        props! {Key::wire("ArrayFormula") => "1", Key::wire("bold") => true},
        props! {Key::wire("bold") => true, Key::wire("ArrayFormula") => "1"},
    ] {
        item.props = Some(litchi_ops::Props::from_props(props).unwrap());
        let commit = book.apply_with(item.clone(), &warn).unwrap();
        assert_eq!(
            commit.value().warnings[0].property_wire(),
            Some("ArrayFormula")
        );
        for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
            let batch = book.batch_with([item.clone()], &warn.mode(mode)).unwrap();
            assert!(
                matches!(&batch.value()[0],ItemResult::Applied(a) if a.changed && a.warnings[0].property_wire()==Some("ArrayFormula"))
            );
            assert_eq!(prop(batch.file(), "font.bold").as_deref(), Some("true"));
            assert_eq!(prop(batch.file(), "formula").as_deref(), Some("A1:A2+1"));
        }
    }
    item.props = Some(
        litchi_ops::Props::from_props(
            props! {Key::wire("arrayformula") => "", Key::wire("bold") => true},
        )
        .unwrap(),
    );
    assert_eq!(
        book.apply_with(item, &warn).unwrap_err().code(),
        Code::InvalidValue
    );
}

#[test]
fn partial_payload_after_an_ordinary_cell_is_refused_before_equality() {
    use litchi_ops::batch::{Options, Unsupported};
    use litchi_ops::{BatchItem, Code, ItemResult, Props};
    let book = create(FileFormat::Xlsx)
        .unwrap()
        .set("/Sheet1/A2", props! {Key::wire("value")=>6})
        .unwrap()
        .set(
            "/Sheet1/B1:B2",
            props! {Key::wire("arrayformula")=>"A1:A2*2"},
        )
        .unwrap();
    let warn = Options::new().unsupported(Unsupported::Warn);
    #[cfg(feature = "eval")]
    assert_eq!(
        book.get("/Sheet1/B2")
            .unwrap()
            .view()
            .text()
            .unwrap()
            .as_deref(),
        Some("12")
    );
    for value in [12, 13] {
        let mut item = BatchItem::new("set");
        item.path = Some("/Sheet1/A2:B2".into());
        item.props = Some(
            Props::new()
                .with(Key::wire("VaLuE"), value)
                .with(Key::wire("bold"), true),
        );
        let err = book.apply(item.clone()).unwrap_err();
        assert_eq!(err.code(), Code::UnsupportedProperty);
        assert_eq!(err.property_wire(), Some("VaLuE"));
        assert!(err.to_string().contains("B1:B2"));
        assert!(book.batch([item.clone()], BatchMode::Atomic).is_err());
        let one = book.apply_with(item.clone(), &warn).unwrap();
        for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
            let retry = book.batch_with([item.clone()], &warn.mode(mode)).unwrap();
            assert!(
                matches!(&retry.value()[0],ItemResult::Applied(a) if a.changed && a.warnings[0].property_wire()==Some("VaLuE"))
            );
            assert_eq!(
                retry.file().to_bytes().unwrap(),
                one.file().to_bytes().unwrap()
            );
            assert_eq!(
                retry
                    .file()
                    .get("/Sheet1/A2")
                    .unwrap()
                    .view()
                    .text()
                    .unwrap()
                    .as_deref(),
                Some("6")
            );
            assert_eq!(
                retry.file().query("cell[font.bold=true]").unwrap().count(),
                2
            );
        }
    }
    assert!(
        book.set("/Sheet1/B1:B2", props! {Key::wire("type")=>"number"})
            .is_err()
    );
    assert!(
        book.set(
            "/Sheet1/B2",
            props! {Key::wire("value")=>12,Key::wire("link")=>"https://example.org"}
        )
        .is_err()
    );
    assert!(book.remove("/Sheet1/A2:B2").is_err());
    assert!(
        book.set("/Sheet1/A2:B2", props! {Key::wire("arrayformula")=>"1"})
            .is_err()
    );
}

#[test]
fn indexed_array_add_is_never_an_implicit_a1() {
    use litchi_ops::{BatchItem, Code, ItemResult, Props};
    let book = create(FileFormat::Xlsx).unwrap();
    let mut item = BatchItem::new("add");
    item.kind = Some("cell".into());
    item.parent = Some("/Sheet1".into());
    item.index = Some(7);
    item.props = Some(Props::new().with(Key::wire("arrayformula"), "1+2"));
    assert_eq!(
        book.apply(item.clone()).unwrap_err().code(),
        Code::InvalidArgument
    );
    assert!(book.batch([item.clone()], BatchMode::Atomic).is_err());
    let batch = book.batch([item], BatchMode::BestEffort).unwrap();
    assert!(!matches!(&batch.value()[0], ItemResult::Applied(_)));
    assert_eq!(batch.file().to_bytes().unwrap(), book.to_bytes().unwrap());
}

#[test]
fn array_warning_retry_keeps_the_add_rectangle() {
    use litchi_ops::batch::{Options, Unsupported};
    use litchi_ops::{BatchItem, ItemResult, Props};
    let warn = Options::new().unsupported(Unsupported::Warn);
    let book = inputs()
        .set(
            "/Sheet1/F1:H1",
            props! {Key::wire("arrayformula")=>"TRANSPOSE(A1:A3)"},
        )
        .unwrap();
    let mut set = BatchItem::new("set");
    set.path = Some("/Sheet1/G1".into());
    set.props = Some(
        Props::new()
            .with(Key::wire("bold"), true)
            .with(Key::wire("address"), "G1:H1")
            .with(Key::wire("arrayformula"), "A1:A2*3"),
    );
    let retry = book.apply_with(set, &warn).unwrap();
    assert_eq!(
        retry.file().query("cell[font.bold=true]").unwrap().count(),
        2
    );
    for parent in ["/Sheet1", "/Sheet1/G1:H1", "/Sheet1/G1"] {
        let mut item = BatchItem::new("add");
        item.kind = Some("cell".into());
        item.parent = Some(parent.into());
        let mut props = Props::new()
            .with(Key::wire("ArRayFoRmUla"), "D1:D2*2")
            .with(Key::wire("bold"), true);
        if !parent.contains(':') {
            props.push(Key::wire("ReF"), "G1:H1");
        }
        item.props = Some(props);
        let one = book.apply_with(item.clone(), &warn).unwrap();
        assert_eq!(
            one.value().warnings[0].property_wire(),
            Some("ArRayFoRmUla")
        );
        assert_eq!(one.file().query("cell[font.bold=true]").unwrap().count(), 2);
        for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
            let copy = book.batch_with([item.clone()], &warn.mode(mode)).unwrap();
            assert!(
                matches!(&copy.value()[0],ItemResult::Applied(a) if a.changed && a.warnings[0].property_wire()==Some("ArRayFoRmUla"))
            );
            assert_eq!(
                copy.file().to_bytes().unwrap(),
                one.file().to_bytes().unwrap()
            );
        }
    }
}

#[cfg(feature = "eval")]
#[test]
fn replay_calculates_producers_before_consumers() {
    let book = inputs()
        .set("/Sheet1/C1", props! {Key::wire("arrayformula")=>"3+4"})
        .unwrap()
        .set("/Sheet1/B1:B2", props! {Key::wire("arrayformula")=>"C1*2"})
        .unwrap();
    assert_eq!(prop(&book, "cachedValue").as_deref(), Some("14"));
    let dump = book.dump().unwrap();
    for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
        let copy = create(FileFormat::Xlsx)
            .unwrap()
            .batch(dump.items(), mode)
            .unwrap();
        assert_eq!(prop(copy.file(), "cachedValue").as_deref(), Some("14"));
        assert_eq!(
            copy.file()
                .get("/Sheet1/B2")
                .unwrap()
                .view()
                .text()
                .unwrap()
                .as_deref(),
            Some("14")
        );
    }
}

#[cfg(feature = "eval")]
#[test]
fn unknown_or_later_inputs_do_not_generate_a_cache() {
    use litchi_ops::{BatchItem, Props};
    let mut item = BatchItem::new("set");
    item.path = Some("/Sheet1/B1:B2".into());
    item.props = Some(Props::new().with(Key::wire("arrayformula"), "C1*2"));
    let mut later = BatchItem::new("set");
    later.path = Some("/Sheet1/C1".into());
    later.props = Some(Props::new().with(Key::wire("value"), 7));
    for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
        let book = inputs()
            .set("/Sheet1/C1", props! {Key::wire("value")=>3})
            .unwrap();
        let copy = book.batch([item.clone(), later.clone()], mode).unwrap();
        assert_eq!(prop(copy.file(), "cachedValue"), None);
    }
    for props in [
        props! {Key::wire("formula")=>"3+4"},
        props! {Key::wire("arrayformula")=>"SOMEUNKNOWN(A1)"},
    ] {
        let book = inputs()
            .set("/Sheet1/C1", props)
            .unwrap()
            .apply(item.clone())
            .unwrap();
        assert_eq!(prop(book.file(), "cachedValue"), None);
    }
}

#[cfg(feature = "eval")]
#[test]
fn cyclic_and_unknown_inputs_stay_uncached() {
    use litchi_ops::{BatchItem, Props};
    let items = [("/Sheet1/C1", "B1+1"), ("/Sheet1/B1:B2", "C1*2")].map(|(path, text)| {
        let mut item = BatchItem::new("set");
        item.path = Some(path.into());
        item.props = Some(Props::new().with(Key::wire("arrayformula"), text));
        item
    });
    for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
        let result = inputs().batch(&items, mode).unwrap();
        assert_eq!(result.file().query("cell[cachedValue]").unwrap().count(), 0);
    }
    let book = inputs()
        .set(
            "/Sheet1/B1:B2",
            props! {Key::wire("arrayformula")=>"UnknownInput*2"},
        )
        .unwrap();
    assert_eq!(prop(&book, "cachedValue"), None);
}

#[cfg(feature = "eval")]
#[test]
fn array_results_respect_escaped_and_cumulative_sheet_bytes() {
    let blank = create(FileFormat::Xlsx).unwrap();
    let escaped = blank
        .set(
            "/Sheet1/A1:A400",
            props! {Key::wire("arrayformula")=>r#"REPT("&",10000)"#},
        )
        .unwrap();
    for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
        let copy = blank.batch(escaped.dump().unwrap().items(), mode).unwrap();
        assert_eq!(
            copy.file()
                .query("cell[arrayformula=true]")
                .unwrap()
                .count(),
            1
        );
        assert_eq!(copy.file().query("cell[cachedValue]").unwrap().count(), 0);
    }
    let formula = r#"REPT("x",1024)"#;
    let book = blank
        .set(
            "/Sheet1/A1:A8000",
            props! {Key::wire("arrayformula")=>formula},
        )
        .unwrap()
        .set(
            "/Sheet1/B1:B8000",
            props! {Key::wire("arrayformula")=>formula},
        )
        .unwrap();
    assert_eq!(prop(&book, "arrayref").as_deref(), Some("B1:B8000"));
    assert_eq!(prop(&book, "cachedValue"), None);
}

#[test]
fn dump_preserves_cached_followers_of_unsupported_powers() {
    let mut opc = litchi_xlsx::Package::new().unwrap().into_plain_opc();
    let uri = litchi_opc::PackURI::new("/xl/worksheets/sheet1.xml").unwrap();
    let part = opc.get_part_mut(&uri).unwrap();
    let rows = concat!(
        r#"<sheetData><row r="1"><c r="A1"><v>3</v></c><c r="B1"><f t="array" ref="B1:B3">A1:A3^2</f><v>9</v></c></row>"#,
        r#"<row r="2"><c r="A2"><v>6</v></c><c r="B2"><v>36</v></c></row>"#,
        r#"<row r="3"><c r="A3"><v>9</v></c><c r="B3"><v>81</v></c></row></sheetData>"#
    );
    let xml = std::str::from_utf8(part.blob())
        .unwrap()
        .replace("<sheetData/>", rows);
    part.set_blob(xml.into_bytes());
    let book = open_bytes(
        litchi_xlsx::Package::from_opc(opc)
            .unwrap()
            .to_plain_bytes()
            .unwrap(),
    )
    .unwrap();
    let book = book
        .set(
            "/Sheet1/D1:D3",
            props! {Key::wire("arrayformula")=>"A1:A3*2"},
        )
        .unwrap();
    let dump = book.dump().unwrap();
    for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
        let copy = create(FileFormat::Xlsx)
            .unwrap()
            .batch(dump.items(), mode)
            .unwrap();
        assert_eq!(
            copy.file()
                .get("/Sheet1/D1")
                .unwrap()
                .get(litchi_ops::keys::cell::ARRAYFORMULA)
                .unwrap(),
            Some(true)
        );
        for (path, expected) in [
            ("/Sheet1/B1", "9"),
            ("/Sheet1/B2", "36"),
            ("/Sheet1/B3", "81"),
        ] {
            assert_eq!(
                copy.file()
                    .get(path)
                    .unwrap()
                    .view()
                    .text()
                    .unwrap()
                    .as_deref(),
                Some(expected)
            );
        }
    }
    assert!(
        dump.warnings()
            .iter()
            .any(|w| w.message().contains("array"))
    );
}

#[test]
fn typed_cell_array_formula_writes_text_and_reads_a_flag() {
    let book = inputs()
        .set(
            "/Sheet1/B1:B3",
            props! {litchi_ops::keys::cell::ARRAYFORMULA=>"A1:A3*2"},
        )
        .unwrap();
    assert_eq!(prop(&book, "arrayformula").as_deref(), Some("true"));
    assert_eq!(
        book.get("/Sheet1/B1")
            .unwrap()
            .get(litchi_ops::keys::cell::ARRAYFORMULA)
            .unwrap(),
        Some(true)
    );
    assert_eq!(book.query("cell[arrayformula=true]").unwrap().count(), 1);
}

#[test]
fn an_array_cannot_be_positioned_relative_to_a_sibling() {
    use litchi_ops::{Code, Placement};
    for placement in [
        Placement::Start,
        Placement::before("/Sheet1/A1").unwrap(),
        Placement::after("/Sheet1/A1").unwrap(),
    ] {
        let cell = NewNode::wire("cell")
            .prop(Key::wire("arrayformula"), "1+2")
            .at(placement);
        assert_eq!(
            inputs().add("/Sheet1", cell).unwrap_err().code(),
            Code::InvalidArgument
        );
    }
}

#[cfg(feature = "eval")]
#[test]
fn later_arrays_can_retain_the_sheet_within_the_batch_budget() {
    use litchi_ops::{BatchItem, EditOptions, Props, transaction::SemanticLimits};
    let limits = SemanticLimits::builder()
        .max_snapshot_bytes(3 * 1024 * 1024)
        .unwrap()
        .build()
        .unwrap();
    let items: Vec<_> = ('A'..='N')
        .map(|column| {
            let mut item = BatchItem::new("set");
            item.path = Some(format!("/Sheet1/{column}1:{column}20").into());
            item.props = Some(Props::new().with(Key::wire("arrayformula"), r#"REPT("x",1024)"#));
            item
        })
        .collect();
    for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
        let replay = create(FileFormat::Xlsx)
            .unwrap()
            .batch_with_options(&items, mode, EditOptions::new().semantic_limits(limits))
            .unwrap();
        assert_eq!(
            replay
                .file()
                .query("cell[arrayformula=true]")
                .unwrap()
                .count(),
            items.len()
        );
    }
}

#[test]
fn sparse_import_refuses_array_payloads_before_pruning_equal_followers() {
    use litchi_ops::{BatchItem, Props};
    let blank = create(FileFormat::Xlsx).unwrap();
    let mut block = BatchItem::new("import");
    block.kind = Some("cells".into());
    block.path = Some("/Sheet1".into());
    block.props = Some(Props::new().with(Key::wire("A1.ArRaYfOrMuLa"), "1+2"));
    let warn = litchi_ops::batch::Options::new().unsupported(litchi_ops::batch::Unsupported::Warn);
    block
        .props
        .as_mut()
        .unwrap()
        .push(Key::wire("A1.bold"), true);
    let err = blank.apply(&block).unwrap_err();
    assert_eq!(err.property_wire(), Some("A1.ArRaYfOrMuLa"));
    let book = inputs()
        .set(
            "/Sheet1/B1:B2",
            props! {Key::wire("arrayformula")=>"A1:A2*2"},
        )
        .unwrap();
    block.props = Some(
        Props::new()
            .with(Key::wire("A2.value"), 10)
            .with(Key::wire("B2.VaLuE"), 10),
    );
    assert_eq!(
        book.apply(&block).unwrap_err().property_wire(),
        Some("B2.VaLuE")
    );
    for (key, source) in [("A1.ArRaYfOrMuLa", &blank), ("B2.VaLuE", &book)] {
        block.props = Some(
            Props::new()
                .with(Key::wire(key), "1+2")
                .with(Key::wire("C2.value"), "GOOD"),
        );
        let single = source.apply_with(&block, &warn).unwrap();
        assert_eq!(single.value().warnings[0].property_wire(), Some(key));
        for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
            let retry = source.batch_with([&block], &warn.mode(mode)).unwrap();
            assert_eq!(
                retry
                    .file()
                    .get("/Sheet1/C2")
                    .unwrap()
                    .view()
                    .text()
                    .unwrap()
                    .as_deref(),
                Some("GOOD")
            );
            assert_eq!(
                single.file().to_bytes().unwrap(),
                retry.file().to_bytes().unwrap()
            );
        }
    }
}

#[cfg(feature = "eval")]
#[path = "xlsx_arrays/updates.rs"]
mod updates;
