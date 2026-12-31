#![cfg(feature = "rtf")]

#[path = "rtf_table_structure/columns.rs"]
mod columns;
#[path = "rtf_table_structure/inheritance.rs"]
mod inheritance;
#[path = "rtf_table_structure/inner.rs"]
mod inner;
#[path = "rtf_table_structure/replay.rs"]
mod replay;
use litchi_core::FileFormat;
use litchi_ops::{
    BatchItem, BatchMode, Code, File, Key, NewNode, Placement, Props, create, open_bytes,
};

const TABLE: &str = "/body/tbl[1]";
const ROW: &str = "/body/tbl[1]/tr[1]";

fn cells(file: &File) -> Vec<String> {
    file.query("tc")
        .unwrap()
        .map(|c| c.unwrap().view().text().unwrap().unwrap().into_owned())
        .collect()
}

fn sample() -> NewNode<'static> {
    NewNode::wire("table")
        .prop(Key::wire("data"), r"A,\{水};🍊,D")
        .prop(Key::wire("colWidths"), "1440,2880")
        .prop(Key::wire("border.all"), "double;8;FF0000")
}

#[test]
fn add_table_preserves_source_and_round_trips() {
    for bytes in [
        br"{\rtf1\ansi}".as_slice(),
        br"{\rtf1\ansi{\*\myvendor a}\pard\b Hello}",
        br"{\rtf1\ansi{\pard\plain Hello\par}}",
    ] {
        let file = open_bytes(bytes.to_vec()).unwrap();
        let commit = file.edit(|e| e.add("/body", sample())).unwrap();
        let out = commit.file().to_bytes().unwrap();
        let raw = std::str::from_utf8(&out).unwrap();
        assert!(raw.contains(r"\clbrdrr\brdrdb\brdrw20\brdrcf1"));
        assert!(raw.contains(r"\cellx4320"));
        assert_eq!(raw.matches(r"\cellx").count(), 4);
        if bytes.contains(&b'*') {
            assert!(raw.contains(r"{\*\myvendor a}\pard\b Hello"));
        }
        let reopened = open_bytes(out).unwrap();
        assert_eq!(cells(&reopened), ["A", r"\{水}", "🍊", "D"]);
        assert_eq!(
            commit
                .patch()
                .inverse()
                .apply(commit.file())
                .unwrap()
                .to_bytes()
                .unwrap(),
            bytes
        );
    }
}

#[test]
fn row_and_cell_positions_and_undo() {
    let file = create(FileFormat::Rtf)
        .unwrap()
        .add("/body", sample())
        .unwrap()
        .file;
    let row = file
        .add(
            TABLE,
            NewNode::wire("tr")
                .at(Placement::before(ROW).unwrap())
                .prop(Key::wire("cols"), 1),
        )
        .unwrap();
    assert_eq!(row.path.to_string(), ROW);
    let cell = row
        .file
        .add(
            ROW,
            NewNode::wire("tc")
                .prop(Key::wire("text"), "last")
                .prop(Key::wire("width"), "2cm"),
        )
        .unwrap();
    assert_eq!(cell.path.to_string(), format!("{ROW}/tc[2]"));
    assert_eq!(cells(&cell.file), ["", "last", "A", r"\{水}", "🍊", "D"]);
    let old = cell.file.to_bytes().unwrap();
    let removed = cell.file.edit(|e| e.remove(ROW)).unwrap();
    assert_eq!(cells(removed.file()), cells(&file));
    assert_eq!(
        removed
            .patch()
            .inverse()
            .apply(removed.file())
            .unwrap()
            .to_bytes()
            .unwrap(),
        old
    );
    let second = removed.file().add("/body", sample()).unwrap();
    assert_eq!(second.path.to_string(), "/body/tbl[2]");
    assert_eq!(cells(&second.file.remove(TABLE).unwrap()), cells(&file));
    assert!(cells(&file.remove(TABLE).unwrap()).is_empty());
}

#[test]
fn word_rows_and_neighbouring_paragraphs() {
    let bytes = include_bytes!("../../../test-data/microsoft-office/word/word-rtf-table-grid.rtf");
    let file = open_bytes(bytes.to_vec()).unwrap();
    let more = file.add(TABLE, NewNode::wire("row")).unwrap();
    assert_eq!(more.path.to_string(), "/body/tbl[1]/tr[3]");
    assert_eq!(
        cells(&more.file),
        ["Key", "Value", "RTF_CELL_006", "42", "", ""]
    );
    assert_eq!(
        more.file
            .remove("/body/tbl[1]/tr[3]")
            .unwrap()
            .to_bytes()
            .unwrap(),
        bytes
    );
    assert!(cells(&file.remove(TABLE).unwrap()).is_empty());
    let short = file.remove("/body/tbl[1]/tr[2]").unwrap();
    assert_eq!(cells(&short), ["Key", "Value"]);
    let file = open_bytes(
        br"{\rtf1\ansi\pard Before\par\trowd\cellx500\intbl A\cell\row\pard\plain\b After\par}"
            .to_vec(),
    )
    .unwrap();
    assert_eq!(
        file.remove(TABLE).unwrap().to_bytes().unwrap(),
        br"{\rtf1\ansi\pard Before\par\pard\plain\b After\par}"
    );
}

#[test]
fn refuse_ambiguous_or_invalid_inputs() {
    let file = create(FileFormat::Rtf).unwrap();
    for props in [
        [("rows", "0"), ("data", "a;b")],
        [("cols", "-1"), ("data", "a,b")],
        [("colWidths", "10,bad"), ("cols", "3")],
        [("data", "a,b"), ("border.top", "unknown")],
    ] {
        for order in [props, [props[1], props[0]]] {
            let n = NewNode::wire("table")
                .with_props(Props::from_wire(order))
                .unwrap();
            assert_eq!(file.add("/body", n).unwrap_err().code(), Code::InvalidValue);
        }
    }
    for input in [
        r"{\rtf1\trowd\cellx5000\intbl\itap2 Inner\nestcell{\*\nesttableprops\itap2\trowd\cellx1000\nestrow}\intbl\itap1\cell\row}",
        r"{\rtf1\formprot\trowd\cellx500\intbl A\cell\row}",
    ] {
        let file = open_bytes(input.as_bytes().to_vec()).unwrap();
        assert!(file.remove(TABLE).is_err());
        assert!(file.add(TABLE, NewNode::wire("row")).is_err());
        assert_eq!(file.to_bytes().unwrap(), input.as_bytes());
    }
}

#[test]
fn many_rows_share_one_edit_and_report_the_offending_command() {
    let mut item = BatchItem::new("add");
    item.parent = Some(TABLE.into());
    item.kind = Some("row".into());
    let mut items = vec![item; 2000];
    let file = create(FileFormat::Rtf)
        .unwrap()
        .add("/body", sample())
        .unwrap()
        .file;
    let changed = file.batch(items.clone(), BatchMode::Atomic).unwrap();
    assert_eq!(changed.file().query("tr").unwrap().count(), 2002);
    items[1500].props = Some(Props::new().with(Key::wire("cols"), 0));
    assert_eq!(
        file.batch(items, BatchMode::Atomic).unwrap_err().item(),
        Some(1500)
    );
}

#[test]
fn dump_replays_cell_data_even_when_text_contains_separators() {
    let file = create(FileFormat::Rtf)
        .unwrap()
        .add("/body", sample())
        .unwrap()
        .file;
    let file = file
        .set(
            "/body/tbl[1]/tr[2]/tc[2]",
            Props::new().with(Key::wire("text"), "a;b,c"),
        )
        .unwrap();
    let dump = file.dump().unwrap();
    let copy = create(FileFormat::Rtf)
        .unwrap()
        .batch(dump.into_items(), BatchMode::Atomic)
        .unwrap();
    assert_eq!(cells(copy.file()), cells(&file));
    let raw = String::from_utf8(copy.file().to_bytes().unwrap()).unwrap();
    assert!(raw.contains(r"\clbrdrr\brdrdb\brdrw20\brdrcf1"));
    assert!(raw.contains(r"\cellx4320"));
}

#[test]
fn plain_paragraph_batches_end_before_the_table() {
    let blank = create(FileFormat::Rtf).unwrap();
    let mut item = BatchItem::new("add");
    item.parent = Some("/body".into());
    item.kind = Some("paragraph".into());
    let mut items = Vec::new();
    let mut single = blank.clone();
    for text in ["A", "before 🐢", r"{\}"] {
        item.props = Some(Props::new().with(Key::wire("text"), text));
        items.push(item.clone());
        single = single
            .add(
                "/body",
                NewNode::wire("paragraph").prop(Key::wire("text"), text),
            )
            .unwrap()
            .file;
    }
    assert_eq!(
        blank
            .batch(items.clone(), BatchMode::Atomic)
            .unwrap()
            .file()
            .to_bytes()
            .unwrap(),
        single.to_bytes().unwrap()
    );
    items.resize(2000, item.clone());
    item.kind = Some("table".into());
    item.props = Some(Props::new().with(Key::wire("data"), "one,two"));
    items.push(item);
    let result = blank.batch(items, BatchMode::Atomic).unwrap();
    assert_eq!(result.file().query("p").unwrap().count(), 2000);
    assert_eq!(cells(result.file()), ["one", "two"]);
    assert_eq!(
        result
            .patch()
            .inverse()
            .apply(result.file())
            .unwrap()
            .to_bytes()
            .unwrap(),
        blank.to_bytes().unwrap()
    );
}

#[test]
fn dump_shares_the_body_history_for_many_tables() {
    let body = "x".repeat(200_000);
    let tables = r"\trowd\cellx1440\intbl A\cell\row\pard\par ".repeat(80);
    let source = open_bytes(format!(r"{{\rtf1\ansi {body}\par {tables}}}").into_bytes()).unwrap();
    let dump = source.dump().unwrap();
    let copy = create(FileFormat::Rtf)
        .unwrap()
        .batch(dump.into_items(), BatchMode::Atomic)
        .unwrap();
    assert_eq!(copy.file().query("tbl").unwrap().count(), 80);
}

#[test]
fn adjacent_tables_stay_distinct_after_a_root_level_cell() {
    for tail in ["", r"\pard ", r"\pard\par "] {
        let source = format!(r"{{\rtf1\ansi\trowd\cellx1000\intbl original\cell\row {tail}}}");
        let file = open_bytes(source.into_bytes()).unwrap();
        let two = file.add("/body", sample()).unwrap();
        assert_eq!(two.path.to_string(), "/body/tbl[2]");
        assert_eq!(cells(&two.file), ["original", "A", r"\{水}", "🍊", "D"]);
    }
}

#[test]
fn warning_retries_create_one_cell_with_the_supported_keys() {
    use litchi_ops::{
        ItemResult,
        batch::{Options, Unsupported},
    };
    let source = create(FileFormat::Rtf)
        .unwrap()
        .add("/body", sample())
        .unwrap()
        .file;
    let mut item = BatchItem::new("add");
    item.kind = Some("cell".into());
    item.parent = Some(ROW.into());
    for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
        let opts = Options::new().mode(mode).unsupported(Unsupported::Warn);
        for props in [
            [("text", "added"), ("WiDtH", "auto")],
            [("WiDtH", "auto"), ("text", "added")],
        ] {
            item.props = Some(Props::from_wire(props));
            let result = source.batch_with([&item], &opts).unwrap();
            let ItemResult::Applied(a) = &result.value()[0] else {
                panic!("cell was not added");
            };
            assert_eq!(a.warnings.len(), 1);
            assert_eq!(a.warnings[0].property_wire(), Some("WiDtH"));
            assert_eq!(cells(result.file()), ["A", r"\{水}", "added", "🍊", "D"]);
        }
    }
}

#[test]
fn conflicting_dimensions_warn_using_the_supplied_spelling() {
    use litchi_ops::batch::{Options, Unsupported};
    let blank = create(FileFormat::Rtf).unwrap();
    for (key, v, data) in [
        ("rOWs", "1", "a;b"),
        ("COLS", "1", "a,b"),
        ("ColWidths", "100,200", "a,b,c"),
    ] {
        for reverse in [false, true] {
            let mut item = BatchItem::new("add");
            item.kind = Some("table".into());
            item.parent = Some("/body".into());
            let mut props = vec![("data", data), (key, v)];
            if key == "ColWidths" {
                props.push(("cols", "3"));
            }
            if reverse {
                props.reverse();
            }
            item.props = Some(Props::from_wire(props));
            let e = blank.apply(&item).unwrap_err();
            assert_eq!(e.code(), Code::UnsupportedProperty);
            assert_eq!(e.property_wire(), Some(key));
            for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
                let result = blank
                    .batch_with(
                        [&item],
                        &Options::new().mode(mode).unsupported(Unsupported::Warn),
                    )
                    .unwrap();
                assert_eq!(
                    cells(result.file()),
                    data.split([',', ';']).collect::<Vec<_>>()
                );
            }
        }
    }
}

#[test]
fn last_assignment_wins_and_cells_accept_paragraphs() {
    let source = create(FileFormat::Rtf)
        .unwrap()
        .add(
            "/body",
            NewNode::wire("table")
                .with_props(Props::from_wire([
                    ("data", "bad"),
                    ("DATA", "ok"),
                    ("COLS", "1"),
                    ("cols", "2"),
                ]))
                .unwrap(),
        )
        .unwrap()
        .file;
    let source = source
        .add(
            TABLE,
            NewNode::wire("row")
                .with_props(Props::from_wire([("cols", "2"), ("Cols", "1")]))
                .unwrap(),
        )
        .unwrap()
        .file;
    let mut item = BatchItem::new("add");
    item.kind = Some("tc".into());
    item.parent = Some(ROW.into());
    item.props = Some(Props::from_wire([
        ("text", "before"),
        ("TEXT", "one\r\ntwo"),
        ("width", "auto"),
        ("Width", "72pt"),
    ]));
    let added = source.apply(item).unwrap();
    assert_eq!(cells(added.file()), ["ok", "", "one\ntwo", ""]);
}

#[test]
fn paragraph_edits_after_adjacent_tables() {
    let table = || NewNode::wire("table").prop(Key::wire("data"), "a,b");
    let paragraph = || NewNode::wire("paragraph").prop(Key::wire("text"), "after");
    for initial in [
        r"{\rtf1\ansi}",
        r"{\rtf1\ansi\pard before\par}",
        r"{\rtf1\ansi\pard before\par\trowd\cellx1000\intbl a\cell\row}",
    ] {
        let mut f = open_bytes(initial.as_bytes().to_vec()).unwrap();
        if cells(&f).is_empty() {
            f = f.add("/body", table()).unwrap().file;
        }
        let f = f.add("/body", table()).unwrap().file;
        let p = f.add("/body", paragraph()).unwrap();
        assert_eq!(
            p.file.get(&p.path).unwrap().view().text().unwrap().unwrap(),
            "after"
        );
        let old = cells(&p.file);
        let aligned = p
            .file
            .set(
                "/body/p[1]",
                Props::new().with(Key::wire("align"), "center"),
            )
            .unwrap();
        let removed = aligned.remove("/body/p[1]").unwrap();
        assert_eq!(cells(&removed), old);
    }
    let mut item = BatchItem::new("add");
    item.parent = Some("/body".into());
    item.kind = Some("table".into());
    item.props = Some(Props::new().with(Key::wire("data"), "a,b"));
    let mut p = item.clone();
    p.kind = Some("paragraph".into());
    p.props = Some(Props::new().with(Key::wire("text"), "after"));
    let result = create(FileFormat::Rtf)
        .unwrap()
        .batch([item.clone(), item, p], BatchMode::Atomic)
        .unwrap();
    assert_eq!(result.file().query("p").unwrap().count(), 1);
    assert_eq!(result.file().query("tbl").unwrap().count(), 2);
}

#[test]
fn removal_keeps_the_empty_paragraph_before_following_text() {
    for path in [TABLE, ROW] {
        let source =
            br"{\rtf1\ansi\pard prev\par\trowd\cellx1440\intbl A\cell\row\pard\par next\par}";
        let file = open_bytes(source.to_vec()).unwrap();
        let result = file.remove(path).unwrap();
        assert_eq!(
            result.to_bytes().unwrap(),
            br"{\rtf1\ansi\pard prev\par\pard\par next\par}"
        );
    }
}

#[test]
fn scoped_removals_preserve_table_order() {
    use litchi_core::selector::{Path, Scope};
    use litchi_ops::query::Query;
    let mut source = create(FileFormat::Rtf).unwrap();
    for _ in 0..3 {
        source = source.add("/body", sample()).unwrap().file;
    }
    for selector in ["tr", "tbl"] {
        let q = Query::parse(selector)
            .unwrap()
            .with_scope(Scope::Path(Box::new(Path::parse("/body").unwrap())));
        let removed = source.remove(q).unwrap();
        assert!(cells(&removed).is_empty());
    }
}

#[test]
fn adding_a_blank_paragraph_after_a_table_keeps_its_mark() {
    let blank = create(FileFormat::Rtf).unwrap();
    let first = blank.add("/body", sample()).unwrap().file;
    let second = first.add("/body", sample()).unwrap().file;
    for file in [first, second] {
        for node in [
            NewNode::wire("p"),
            NewNode::wire("p").prop(Key::wire("align"), "center"),
        ] {
            let added = file.add("/body", node).unwrap();
            assert_eq!(added.file.query("p").unwrap().count(), 1);
            assert_eq!(
                added
                    .file
                    .get(&added.path)
                    .unwrap()
                    .view()
                    .text()
                    .unwrap()
                    .unwrap(),
                ""
            );
            let removed = added.file.remove(&added.path).unwrap();
            assert_eq!(cells(&removed), cells(&file));
            assert_eq!(removed.query("p").unwrap().count(), 0);
        }
    }
}
