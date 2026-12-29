//! New rectangular grids on empty slides and beside Office-authored tables.
use super::{BatchItem, BatchMode, File, NewNode, eager, fixture};
use litchi_core::FileFormat;
use litchi_ops::{
    Code, ItemResult, Key, Props,
    batch::{Options, Unsupported},
};

const MODES: [BatchMode; 2] = [BatchMode::Atomic, BatchMode::BestEffort];
const REAL: &str = "microsoft-office/powerpoint/powerpoint-text-table.ppt";

fn blank() -> File {
    litchi_ops::create(FileFormat::Ppt)
        .unwrap()
        .add("/", NewNode::wire("slide"))
        .unwrap()
        .file
}

fn check(file: &File, path: &str) {
    let cell = file.get(&format!("{path}/tr[2]/tc[2]")).unwrap();
    assert_eq!(cell.view().text().unwrap().as_deref(), Some("茶🍵"));
    for (suffix, key, value) in [
        ("", "columns", "2"),
        ("", "rows", "2"),
        ("", "x", "2.54cm"),
        ("/tr[2]", "height", "41pt"),
        ("/col[1]", "width", "2.54cm"),
    ] {
        let node = file.get(&format!("{path}{suffix}")).unwrap();
        let mut props = node.view().format().unwrap();
        assert_eq!(props.find(|p| p.key() == key).unwrap().to_string(), value);
    }
}

#[test]
fn table_paths_grid_undo_and_replay() {
    for (file, parent, ordinal) in [
        (blank(), "/slide[1]", 1),
        (eager(&fixture(REAL)), "/slide[3]", 2),
    ] {
        let before = file.to_bytes().unwrap();
        let path = format!("{parent}/table[{ordinal}]");
        let props = Props::from_wire([
            ("x", "1in"),
            ("y", "30pt"),
            ("cols", "2"),
            ("rows", "2"),
            ("data", "Label,Value;Tea,茶🍵"),
            ("colWidths", "1in,2in"),
            ("rowHeights", "40pt,41pt"),
        ]);
        let added = file
            .add(
                parent,
                NewNode::wire("table").with_props(props.clone()).unwrap(),
            )
            .unwrap();
        assert_eq!(added.path.to_string(), path);
        let reopened = eager(&added.file.to_bytes().unwrap());
        check(&reopened, &path);
        let dump = reopened.dump().unwrap();
        let mut add = BatchItem::new("add");
        add.parent = Some(parent.into());
        add.kind = Some("table".into());
        add.props = Some(props);
        let mut same = BatchItem::new("set");
        same.path = Some(path.clone().into());
        same.props = Some(Props::from_wire([("x", "1in")]));
        let unchanged = reopened.apply(&same).unwrap();
        assert_eq!(
            unchanged.file().to_bytes().unwrap(),
            reopened.to_bytes().unwrap()
        );
        for mode in MODES {
            let edit = file.batch([&add, &same], mode).unwrap();
            assert!(
                matches!(edit.value(), [ItemResult::Applied(a), ItemResult::Applied(b)] if a.changed && !b.changed)
            );
            check(edit.file(), &path);
            assert_eq!(
                edit.patch()
                    .inverse()
                    .apply(edit.file())
                    .unwrap()
                    .to_bytes()
                    .unwrap(),
                before
            );
            let copy = litchi_ops::create(FileFormat::Ppt)
                .unwrap()
                .batch(dump.items(), mode)
                .unwrap();
            assert!(
                copy.value()
                    .iter()
                    .all(|r| matches!(r, ItemResult::Applied(_)))
            );
            check(copy.file(), &path);
        }
    }
}

#[test]
fn conflicting_or_invalid_grid_assignments_fail_atomically() {
    let file = blank();
    for pair in [
        [("cols", "2"), ("Columns", "2")],
        [("height", "1in"), ("rowHeight", "1in")],
        [("colWidths", "1in,2in"), ("width", "3in")],
        [("rowHeights", "1in,2in"), ("rowHeight", "1in")],
        [("rows", "0"), ("data", "one")],
        [("columns", "1"), ("data", "one,two")],
        [("colWidths", "2pt"), ("columns", "2")],
        [("RowHeight", "0pt"), ("CoLs", "2")],
    ] {
        for props in [pair, [pair[1], pair[0]]] {
            let node = NewNode::wire("table")
                .with_props(Props::from_wire(props))
                .unwrap();
            let error = file.add("/slide[1]", node).unwrap_err();
            assert!(props.iter().any(|(k, _)| Some(*k) == error.property_wire()));
            let code = error.code();
            assert!(
                matches!(code, Code::InvalidArgument | Code::InvalidValue),
                "{props:?}: {code:?}"
            );
        }
    }
    assert_eq!(file.query("table").unwrap().count(), 0);
}

#[test]
fn warning_keeps_the_grid_and_names_the_original_property() {
    let file = blank();
    let long = "字".repeat(32768);
    for (name, value) in [("StYle", "medium2"), ("DaTa", long.as_str())] {
        let mut item = BatchItem::new("add");
        item.kind = Some("table".into());
        item.parent = Some("/slide[1]".into());
        item.props = Some(Props::from_wire([(name, value), ("rows", "2")]));
        for mode in MODES {
            let options = Options::new().mode(mode).unsupported(Unsupported::Warn);
            let result = file.batch_with([&item], &options).unwrap();
            let ItemResult::Applied(change) = &result.value()[0] else {
                panic!("table must be added")
            };
            assert_eq!(change.warnings[0].property_wire(), Some(name));
            assert_eq!(result.file().query("tr").unwrap().count(), 2);
        }
    }
}

#[test]
fn new_and_edited_cells_use_the_same_paragraph_marks() {
    let table = "/slide[1]/table[1]";
    let cell = "/slide[1]/table[1]/tr[1]/tc[1]";
    let file = blank()
        .add(
            "/slide[1]",
            NewNode::wire("table").prop(Key::wire("data"), "a\nb,other"),
        )
        .unwrap()
        .file;
    let same = file
        .set(cell, Props::from_wire([("text", "a\nb")]))
        .unwrap();
    assert!(same.to_bytes().unwrap() == file.to_bytes().unwrap());
    let changed = file
        .edit(|edit| {
            edit.set(
                "/slide[1]/table[1]/tr[1]",
                Props::from_wire([("c2", "a\r\nb")]),
            )?;
            edit.add(table, NewNode::wire("tr").prop(Key::wire("c1"), "a\nb"))?;
            edit.set(
                "/slide[1]/table[1]/tr[2]/tc[2]",
                Props::from_wire([("text", "a\r\nb")]),
            )?;
            edit.add(
                table,
                NewNode::wire("col").prop(Key::wire("text"), "a\r\nb"),
            )?;
            Ok(())
        })
        .unwrap();
    let reopened = eager(&changed.file().to_bytes().unwrap());
    let mut count = 0;
    for cell in reopened.query("tc").unwrap() {
        assert_eq!(
            cell.unwrap().view().text().unwrap().as_deref(),
            Some("a\rb")
        );
        count += 1;
    }
    assert_eq!(count, 6);
}

#[test]
fn existing_literal_lf_is_an_exact_noop() {
    let mut writer = litchi_ppt::writer::Builder::new();
    let slide = writer.add_slide().unwrap();
    let mut grid = litchi_ppt::writer::Table::new(1, 1).unwrap();
    grid.set_cell_text(0, 0, "a\nb").unwrap();
    writer.add_table(slide, 0, 0, grid).unwrap();
    let bytes = writer.build().unwrap().to_bytes().unwrap();
    let file = eager(&bytes);
    for (path, key) in [
        ("/slide[1]/table[1]/tr[1]", "c1"),
        ("/slide[1]/table[1]/tr[1]/tc[1]", "text"),
    ] {
        let same = file.set(path, Props::from_wire([(key, "a\nb")])).unwrap();
        assert!(same.to_bytes().unwrap() == bytes);
    }
}
