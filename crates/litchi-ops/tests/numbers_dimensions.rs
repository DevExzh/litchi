//! Numbers row height and column width through the unified path and selector routes.
#![cfg(feature = "numbers")]

use litchi_core::FileFormat;
use litchi_numbers::{Dimension, Package, Size};
use litchi_ops::batch::{Options, Unsupported};
use litchi_ops::{
    BatchItem, BatchMode, Code, File, ItemResult, Key, PropValue, Props, create, open_bytes, props,
};

const BASIC: &[u8] = include_bytes!("../../../test-data/iwork/numbers/basic.numbers");
const ROW: &str = "/sheet[1]/table[1]/row[2]";
const COL: &str = "/sheet[1]/table[1]/col[2]";

fn sources() -> [File; 2] {
    [
        create(FileFormat::Numbers).unwrap(),
        open_bytes(BASIC.to_vec()).unwrap(),
    ]
}

fn read(file: &File, path: &str, key: &str) -> Option<String> {
    file.get(path)
        .unwrap()
        .view()
        .format()
        .unwrap()
        .find(|p| p.key() == key)
        .map(|p| p.to_string())
}

fn set(
    path: &'static str,
    key: &'static str,
    value: impl Into<PropValue<'static>>,
) -> BatchItem<'static> {
    let mut item = BatchItem::new("set");
    item.path = Some(path.into());
    let mut props = Props::new();
    props.push(Key::wire(key), value.into());
    item.props = Some(props);
    item
}

#[test]
fn explicit_sizes_clear_without_touching_peers_and_undo_exactly() {
    for file in sources() {
        for (path, key, axis) in [
            (ROW, "height", Dimension::Row(1)),
            (COL, "width", Dimension::Column(1)),
        ] {
            let before = file.to_bytes().unwrap();
            let source = Package::from_bytes(&before).unwrap();
            let expected = source
                .edit_table_dimension_size(0, 0, axis)
                .unwrap()
                .set(Size::points(40.25).unwrap())
                .commit()
                .unwrap();
            let result = file
                .edit(|edit| edit.set(path, props! {Key::wire(key)=>40.25}))
                .unwrap();
            let bytes = result.file().to_bytes().unwrap();
            assert_eq!(bytes, expected.package().to_bytes().unwrap());
            let reopened = open_bytes(bytes.clone()).unwrap();
            let value = read(&reopened, path, key).unwrap();
            assert_eq!(value, "40.25pt");
            let same = reopened.set(path, props! {Key::wire(key)=>value}).unwrap();
            assert_eq!(same.to_bytes().unwrap(), bytes);
            let cleared = same
                .set(path, props! {Key::wire(key)=>PropValue::Null})
                .unwrap();
            assert_eq!(read(&cleared, path, key), None);
            assert_eq!(
                result
                    .patch()
                    .inverse()
                    .apply(result.file())
                    .unwrap()
                    .to_bytes()
                    .unwrap(),
                before
            );
        }
    }
}

#[test]
fn native_overrides_and_selection_include_only_the_addressed_axes() {
    let file = open_bytes(BASIC.to_vec()).unwrap();
    assert_eq!(file.query("col[width=98pt]").unwrap().count(), 2);
    assert_eq!(read(&file, COL, "width"), None);
    let changed = file
        .set(
            "/sheet[1]/table[1] > col",
            props! {Key::wire("width")=>"98pt"},
        )
        .unwrap();
    assert_eq!(changed.query("col[width=98pt]").unwrap().count(), 7);
    assert_eq!(read(&changed, ROW, "height"), None);
    let changed = changed
        .set(
            "/Sheet 1/Table 1/row[1]",
            props! {Key::wire("height")=>"1in"},
        )
        .unwrap();
    let all = changed
        .set("/sheet[1]/table[1] > row", props! {Key::wire("height")=>72})
        .unwrap();
    assert_eq!(all.query("row[height=72pt]").unwrap().count(), 22);
    assert_eq!(all.query("col[width=98pt]").unwrap().count(), 7);
}

#[test]
fn both_batch_modes_observe_intermediate_sizes() {
    for file in sources() {
        for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
            let batch = file
                .batch(
                    [
                        set(ROW, "height", 28),
                        set(COL, "width", 143),
                        set(ROW, "height", PropValue::Null),
                        set(COL, "width", PropValue::Null),
                    ],
                    mode,
                )
                .unwrap();
            assert!(
                batch
                    .value()
                    .iter()
                    .all(|r| matches!(r,ItemResult::Applied(a) if a.changed))
            );
            for (path, key) in [(ROW, "height"), (COL, "width")] {
                assert_eq!(read(batch.file(), path, key), None);
            }
            assert_eq!(
                batch
                    .patch()
                    .inverse()
                    .apply(batch.file())
                    .unwrap()
                    .to_bytes()
                    .unwrap(),
                file.to_bytes().unwrap()
            );
        }
    }
}

#[test]
fn warn_skips_the_wrong_axis_key_but_refuses_bad_or_repeated_sizes() {
    let file = create(FileFormat::Numbers).unwrap();
    let warn = Options::new().unsupported(Unsupported::Warn);
    for (key, code) in [
        ("WiDtH", Code::UnsupportedProperty),
        ("HeIgHt", Code::InvalidValue),
    ] {
        for pairs in [
            props! {Key::wire(key)=>32,Key::wire("height")=>41},
            props! {Key::wire("height")=>41,Key::wire(key)=>32},
        ] {
            let mut item = set(ROW, "height", 41);
            item.props = Some(Props::from_props(pairs).unwrap());
            let error = file.apply(item.clone()).unwrap_err();
            assert_eq!(error.code(), code);
            if code == Code::UnsupportedProperty {
                let result = file.apply_with(item.clone(), &warn).unwrap();
                assert_eq!(result.value().warnings[0].property_wire(), Some(key));
                for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
                    let batch = file.batch_with([item.clone()], &warn.mode(mode)).unwrap();
                    assert_eq!(read(batch.file(), ROW, "height").as_deref(), Some("41pt"));
                    assert!(
                        matches!(&batch.value()[0],ItemResult::Applied(a) if a.warnings[0].property_wire()==Some(key))
                    );
                }
            }
        }
    }
    let maximum = file.apply(set(COL, "width", "2147483580emu")).unwrap();
    let shown = read(maximum.file(), COL, "width").unwrap();
    assert!(
        !maximum
            .file()
            .apply(set(COL, "width", shown))
            .unwrap()
            .diagnostics()
            .changed()
    );
    for value in ["-1", "0pt", "bad", "999999999pt", "2147483581emu"] {
        let item = set(COL, "WiDtH", value);
        let error = file.apply_with(item.clone(), &warn).unwrap_err();
        assert_eq!(error.code(), Code::InvalidValue);
        assert_eq!(error.property_wire(), Some("WiDtH"));
        assert!(file.batch_with([item.clone()], &warn).is_err());
        let batch = file
            .batch_with([item], &warn.mode(BatchMode::BestEffort))
            .unwrap();
        assert!(matches!(&batch.value()[0], ItemResult::Failed(e) if e.code()==Code::InvalidValue));
    }
}

#[test]
fn locked_table_accepts_its_current_width_and_warns_on_changes() {
    let package = Package::from_bytes(BASIC).unwrap();
    let mut edit = package.edit_table_lock(0, 0).unwrap();
    edit.lock();
    let bytes = edit.commit().unwrap().package().to_bytes().unwrap();
    let file = open_bytes(bytes.clone()).unwrap();
    let path = "/sheet[1]/table[1]/col[6]";
    let same = file.apply(set(path, "width", 98)).unwrap();
    assert!(!same.diagnostics().changed());
    let item = set(path, "WiDtH", 120);
    let error = file.apply(&item).unwrap_err();
    assert_eq!(error.code(), Code::UnsupportedProperty);
    assert_eq!(error.property_wire(), Some("WiDtH"));
    for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
        let batch = file
            .batch_with(
                [&item],
                &Options::new().mode(mode).unsupported(Unsupported::Warn),
            )
            .unwrap();
        assert!(
            matches!(&batch.value()[0], ItemResult::Applied(a) if !a.changed && a.warnings[0].property_wire()==Some("WiDtH"))
        );
        assert_eq!(batch.file().to_bytes().unwrap(), bytes);
    }
}
