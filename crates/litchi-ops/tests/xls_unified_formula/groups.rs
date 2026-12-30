//! Formula groups in Excel's BIFF8 workbooks.

use super::{open_owner, property, text};
use litchi_core::FileFormat;
use litchi_ops::{BatchItem, BatchMode, Code, Key, Props, create, props};

const SHARED: &[u8] =
    include_bytes!("../../../../test-data/poi/test-data/spreadsheet/SharedFormulaTest.xls");
const GROUPS: &[u8] =
    include_bytes!("../../../../test-data/microsoft-office/excel/excel-formula-owners.xls");

#[test]
fn editing_shared_members_preserves_the_other_formulas_and_results() {
    for eager in [false, true] {
        let book = open_owner(SHARED, eager);
        let anchor = "/sheet[1]/B2";
        let old = property(&book, anchor, "formula").unwrap();
        let same = book
            .set(anchor, props! {Key::wire("formula")=>old.as_str()})
            .unwrap();
        assert_eq!(same.to_bytes().unwrap(), SHARED);
        for path in [anchor, "/sheet[1]/B5", "/sheet[1]/B8"] {
            let changed = book
                .edit(|e| e.set(path, props! {Key::wire("formula")=>"42"}))
                .unwrap();
            assert_eq!(
                property(changed.file(), path, "formula").as_deref(),
                Some("42")
            );
            for other in [
                anchor,
                "/sheet[1]/B3",
                "/sheet[1]/B5",
                "/sheet[1]/B8",
                "/sheet[1]/B12",
            ] {
                if path == other {
                    continue;
                }
                for key in ["formula", "cachedValue"] {
                    let before = property(&book, other, key).unwrap();
                    assert_eq!(property(changed.file(), other, key), Some(before));
                }
            }
            assert_eq!(
                changed
                    .patch()
                    .inverse()
                    .apply(changed.file())
                    .unwrap()
                    .to_bytes()
                    .unwrap(),
                SHARED
            );
        }
        let mut replace = BatchItem::new("set");
        replace.path = Some("/sheet[1]/B5".into());
        replace.props = Some(Props::new().with(Key::wire("value"), "changed"));
        let mut remove = BatchItem::new("remove");
        remove.path = Some(anchor.into());
        for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
            let batch = book.batch([replace.clone(), remove.clone()], mode).unwrap();
            assert_eq!(text(batch.file(), anchor), "");
            assert_eq!(text(batch.file(), "/sheet[1]/B5"), "changed");
            let peer = "/sheet[1]/B3";
            let formula = property(&book, peer, "formula").unwrap();
            assert_eq!(
                property(batch.file(), peer, "formula").as_ref(),
                Some(&formula)
            );
            let dump = batch.file().dump().unwrap();
            let replay = create(FileFormat::Xls)
                .unwrap()
                .batch(dump.items(), mode)
                .unwrap();
            assert_eq!(property(replay.file(), peer, "formula"), Some(formula));
        }
    }
}

#[test]
fn array_and_what_if_outputs_must_be_edited_together() {
    let book = open_owner(GROUPS, false);
    for (member, range) in [("C5", "C4:C7"), ("J5", "J4:J7"), ("N5", "M4:P7")] {
        let cell = format!("/Sheet1/{member}");
        let area = format!("/Sheet1/{range}");
        for key in ["VaLuE", "FoRmUlA"] {
            let e = book
                .set(cell.as_str(), props! {Key::wire(key)=>"7"})
                .unwrap_err();
            assert_eq!(e.code(), Code::UnsupportedProperty);
            assert_eq!(e.property_wire(), Some(key));
            assert!(e.message().contains(range), "{e}");
        }
        assert!(
            book.remove(cell.as_str())
                .unwrap_err()
                .message()
                .contains(range)
        );
        let changed = book
            .set(area.as_str(), props! {Key::wire("value")=>"new"})
            .unwrap();
        assert_eq!(text(&changed, &cell), "new");
        let cleared = book.edit(|e| e.remove(area.as_str())).unwrap();
        assert_eq!(text(cleared.file(), &cell), "");
        assert_eq!(
            cleared
                .patch()
                .inverse()
                .apply(cleared.file())
                .unwrap()
                .to_bytes()
                .unwrap(),
            GROUPS
        );
    }
}
