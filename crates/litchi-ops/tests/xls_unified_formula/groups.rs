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
        let error = book.remove(cell.as_str()).unwrap_err();
        assert_eq!(error.code(), Code::UnsupportedCapability);
        assert!(error.message().starts_with("remove the entire"));
        assert!(error.message().contains(range));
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

#[test]
fn partial_group_warnings_leave_the_formatting_in_either_order() {
    use litchi_ops::batch::{Options, Unsupported};
    let book = open_owner(GROUPS, false);
    for (path, content) in [
        ("/Sheet1/C5", ("VaLuE", "9")),
        ("/Sheet1/J5", ("ClEaR", "true")),
    ] {
        let bold = ("font.bold", "true");
        for keys in [[content, bold], [bold, content]] {
            let mut item = BatchItem::new("set");
            item.path = Some(path.into());
            item.props = Some(Props::from_wire(keys));
            for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
                let options = Options::new().mode(mode).unsupported(Unsupported::Warn);
                let commit = book
                    .batch_with(std::slice::from_ref(&item), &options)
                    .unwrap();
                let litchi_ops::ItemResult::Applied(applied) = &commit.value()[0] else {
                    panic!("the formatting should be applied");
                };
                assert_eq!(applied.warnings.len(), 1);
                assert_eq!(applied.warnings[0].property_wire(), Some(content.0));
                assert_eq!(text(commit.file(), path), text(&book, path));
                assert_eq!(
                    property(commit.file(), path, "font.bold").as_deref(),
                    Some("true")
                );
            }
        }
    }
}

#[test]
fn separate_scalar_edits_to_formulas_share_a_single_snapshot() {
    for eager in [false, true] {
        let book = open_owner(SHARED, eager);
        let commit = book
            .edit(|tx| {
                tx.set("/sheet[1]/B2", props! {Key::wire("value")=>2})?;
                tx.remove("/sheet[1]/B3")?;
                tx.set("/sheet[1]/B4", props! {Key::wire("clear")=>true})?;
                tx.remove("/sheet[1]/B5")
            })
            .unwrap();
        assert_eq!(commit.diagnostics().commits(), 1);
        assert_eq!(commit.diagnostics().operations(), 4);
        assert_eq!(text(commit.file(), "/sheet[1]/B2"), "2");
        for row in 2..=5 {
            assert!(property(commit.file(), &format!("/sheet[1]/B{row}"), "formula").is_none());
        }
        let peer = "/sheet[1]/B6";
        assert_eq!(
            property(commit.file(), peer, "formula"),
            property(&book, peer, "formula")
        );
        assert_eq!(
            commit
                .patch()
                .inverse()
                .apply(commit.file())
                .unwrap()
                .to_bytes()
                .unwrap(),
            SHARED
        );
    }
}
