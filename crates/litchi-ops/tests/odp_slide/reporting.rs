//! Per-command outcomes for shared slide styles.
use super::{FIRST, FLAT, SECOND, check, presentations};
use litchi_ops::{Key, props};

#[test]
fn batch_reports_effective_slide_changes_in_order() {
    use litchi_ops::{BatchItem, BatchMode, ItemResult, Props};

    let set = |path, props| {
        let mut item = BatchItem::new("set");
        item.path = Some(std::borrow::Cow::Borrowed(path));
        item.props = Some(props);
        item
    };
    let hidden = |value| Props::from_props(props! { Key::wire("hidden") => value }).unwrap();
    let file = litchi_ops::create(litchi_core::FileFormat::Odp).unwrap();
    let noop = file
        .batch([set(FIRST, hidden(false))], BatchMode::Atomic)
        .unwrap();
    assert!(!noop.diagnostics().changed());
    assert_eq!(file.to_bytes().unwrap(), noop.file().to_bytes().unwrap());
    assert!(matches!(&noop.value()[0], ItemResult::Applied(result) if !result.changed));

    for file in presentations(FLAT) {
        for mixed in [
            Props::from_wire([("hidden", "false"), ("advanceTime", "1000")]),
            Props::from_wire([("advanceTime", "1000"), ("hidden", "false")]),
        ] {
            let batch = file
                .batch(
                    [
                        set(FIRST, hidden(false)),
                        set(SECOND, hidden(true)),
                        set(SECOND, hidden(true)),
                        set(SECOND, hidden(false)),
                        set(FIRST, mixed),
                        set(
                            FIRST,
                            Props::from_wire([("advanceTime", "1000"), ("name", "One")]),
                        ),
                    ],
                    BatchMode::Atomic,
                )
                .unwrap();
            let changed: Vec<_> = batch
                .value()
                .iter()
                .map(|result| {
                    let ItemResult::Applied(item) = result else {
                        panic!("set failed")
                    };
                    item.changed
                })
                .collect();
            assert_eq!(changed, [false, true, false, true, true, false]);
            check(batch.file(), FIRST, "advanceTime", "1000");
            check(batch.file(), SECOND, "hidden", "false");
        }
    }
}
