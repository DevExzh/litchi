use super::{FileFormat, PREFS, open, props, same, set, wire_entries};
#[test]
fn metadata_and_print_options_share_one_reversible_edit() {
    use litchi_ops::{BatchItem, BatchMode, Props};
    for file in [litchi_ops::create(FileFormat::Ppt).unwrap(), open(PREFS)] {
        let bytes = file.to_bytes().unwrap();
        for args in [
            ["title=Test", "firstSlideNum=7", "print.what=notes"],
            ["print.what=notes", "firstSlideNum=7", "title=Test"],
        ] {
            let change = file
                .edit(|tx| tx.set("/", wire_entries(&args[..])))
                .unwrap();
            let updated = change.file();
            let values = props(updated, "/");
            for (k, v) in [
                ("title", "Test"),
                ("firstSlideNum", "7"),
                ("print.what", "notes"),
                ("print.colorMode", "color"),
                ("print.hiddenSlides", "true"),
                ("print.scaleToFitPaper", "true"),
                ("print.frameSlides", "false"),
            ] {
                assert_eq!(values[k], v);
            }
            same(updated, "/", &args);
            assert!(
                change
                    .patch()
                    .inverse()
                    .apply(updated)
                    .unwrap()
                    .to_bytes()
                    .unwrap()
                    == bytes
            );
            let item = |title: &'static str, setting: &'static str| {
                let mut i = BatchItem::new("set");
                i.path = Some("/".into());
                i.props = Some(Props::from_wire([
                    ("title", title),
                    ("print.frameSlides", setting),
                ]));
                i
            };
            for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
                let batch = updated
                    .batch([item("Another", "true"), item("Test", "false")], mode)
                    .unwrap();
                assert_eq!(props(batch.file(), "/"), values);
            }
        }
        let first = set(&file, "/", &["print.frameSlides=true"]);
        let updated = set(&first, "/", &["print.what=notes"]);
        assert_eq!(props(&updated, "/")["print.frameSlides"], "true");
    }
}

#[test]
fn partial_print_settings_replay_with_all_defaults() {
    use litchi_ops::BatchMode;
    let new = litchi_ops::create(FileFormat::Ppt).unwrap();
    let file = set(&new, "/", &["title=Tea", "print.frameSlides=true"]);
    let dump = file.dump().unwrap();
    for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
        let copy = new.batch(dump.items(), mode).unwrap();
        assert_eq!(props(copy.file(), "/"), props(&file, "/"));
    }
}

#[test]
fn preferences_distinguish_missing_records_from_invalid_values() {
    use litchi_ops::{
        BatchItem, Code, Props,
        batch::{Options, Unsupported},
    };
    let file = litchi_ops::create(FileFormat::Ppt).unwrap();
    let mut item = BatchItem::new("set");
    item.path = Some("/".into());
    let warn = Options::new().unsupported(Unsupported::Warn);
    item.props = Some(Props::from_wire([("ShOw.Loop", "true"), ("title", "Kept")]));
    let change = file.apply_with(&item, &warn).unwrap();
    assert_eq!(
        change.value().warnings[0].property_wire(),
        Some("ShOw.Loop")
    );
    assert_eq!(props(change.file(), "/")["title"], "Kept");
    item.props = Some(Props::from_wire([
        ("PrInt.WhAT", "invalid"),
        ("title", "Discard"),
    ]));
    let error = file.apply_with(&item, &warn).unwrap_err();
    assert_eq!(error.code(), Code::InvalidValue);
    assert_eq!(error.property_wire(), Some("PrInt.WhAT"));
}
