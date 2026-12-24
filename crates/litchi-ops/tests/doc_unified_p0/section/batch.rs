//! Settings share one reversible edit while preserving per-item outcomes.

use super::{FIRST, create, open_bytes, prop, reopen};
use litchi_core::FileFormat;
use litchi_ops::{
    BatchItem, BatchMode, Code, ItemResult, Props,
    batch::{Options, Unsupported},
};

fn set(path: &'static str, entries: &[(&'static str, &'static str)]) -> BatchItem<'static> {
    let mut item = BatchItem::new("set");
    item.path = Some(path.into());
    item.props = Some(Props::from_wire(entries.iter().copied()));
    item
}

#[test]
fn ordered_settings_share_one_pair_of_endpoints_and_undo_exactly() {
    let doc = create(FileFormat::Doc)
        .unwrap()
        .set("/", Props::from_wire([("title", "Original")]))
        .unwrap();
    let first = set(
        "/",
        &[
            ("title", "Draft"),
            ("mirrorMargins", "true"),
            ("docGrid.type", "lines"),
        ],
    );
    let border = set(
        FIRST,
        &[
            ("pgBorders", "box"),
            ("pgBorders.offsetFrom", "page"),
            ("footnotePr.numRestart", "eachPage"),
        ],
    );
    let items = [
        first.clone(),
        first,
        border.clone(),
        border,
        set(
            "/",
            &[
                ("title", "Original"),
                ("mirrorMargins", "false"),
                ("docGrid.type", "default"),
            ],
        ),
        set(
            FIRST,
            &[
                ("pgBorders.zOrder", "back"),
                ("footnotePr.numRestart", "continuous"),
            ],
        ),
        set(FIRST, &[("footnotePr.numStart", "4")]),
    ];
    let mut sequential = doc.clone();
    for item in &items {
        sequential = sequential.apply(item).unwrap().into_file();
    }
    for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
        let commit = doc.batch(&items, mode).unwrap();
        assert_eq!(commit.diagnostics().commits(), 1);
        assert_eq!(commit.diagnostics().operations(), items.len());
        let saved = reopen(commit.file());
        for (r, changed) in commit
            .value()
            .iter()
            .zip([true, false, true, false, true, true, true])
        {
            assert!(
                matches!(r,ItemResult::Applied(v) if v.changed==changed),
                "{r:?}"
            );
        }
        for item in &items {
            let path = item.path.as_ref().unwrap();
            for (k, _) in item.props.as_ref().unwrap().iter() {
                assert_eq!(
                    prop(&saved, path, k.as_str()),
                    prop(&sequential, path, k.as_str()),
                    "{k}"
                );
            }
        }
        assert_eq!(
            commit
                .patch()
                .inverse()
                .apply(&saved)
                .unwrap()
                .to_bytes()
                .unwrap(),
            doc.to_bytes().unwrap()
        );
    }
}

#[test]
fn distinct_section_layouts_share_a_directory_and_leave_other_values_untouched() {
    let bytes =
        include_bytes!("../../../../../test-data/poi/test-data/document/Bug53453Section.doc");
    let doc = open_bytes(bytes.to_vec()).unwrap();
    let second = "/section[2]";
    let items = [
        set(FIRST, &[("lineNumberCountBy", "7")]),
        set("/", &[("docGrid.linePitch", "401")]),
        set(second, &[("lineNumberCountBy", "8")]),
        set(FIRST, &[("lineNumberDistance", "150")]),
    ];
    let commit = doc.batch(&items, BatchMode::Atomic).unwrap();
    assert_eq!(commit.diagnostics().commits(), 1);
    let saved = reopen(commit.file());
    assert_eq!(
        prop(&saved, FIRST, "lineNumberCountBy").as_deref(),
        Some("7")
    );
    assert_eq!(
        prop(&saved, second, "lineNumberCountBy").as_deref(),
        Some("8")
    );
    assert_eq!(
        prop(&saved, "/", "docGrid.linePitch").as_deref(),
        Some("401")
    );
    assert_eq!(
        commit
            .patch()
            .inverse()
            .apply(&saved)
            .unwrap()
            .to_bytes()
            .unwrap(),
        bytes
    );
}

#[test]
fn a_failed_assignment_keeps_its_wire_index_and_cannot_leak_into_the_prefix() {
    let doc = create(FileFormat::Doc).unwrap();
    let items = [
        set("/", &[("title", "Good")]),
        set(FIRST, &[("lineNumberCountBy", "7")]),
        set("/", &[("title", "Bad"), ("modified", "nonsense")]),
        set(FIRST, &[("columns", "46")]),
        set(FIRST, &[("columns", "2")]),
        set("/", &[("subject", "Tail")]),
    ];
    let err = doc.batch(&items, BatchMode::Atomic).unwrap_err();
    assert_eq!(err.item(), Some(2));
    assert_eq!(err.code(), Code::InvalidValue);
    assert_eq!(
        doc.batch(&items[3..], BatchMode::Atomic)
            .unwrap_err()
            .item(),
        Some(0)
    );
    let commit = doc.batch(&items, BatchMode::BestEffort).unwrap();
    for i in [2, 3] {
        assert!(matches!(&commit.value()[i],ItemResult::Failed(err) if err.item()==Some(i)));
    }
    assert_eq!(prop(commit.file(), "/", "title").as_deref(), Some("Good"));
    assert_eq!(prop(commit.file(), "/", "subject").as_deref(), Some("Tail"));
    assert_eq!(prop(commit.file(), FIRST, "columns").as_deref(), Some("2"));
}

#[test]
fn unsupported_settings_keep_their_spelling_and_the_valid_assignments_around_them() {
    let doc = create(FileFormat::Doc).unwrap();
    let items = [
        set(FIRST, &[("footnotePr.numRestart", "eachPage")]),
        set("/", &[("title", "One")]),
        set(
            FIRST,
            &[("FOOTnotePr.numStart", "9"), ("lineNumberCountBy", "7")],
        ),
        set("/", &[("title", "Two")]),
        set(FIRST, &[("lineNumberDistance", "500")]),
    ];
    for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
        let commit = doc
            .batch_with(
                &items,
                &Options::new().mode(mode).unsupported(Unsupported::Warn),
            )
            .unwrap();
        let ItemResult::Applied(item) = &commit.value()[2] else {
            panic!("expected a warning")
        };
        assert_eq!(item.warnings[0].item(), Some(2));
        assert_eq!(
            item.warnings[0].property_wire(),
            Some("FOOTnotePr.numStart")
        );
        assert_eq!(
            prop(commit.file(), FIRST, "lineNumberCountBy").as_deref(),
            Some("7")
        );
        assert_eq!(prop(commit.file(), "/", "title").as_deref(), Some("Two"));
    }
}

#[test]
fn settings_near_the_item_limit_do_not_retain_one_snapshot_each() {
    let doc = create(FileFormat::Doc).unwrap();
    let items = (0..10000).map(|n| {
        if n % 2 == 0 {
            set("/", &[("title", "One"), ("mirrorMargins", "true")])
        } else {
            set(FIRST, &[("lineNumberCountBy", "7")])
        }
    });
    let changed = doc.batch(items, BatchMode::Atomic).unwrap();
    assert_eq!(changed.diagnostics().commits(), 1);
    assert_eq!(changed.value().len(), 10000);
    assert!(changed.diagnostics().snapshot_bytes() < 1024 * 1024);
}

#[test]
fn existing_page_setup_keys_keep_the_last_assignment() {
    let file = create(FileFormat::Doc).unwrap();
    for (key, first, last) in [
        ("type", "nextPage", "continuous"),
        ("pageWidth", "10cm", "12cm"),
        ("pageHeight", "22cm", "24cm"),
        ("orientation", "portrait", "landscape"),
        ("marginTop", "1cm", "2cm"),
        ("marginBottom", "1cm", "2cm"),
        ("marginLeft", "1cm", "2cm"),
        ("marginRight", "1cm", "2cm"),
        ("marginHeader", "1cm", "2cm"),
        ("marginFooter", "1cm", "2cm"),
        ("marginGutter", "1cm", "2cm"),
        ("columns", "2", "3"),
        ("columnSpace", "1cm", "2cm"),
        ("columns.separator", "false", "true"),
        ("titlePage", "false", "true"),
        ("pageNumFmt", "decimal", "lowerRoman"),
        ("pageStart", "2", "3"),
        ("direction", "ltr", "rtl"),
        ("rtlGutter", "false", "true"),
        ("vAlign", "center", "bottom"),
    ] {
        let expected = file
            .set(FIRST, Props::from_wire([(key, last)]))
            .unwrap()
            .to_bytes()
            .unwrap();
        for previous in [first, last] {
            let item = set(FIRST, &[(key, previous), (key, last)]);
            let commit = file
                .apply_with(&item, &Options::new().unsupported(Unsupported::Warn))
                .unwrap();
            assert!(commit.value().warnings.is_empty(), "{key}");
            assert!(commit.file().to_bytes().unwrap() == expected, "{key}");
        }
    }
}

#[test]
fn cancelled_metadata_changes_still_require_permission_for_each_item() {
    let bytes = include_bytes!(
        "../../../../../test-data/microsoft-office/word/word-document-protection.doc"
    );
    let doc = open_bytes(bytes.to_vec()).unwrap();
    let author = prop(&doc, "/", "author").unwrap();
    let mut restore = BatchItem::new("set");
    restore.path = Some("/".into());
    restore.props = Some(Props::from_wire([("author", author)]));
    let items = [set("/", &[("author", "Temporary author")]), restore];
    let error = doc.batch(&items, BatchMode::Atomic).unwrap_err();
    assert_eq!(error.item(), Some(0));
    assert_eq!(error.code(), Code::UnsupportedProperty);
    for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
        let commit = doc
            .batch_with(
                &items,
                &Options::new().mode(mode).unsupported(Unsupported::Warn),
            )
            .unwrap();
        let ItemResult::Applied(first) = &commit.value()[0] else {
            panic!("expected a warning")
        };
        assert_eq!(first.warnings[0].property_wire(), Some("author"));
        assert!(!first.changed);
        assert_eq!(commit.file().to_bytes().unwrap(), bytes);
    }
}

#[test]
fn a_publication_limit_reports_the_oversized_assignment_in_both_modes() {
    use litchi_ops::{EditOptions, transaction::SemanticLimits};
    let file = create(FileFormat::Doc).unwrap();
    let before = file.to_bytes().unwrap();
    let mut large = BatchItem::new("set");
    large.path = Some("/".into());
    large.props = Some(Props::from_wire([("title", "x".repeat(256 * 1024))]));
    let items = [
        set(FIRST, &[("lineNumberCountBy", "5")]),
        set("/", &[("author", "Writer")]),
        large,
    ];
    let limits = SemanticLimits::builder()
        .max_snapshot_bytes(192 * 1024)
        .unwrap()
        .build()
        .unwrap();
    let options = EditOptions::new().semantic_limits(limits);
    for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
        let error = file.batch_with_options(&items, mode, options).unwrap_err();
        assert_eq!(error.item(), Some(2));
        assert_eq!(error.code(), Code::LimitExceeded);
        assert_eq!(file.to_bytes().unwrap(), before);
    }
}
