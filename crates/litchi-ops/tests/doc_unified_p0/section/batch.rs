//! Settings share one reversible edit while preserving per-item outcomes.

use super::{FIRST, create, open_bytes, prop, reopen};
use litchi_core::FileFormat;
use litchi_ops::{
    BatchItem, BatchMode, Code, ItemResult, Props,
    batch::{Options, SourceLimits, Unsupported, from_bytes},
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
        for previous in [first, last] {
            check_repeats(&file, FIRST, key, previous, last, true);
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

/// Read a JSON object containing both assignments. An intermediate map
/// would collapse the keys before the DOC adapter ever sees them.
fn check_repeats(file: &litchi_ops::File, path: &str, key: &str, a: &str, b: &str, legacy: bool) {
    let input =
        format!(r#"[{{"command":"set","path":"{path}","props":{{"{key}":"{a}","{key}":"{b}"}}}}]"#);
    let mut items = from_bytes(input.as_bytes(), &SourceLimits::default()).unwrap();
    assert_eq!(items[0].props.as_ref().unwrap().len(), 2);
    let conflict = !legacy && a != b;
    let expected = if conflict {
        // The warning skips the conflicting property as a whole.
        let (other, value) = match (path, key) {
            (FIRST, _) => ("titlePage", "true"),
            ("/", "title") => ("author", "Kept"),
            _ => ("title", "Kept"),
        };
        items[0]
            .props
            .as_mut()
            .unwrap()
            .push(litchi_ops::Key::wire(other), value);
        file.set(path, Props::from_wire([(other, value)])).unwrap()
    } else {
        file.set(path, Props::from_wire([(key, b)])).unwrap()
    };
    let expected = expected.to_bytes().unwrap();
    for policy in [Unsupported::Refuse, Unsupported::Warn] {
        let options = Options::new().unsupported(policy);
        let single = file.apply_with(&items[0], &options);
        let batch = file.batch_with(&items, &options);
        if conflict && policy == Unsupported::Refuse {
            for e in [single.unwrap_err(), batch.unwrap_err()] {
                assert_eq!(e.code(), Code::UnsupportedProperty, "{key}");
                assert_eq!(e.property_wire(), Some(key));
                assert!(e.message().contains("differ"), "{key}");
            }
            continue;
        }
        let single = single.unwrap();
        let batch = batch.unwrap();
        assert!(
            single.file().to_bytes().unwrap() == expected,
            "single {key}"
        );
        assert!(batch.file().to_bytes().unwrap() == expected, "batch {key}");
        let ItemResult::Applied(row) = &batch.value()[0] else {
            panic!("failed {key}")
        };
        for result in [single.value(), row] {
            assert_eq!(result.warnings.len(), usize::from(conflict), "{key}");
            if conflict {
                assert_eq!(result.warnings[0].property_wire(), Some(key));
                assert!(result.warnings[0].message().contains("differ"));
            }
        }
    }
}

#[test]
fn section_ranges_and_typed_repeats() {
    let doc = create(FileFormat::Doc).unwrap();
    for (key, bad, good) in [
        ("columns", "45", "44"),
        ("marginTop", "22in", "1583.25pt"),
        ("marginBottom", "-1583.3pt", "-1583.25pt"),
    ] {
        let err = doc.set(FIRST, Props::from_wire([(key, bad)])).unwrap_err();
        assert_eq!(
            (err.code(), err.property_wire()),
            (Code::InvalidValue, Some(key))
        );
        doc.set(FIRST, Props::from_wire([(key, good)])).unwrap();
    }
    for (path, key, a, b) in [
        (FIRST, "paperSrc.first", "04", "4"),
        (FIRST, "formProt", "true", "1"),
        ("/", "mirrorMargins", "1", "true"),
    ] {
        let once = doc.set(path, Props::from_wire([(key, a)])).unwrap();
        for pair in [[(key, a), (key, b)], [(key, b), (key, a)]] {
            let twice = doc.set(path, Props::from_wire(pair)).unwrap();
            assert!(twice.to_bytes().unwrap() == once.to_bytes().unwrap());
        }
    }
}

#[test]
fn new_section_and_document_keys_accept_only_equal_repeats() {
    let doc = create(FileFormat::Doc).unwrap();
    let section = [
        ("pgBorders", "box", "none"),
        ("pgBorders.top", "single;8", "double;8"),
        ("pgBorders.left", "single;8", "double;8"),
        ("pgBorders.bottom", "single;8", "double;8"),
        ("pgBorders.right", "single;8", "double;8"),
        ("pgBorders.offsetFrom", "page", "text"),
        ("pgBorders.zOrder", "back", "front"),
        ("pgBorders.display", "firstPage", "notFirstPage"),
        ("lineNumbers", "continuous", "restartPage"),
        ("lineNumberCountBy", "5", "7"),
        ("lineNumberDistance", "170", "220"),
        ("paperSrc.first", "3", "4"),
        ("paperSrc.other", "5", "6"),
        ("textDirection", "tbRl", "btLr"),
        ("formProt", "true", "false"),
        ("footnotePr.pos", "beneath", "pageBottom"),
        ("footnotePr.numRestart", "eachSect", "eachPage"),
        ("footnotePr.numStart", "4", "5"),
        ("footnotePr.numFmt", "upperLetter", "lowerLetter"),
        ("endnotePr.pos", "docEnd", "sectEnd"),
        ("endnotePr.numRestart", "eachSect", "continuous"),
        ("endnotePr.numStart", "5", "8"),
        ("endnotePr.numFmt", "upperRoman", "decimal"),
    ];
    let root = [
        ("title", "Plan", "Review"),
        ("author", "Writer", "Editor"),
        ("subject", "Budget", "Roadmap"),
        ("description", "Draft", "Final"),
        ("keywords", "a, b", "c, d"),
        ("category", "One", "Two"),
        ("lastModifiedBy", "Pat", "Sam"),
        ("revisionNumber", "7", "8"),
        ("created", "2025-04-03T12:34:56Z", "2025-04-04T12:34:56Z"),
        ("modified", "2025-04-03T12:34:56Z", "2025-04-04T12:34:56Z"),
        ("extended.application", "Word", "Other"),
        ("extended.company", "Firm", "Company"),
        ("extended.manager", "Lead", "Head"),
        ("extended.template", "Normal.dot", "Plan.dot"),
        ("mirrorMargins", "true", "false"),
        ("autoHyphenation", "true", "false"),
        ("evenAndOddHeaders", "true", "false"),
        ("defaultTabStop", "360", "480"),
        ("docGrid.type", "lines", "snapToChars"),
        ("docGrid.linePitch", "360", "480"),
        ("docGrid.charSpace", "400", "-300"),
    ];
    for (path, entries) in [(FIRST, &section[..]), ("/", &root[..])] {
        for &(key, a, b) in entries {
            check_repeats(&doc, path, key, a, a, false);
            check_repeats(&doc, path, key, a, b, false);
        }
    }
}

#[test]
fn repeated_names_ignore_case_and_diagnose_the_conflicting_spelling() {
    let doc = create(FileFormat::Doc).unwrap();
    for (path, key, spelling) in [
        ("/", "title", "TiTle"),
        (FIRST, "paperSrc.first", "PAPERSRC.First"),
    ] {
        let pair = Props::from_wire([(key, "4"), (spelling, "4")]);
        let once = doc.set(path, Props::from_wire([(key, "4")])).unwrap();
        assert!(doc.set(path, pair).unwrap().to_bytes().unwrap() == once.to_bytes().unwrap());
        let triple = Props::from_wire([(key, "4"), (spelling, "5"), (key, "4")]);
        let error = doc.set(path, triple).unwrap_err();
        assert_eq!(error.property_wire(), Some(spelling));
        assert_eq!(error.code(), Code::UnsupportedProperty);
    }
}

#[test]
fn grid_numbers_outside_binary_word_keep_the_other_settings_in_warning_mode() {
    let doc = create(FileFormat::Doc).unwrap();
    for (path, key, value, range) in [
        ("/", "DocGrid.linePitch", "40000", "1 through 31680"),
        (
            "/",
            "docGrid.CHARSpace",
            "9999999",
            "-670925 through 6488064",
        ),
        (
            "/",
            "docGrid.charSpace",
            "-670926",
            "-670925 through 6488064",
        ),
        (FIRST, "LineNumberDistance", "40000", "DOC section field"),
    ] {
        let (good, input) = if path == "/" {
            ("title", "Kept")
        } else {
            ("titlePage", "true")
        };
        let item = set(path, &[(key, value), (good, input)]);
        let error = doc.apply(&item).unwrap_err();
        assert_eq!(error.code(), Code::UnsupportedProperty);
        assert_eq!(error.property_wire(), Some(key));
        assert!(error.message().contains(range));
        let saved = doc
            .apply_with(&item, &Options::new().unsupported(Unsupported::Warn))
            .unwrap();
        assert_eq!(prop(saved.file(), path, good).as_deref(), Some(input));
        assert_eq!(saved.value().warnings[0].property_wire(), Some(key));
    }
    for (key, range) in [
        ("defaultTabStop", "0 through 32767"),
        ("docGrid.linePitch", "1 through 31680"),
        ("docGrid.charSpace", "-670925 through 6488064"),
    ] {
        let e = doc.apply(set("/", &[(key, "nonsense")])).unwrap_err();
        assert_eq!(e.code(), Code::InvalidValue);
        assert!(e.message().contains(range));
    }
}

#[test]
fn protected_settings_keep_authorization_suggestions() {
    let bytes = include_bytes!(
        "../../../../../test-data/microsoft-office/word/word-document-protection.doc"
    );
    let doc = open_bytes(bytes.to_vec()).unwrap();
    for (path, key, v) in [(FIRST, "titlePage", "true"), ("/", "title", "New")] {
        let e = doc.apply(set(path, &[(key, v)])).unwrap_err();
        assert_eq!(e.code(), Code::UnsupportedProperty);
        assert_eq!(e.property_wire(), Some(key));
        assert_eq!(
            e.suggestion(),
            Some("authorize the protected edit explicitly")
        );
    }
}

#[test]
fn warned_section_add_keeps_the_break_and_uses_the_staged_layout() {
    let doc = create(FileFormat::Doc).unwrap();
    let commands = from_bytes(
        br#"[
        {"command":"set","path":"/section[1]","props":{"marginLeft":"32pt"}},
        {"command":"add","parent":"/body","type":"section","props":{"Columns":"45","titlePage":true}},
        {"command":"set","path":"/section[1]","props":{"titlePage":true}},
        {"command":"set","path":"/body/section[1]","props":{"marginLeft":"42pt"}}
        ]"#,
        &SourceLimits::default(),
    )
    .unwrap();
    for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
        let commit = doc
            .batch_with(
                &commands,
                &Options::new().mode(mode).unsupported(Unsupported::Warn),
            )
            .unwrap();
        let ItemResult::Applied(item) = &commit.value()[1] else {
            panic!("expected a section break with a warning");
        };
        assert!(item.changed);
        assert_eq!(item.warnings[0].item(), Some(1));
        assert_eq!(item.warnings[0].property_wire(), Some("Columns"));
        let saved = reopen(commit.file());
        assert_eq!(prop(&saved, FIRST, "marginLeft").as_deref(), Some("32pt"));
        assert_eq!(prop(&saved, FIRST, "titlePage").as_deref(), Some("true"));
        assert_eq!(
            prop(&saved, "/section[2]", "marginLeft").as_deref(),
            Some("42pt")
        );
        assert_eq!(prop(&saved, "/section[2]", "titlePage"), None);
    }
}
