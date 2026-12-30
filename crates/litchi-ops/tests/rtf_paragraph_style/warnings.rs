//! Unsupported properties can be removed independently of malformed values.
use super::{P, value};
use litchi_ops::batch::{Options, Unsupported};
use litchi_ops::{BatchItem, BatchMode, Code, ItemResult, Key, Props, open_bytes};

const PLAIN: &[u8] = br"{\rtf1\pard A\par B\par}";

fn set(path: &'static str, properties: &[(&'static str, &'static str)]) -> BatchItem<'static> {
    let mut item = BatchItem::new("set");
    item.path = Some(path.into());
    item.props = Some(properties.iter().map(|&(k, v)| (Key::wire(k), v)).collect());
    item
}

fn check(
    source: &[u8],
    path: &'static str,
    keep: (&'static str, &'static str),
    skip: (&'static str, &'static str),
) {
    let file = open_bytes(source).unwrap();
    let item = set(path, &[keep, skip]);
    let strict = file.apply(&item).unwrap_err();
    assert_eq!(
        strict.code(),
        Code::UnsupportedProperty,
        "{skip:?} {strict}"
    );
    assert_eq!(strict.property_wire(), Some(skip.0));
    assert_eq!(file.to_bytes().unwrap(), source);
    let expected = file
        .apply(set(path, &[keep]))
        .unwrap()
        .file()
        .to_bytes()
        .unwrap();
    let warn = Options::new().unsupported(Unsupported::Warn);
    let single = file.apply_with(&item, &warn).unwrap();
    assert_eq!(single.value().warnings.len(), 1);
    assert_eq!(single.value().warnings[0].property_wire(), Some(skip.0));
    assert_eq!(single.file().to_bytes().unwrap(), expected);
    for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
        let commit = file.batch_with([&item], &warn.mode(mode)).unwrap();
        let ItemResult::Applied(applied) = &commit.value()[0] else {
            panic!("failed {skip:?}")
        };
        assert_eq!(applied.warnings.len(), 1);
        assert_eq!(applied.warnings[0].code(), Code::UnsupportedProperty);
        assert_eq!(applied.warnings[0].property_wire(), Some(skip.0));
        assert_eq!(applied.warnings[0].item(), Some(0));
        assert_eq!(commit.file().to_bytes().unwrap(), expected);
        assert_eq!(
            commit
                .patch()
                .inverse()
                .apply(commit.file())
                .unwrap()
                .to_bytes()
                .unwrap(),
            source
        );
    }
}

#[test]
fn reduced_run_assignments_stay_in_one_commit() {
    let file = open_bytes(PLAIN).unwrap();
    let options = Options::new().unsupported(Unsupported::Warn);
    for key in ["kern", "bold"] {
        let items = ["/body/p[1]/r[1]", "/body/p[2]/r[1]"].map(|path| {
            set(
                path,
                &[
                    ("Unknown", "1"),
                    (key, if key == "kern" { "20" } else { "true" }),
                ],
            )
        });
        let edit = file.batch_with(&items, &options).unwrap();
        assert_eq!(edit.diagnostics().commits(), 1);
        for (i, result) in edit.value().iter().enumerate() {
            let ItemResult::Applied(applied) = result else {
                panic!()
            };
            assert!(applied.changed);
            assert_eq!(applied.warnings[0].item(), Some(i));
            assert_eq!(applied.warnings[0].property_wire(), Some("Unknown"));
        }
    }
}

#[test]
fn an_item_that_fails_at_publication_names_its_skipped_properties() {
    let file = open_bytes(PLAIN).unwrap();
    let options = Options::new().unsupported(Unsupported::Warn);
    let failing = [
        ("Italic", "true"),
        ("text", "x"),
        ("size", "12"),
        ("spaceBefore", "12pt"),
    ];
    let failing = set("/body/p[1]", &failing);
    let other = set("/body/p[2]", &[("text", "x"), ("Bold", "true")]);
    for (index, items) in [
        (0, vec![&failing]),
        (0, vec![&failing, &other]),
        (1, vec![&other, &failing]),
    ] {
        let error = file.batch_with(items, &options).unwrap_err();
        assert_eq!(error.code(), Code::UnsupportedCapability);
        assert_eq!(error.item(), Some(index));
        let skipped: Vec<_> = error
            .warnings()
            .iter()
            .map(|warning| (warning.item(), warning.property_wire().unwrap()))
            .collect();
        assert_eq!(skipped, [(Some(index), "Italic"), (Some(index), "size")]);
    }
}

#[test]
fn warn_keeps_the_supported_subset_and_the_original_spelling() {
    let align = ("align", "right");
    check(
        br"{\rtf1\ansi\pard A{\field{\*\fldinst PAGE}{\fldrslt 1}}B\par}",
        P,
        align,
        ("TeXt", "new"),
    );
    let fill = ("FiLl", "FF0000");
    check(
        br"{\rtf1{\stylesheet{\s1\charscalex80 Heading;}}\pard X\par}",
        P,
        align,
        ("StyleID", "1"),
    );
    check(PLAIN, P, align, ("styleName", "absent"));
    for skip in [
        ("Lang.CS", "xx-ZZ"),
        ("font.EATheme", "majorEastAsia"),
        ("Font.Latin", "a;b"),
    ] {
        check(PLAIN, "/body/p[1]/r[1]", ("bold", "true"), skip);
    }
    check(
        PLAIN,
        "/body/p[1]/r[1]",
        ("font.ascii", "Arial"),
        ("Font.Latin", "Times"),
    );
    let source = open_bytes(b"{\\rtf1\\ansi\\pard A\xe9\\par B\\par}".as_slice()).unwrap();
    let edited = source.apply(set(P, &[align, fill])).unwrap();
    assert_eq!(value(edited.file(), P, "fill"), "#FF0000");
    assert_eq!(value(edited.file(), P, "align"), "right");
    check(
        br"{\rtf1\pard A\par B\sect\sectd C\par}",
        "/body/p[2]",
        align,
        ("Shading", "FF0000"),
    );
    check(
        br"{\rtf1\pard{\*\pn\pnlvlblt{\pntxtb x}}A\par B\par}",
        P,
        align,
        fill,
    );
    check(
        br"{\rtf1\pard\hyphpar0\tx500 A\par B\par}",
        P,
        align,
        ("Tabs", "700"),
    );
    check(PLAIN, P, ("text", "changed"), fill);
    check(PLAIN, P, align, ("SHD", "horzStripe;FF0000"));
    check(PLAIN, P, align, ("pBdr.Top", "dashDotStroked;4"));
    check(PLAIN, P, align, ("UnknownKey", "1"));
    check(
        PLAIN,
        "/body/p[1]/r[1]",
        ("bold", "true"),
        ("UnknownRunKey", "1"),
    );
}

#[test]
fn conflicts_refuse_the_command_and_warn_keeps_the_first_choice() {
    for (a, b) in [
        (("shd", "pct25;FF0000"), ("shading", "00FF00")),
        (("lineSpacing", "2x"), ("lineRule", "exact")),
        (("shading", "FF0000"), ("Fill", "FF0000")),
        (("border.top", "single"), ("pBdr.Top", "double")),
    ] {
        check(PLAIN, P, a, b);
        check(PLAIN, P, b, a);
    }
    let styled = br"{\rtf1{\stylesheet{\s1 Head;}}\pard A\par B\par}";
    for (a, b) in [
        (("style", "Head"), ("StyleId", "1")),
        (("styleName", "Head"), ("style", "Head")),
    ] {
        check(styled, P, a, b);
        check(styled, P, b, a);
    }
}

#[test]
fn an_added_paragraph_keeps_the_first_of_two_names() {
    let file = open_bytes(br"{\rtf1{\stylesheet{\s1 Head;}}\pard A\par}".as_slice()).unwrap();
    let add = |properties: &[(&'static str, &'static str)]| {
        let mut item = BatchItem::new("add");
        item.parent = Some("/body".into());
        item.kind = Some("paragraph".into());
        item.props = Some(properties.iter().map(|&(k, v)| (Key::wire(k), v)).collect());
        item
    };
    let both = add(&[
        ("text", "B"),
        ("style", "Head"),
        ("StyleId", "1"),
        ("align", "right"),
    ]);
    let error = file.apply(&both).unwrap_err();
    assert_eq!(
        (error.code(), error.property_wire()),
        (Code::UnsupportedProperty, Some("StyleId"))
    );
    let expected = file
        .apply(add(&[("text", "B"), ("style", "Head"), ("align", "right")]))
        .unwrap();
    let warn = Options::new().unsupported(Unsupported::Warn);
    let single = file.apply_with(&both, &warn).unwrap();
    assert_eq!(single.value().warnings[0].property_wire(), Some("StyleId"));
    assert_eq!(
        single.file().to_bytes().unwrap(),
        expected.file().to_bytes().unwrap()
    );
}

#[test]
fn invalid_values_never_become_warnings() {
    let file = open_bytes(PLAIN).unwrap();
    let warn = Options::new().unsupported(Unsupported::Warn);
    for prop in [
        ("fill", "zz"),
        ("styleId", "65536"),
        ("tabs", "a"),
        ("shd", "nonsense;FF0000"),
        ("shd", "horzStripe;bogus"),
        ("border.top", "wat"),
        ("border.top", "dashDotStroked;400"),
        ("lineSpacing", "99999pt"),
    ] {
        let item = set(P, &[("align", "right"), prop]);
        let error = file.apply_with(&item, &warn).unwrap_err();
        assert_eq!(error.code(), Code::InvalidValue, "{prop:?}");
        assert_eq!(error.property_wire(), Some(prop.0));
        assert_eq!(
            file.batch_with([&item], &warn).unwrap_err().code(),
            Code::InvalidValue
        );
        let result = file
            .batch_with([&item], &warn.mode(BatchMode::BestEffort))
            .unwrap();
        assert!(
            matches!(&result.value()[0],ItemResult::Failed(error) if error.code()==Code::InvalidValue)
        );
        assert_eq!(result.file().to_bytes().unwrap(), PLAIN);
    }
}

#[test]
fn joined_changes_warn_at_the_failed_item_only() {
    let bytes =
        br"{\rtf1{\stylesheet{\s1 Good;}{\s2\charscalex80 Bad;}}\pard A\par B\par C\par D\par E\par}";
    let file = open_bytes(bytes.as_slice()).unwrap();
    let mut items = [
        set(P, &[("fill", "FF0000")]),
        set("/body/p[2]", &[("style", "Good")]),
        set("/body/p[3]", &[("sTyLeNaMe", "Bad")]),
        set("/body/p[4]", &[("shading", "0000FF")]),
        set("/body/p[5]", &[("styleId", "1")]),
    ];
    let error = file.batch(&items, BatchMode::Atomic).unwrap_err();
    assert_eq!(
        (error.code(), error.item(), error.property_wire()),
        (Code::UnsupportedProperty, Some(2), Some("sTyLeNaMe"))
    );
    let warn = Options::new().unsupported(Unsupported::Warn);
    for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
        let commit = file.batch_with(&items, &warn.mode(mode)).unwrap();
        for (i, r) in commit.value().iter().enumerate() {
            let ItemResult::Applied(a) = r else {
                panic!("item {i}")
            };
            assert_eq!(a.changed, i != 2);
            if i == 2 {
                assert_eq!(a.warnings[0].property_wire(), Some("sTyLeNaMe"));
                assert_eq!(a.warnings[0].item(), Some(i));
            } else {
                assert!(a.warnings.is_empty());
            }
        }
        assert_eq!(value(commit.file(), "/body/p[4]", "fill"), "#0000FF");
        assert_eq!(value(commit.file(), "/body/p[5]", "style"), "Good");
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
    items[2].props = Some(Props::new().with(Key::wire("fill"), "00FF00"));
    assert_eq!(
        file.batch_with(items, &warn)
            .unwrap()
            .diagnostics()
            .commits(),
        1
    );
}

#[test]
fn a_reset_refuses_only_the_property_that_needs_it() {
    // The fill and the left border do not need the reset required to
    // replace an existing tab stop or top border.
    let source = br"{\rtf1\pard\hyphpar0\tx500\brdrt\brdrs\brdrw10 A\par B\par}";
    for unsupported in [("TaBs", "720"), ("pBdr.TOP", "double")] {
        for keep in [
            ("fill", "123456"),
            ("border.left", "single"),
            ("lineSpacing", "1.5x"),
        ] {
            check(source, P, keep, unsupported);
        }
    }
}

#[test]
fn repeated_spelling_retries_with_the_last_value() {
    let item = set(
        P,
        &[("fill", "FF0000"), ("align", "right"), ("FiLl", "00FF00")],
    );
    let file = open_bytes(PLAIN).unwrap();
    assert_eq!(
        file.apply(&item).unwrap_err().code(),
        Code::UnsupportedProperty
    );
    let warn = Options::new().unsupported(Unsupported::Warn);
    let edit = file.apply_with(&item, &warn).unwrap();
    assert_eq!(edit.value().warnings[0].property_wire(), Some("FiLl"));
    assert_eq!(value(edit.file(), P, "fill"), "#00FF00");
    assert_eq!(value(edit.file(), P, "align"), "right");
    for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
        let batch = file.batch_with([&item], &warn.mode(mode)).unwrap();
        assert_eq!(
            batch.file().to_bytes().unwrap(),
            edit.file().to_bytes().unwrap()
        );
    }
}

#[test]
fn the_primary_font_follows_the_selected_repertoire() {
    let input =
        br"{\rtf1{\fonttbl{\f0 Arial;}{\f1 Mincho;}{\f2 Gothic;}}\pard\loch\f0 A{\dbch\f1 B}\par}";
    let a = ("font", "Arial");
    let b = ("Font.EA", "Gothic");
    for (first, second) in [(a, b), (b, a)] {
        check(input, "/body/p[1]/r[2]", first, second);
        check(input, "/body/p[1]/*", first, second);
    }
}

#[test]
fn a_failed_font_splice_names_its_item_and_keeps_the_other_properties() {
    let src=br"{\rtf1\ansi\ansicpg1252{\fonttbl{\f0 Arial;}{\f1\fcharset128 Mincho;}}\pard A{\dbch\f1 \'82\'a0}C\par}";
    let file = open_bytes(src.as_slice()).unwrap();
    let run = "/body/p[1]/r[2]";
    check(src, run, ("kern", "22"), ("Font", "Arial"));
    check(src, run, ("italic", "true"), ("Font.EA", "Arial"));
    check(src, run, ("font.cs", "Arial"), ("Font.EA", "Arial"));
    let items = [
        set("/body/p[1]/r[1]", &[("kern", "8")]),
        set(
            run,
            &[("kern", "12"), ("Font.EA", "Arial"), ("italic", "true")],
        ),
        set("/body/p[1]/r[3]", &[("bold.cs", "true")]),
    ];
    let error = file.batch(&items, BatchMode::Atomic).unwrap_err();
    assert_eq!(
        (error.item(), error.property_wire()),
        (Some(1), Some("Font.EA"))
    );
    for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
        let batch = file
            .batch_with(
                &items,
                &Options::new().unsupported(Unsupported::Warn).mode(mode),
            )
            .unwrap();
        let ItemResult::Applied(applied) = &batch.value()[1] else {
            panic!("font retry failed")
        };
        assert_eq!(applied.warnings.len(), 1);
        assert_eq!(applied.warnings[0].item(), Some(1));
        assert_eq!(applied.warnings[0].property_wire(), Some("Font.EA"));
        assert_eq!(value(batch.file(), run, "italic"), "true");
        assert_eq!(value(batch.file(), run, "kern"), "12");
        assert_eq!(file.text().unwrap(), batch.file().text().unwrap());
    }
}

#[test]
fn protected_run_keeps_the_error_class_and_original_key() {
    let input =
        include_bytes!("../../../../test-data/microsoft-office/word/word-document-protection.rtf");
    let file = open_bytes(input.as_slice()).unwrap();
    let item = set("/body/p[1]/r[1]", &[("KeRn", "20")]);
    let warning = Options::new().unsupported(Unsupported::Warn);
    for error in [
        file.apply_with(&item, &warning).unwrap_err(),
        file.batch_with([&item], &warning).unwrap_err(),
    ] {
        assert_eq!(error.code(), Code::DocumentProtected);
        assert_eq!(error.property_wire(), Some("KeRn"));
    }
}

#[test]
fn style_refusal_after_a_list_edit_uses_the_original_wire_key() {
    let bytes =
        br"{\rtf1{\stylesheet{\s1 Good;}{\s2\charscalex80 Bad;}}\pard A\par\pard B\par\pard C\par}";
    let file = open_bytes(bytes.as_slice()).unwrap();
    let items = [
        set(P, &[("listStyle", "ordered")]),
        set("/body/p[2]", &[("style", "Good")]),
        set("/body/p[3]", &[("sTyLeId", "2")]),
    ];
    let error = file.batch(&items, BatchMode::Atomic).unwrap_err();
    assert_eq!(
        (error.code(), error.item(), error.property_wire()),
        (Code::UnsupportedProperty, Some(2), Some("sTyLeId"))
    );
    let warn = Options::new().unsupported(Unsupported::Warn);
    for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
        let result = file.batch_with(&items, &warn.mode(mode)).unwrap();
        let ItemResult::Applied(last) = &result.value()[2] else {
            panic!("expected a warning on the refused style")
        };
        assert_eq!(last.warnings[0].property_wire(), Some("sTyLeId"));
        assert_eq!(value(result.file(), P, "listStyle"), "ordered");
        assert_eq!(value(result.file(), "/body/p[2]", "style"), "Good");
    }
}

#[test]
fn pagination_before_a_refused_style_preserves_its_key_and_index() {
    let source =
        br"{\rtf1{\stylesheet{\s1 Good;}{\s2\charscalex80 Bad;}}\pard\s1 A\par\pard B\par}";
    let file = open_bytes(source.as_slice()).unwrap();
    let items = [
        set(P, &[("keepNext", "true")]),
        set("/body/p[2]", &[("sTyLeNaMe", "Bad")]),
    ];
    let error = file.batch(&items, BatchMode::Atomic).unwrap_err();
    assert_eq!(
        (error.code(), error.item(), error.property_wire()),
        (Code::UnsupportedProperty, Some(1), Some("sTyLeNaMe"))
    );
    let warn = Options::new().unsupported(Unsupported::Warn);
    for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
        let commit = file.batch_with(&items, &warn.mode(mode)).unwrap();
        assert_eq!(value(commit.file(), P, "keepNext"), "true");
        let ItemResult::Applied(item) = &commit.value()[1] else {
            panic!("expected a warning");
        };
        assert!(!item.changed);
        assert_eq!(item.warnings[0].property_wire(), Some("sTyLeNaMe"));
        assert_eq!(item.warnings[0].item(), Some(1));
    }
}

#[test]
fn an_entry_can_keep_its_text_and_take_the_requested_emphasis() {
    check(
        br"{\rtf1\ansi\pard {\xe idx}Tail\par}",
        "/body/p[1]/r[1]",
        ("bold", "true"),
        ("TeXt", "New"),
    );
}

#[test]
fn a_stray_table_boundary_blocks_replacement_but_keeps_emphasis() {
    check(
        br"{\rtf1\ansi\pard One\cell two\par}",
        "/body/p[1]/r[1]",
        ("italic", "true"),
        ("TexT", "New"),
    );
}

#[test]
fn entry_text_does_not_block_the_paragraph_alignment() {
    check(
        br"{\rtf1\ansi\pard {\tcn Head}\par}",
        "/body/p[1]",
        ("align", "center"),
        ("TeXT", "New"),
    );
}
