use super::{FileFormat, prop, props, regressions::document, reopen, text};
use litchi_ops::{BatchItem, BatchMode, Key, Props};

fn add(pairs: &[(&'static str, &'static str)]) -> BatchItem<'static> {
    let mut item = BatchItem::new("add");
    item.parent = Some("/body".into());
    item.kind = Some("paragraph".into());
    item.props = Some(Props::from_wire(pairs.iter().copied()));
    item
}

#[test]
fn numbered_appends_match_single_edits_and_replay() {
    let items = [
        add(&[
            ("text", "First"),
            ("start", "4"),
            ("listStyle", "ordered"),
            ("border.top", "single;8;224466;2"),
        ]),
        add(&[
            ("text", "Second"),
            ("listStyle", "ordered"),
            ("tabs", "720:right:dot"),
        ]),
        add(&[
            ("text", "Nested"),
            ("numLevel", "2"),
            ("listStyle", "bullet"),
        ]),
        add(&[
            ("listStyle", "ordered"),
            ("start", "9"),
            ("text", "Restart"),
        ]),
        add(&[("text", "Plain")]),
        add(&[("listStyle", "ordered"), ("text", "Next")]),
    ];
    for blank in [
        litchi_ops::create(FileFormat::Odt).unwrap(),
        document("", ""),
    ] {
        let original = blank.to_bytes().unwrap();
        let mut single = blank.clone();
        for item in &items {
            single = single
                .batch([item], BatchMode::BestEffort)
                .unwrap()
                .file()
                .clone();
        }
        let batch = blank.batch(&items, BatchMode::Atomic).unwrap();
        assert_eq!(batch.file().to_bytes().unwrap(), single.to_bytes().unwrap());
        assert_eq!(
            batch
                .patch()
                .inverse()
                .apply(batch.file())
                .unwrap()
                .to_bytes()
                .unwrap(),
            original
        );
        let file = reopen(batch.file());
        let dump = file.dump().unwrap();
        let template = litchi_ops::create(FileFormat::Odt).unwrap();
        let replay = template.batch(dump.items(), BatchMode::Atomic).unwrap();
        for doc in [&file, replay.file()] {
            for (i, start) in [(1, Some("4")), (2, None), (4, Some("9")), (6, None)] {
                assert_eq!(
                    prop(doc, &format!("/body/p[{i}]"), "start").as_deref(),
                    start
                );
            }
            assert_eq!(
                prop(doc, "/body/p[3]", "listStyle").as_deref(),
                Some("bullet")
            );
            assert_eq!(prop(doc, "/body/p[3]", "numLevel").as_deref(), Some("2"));
            assert_eq!(prop(doc, "/body/p[5]", "listStyle"), None);
            let count = prop(doc, "/numbering", "abstractNumCount")
                .unwrap()
                .parse::<usize>()
                .unwrap();
            let names: Vec<_> = (1..=count)
                .filter_map(|n| prop(doc, &format!("/numbering/abstractNum[{n}]"), "styleName"))
                .filter(|s| s.starts_with("litchi_"))
                .collect();
            assert_eq!(names.len(), 2, "{names:?}");
        }
        let bad = add(&[("listStyle", "bullet"), ("start", "3")]);
        let err = blank
            .batch(items.iter().chain([&bad]), BatchMode::Atomic)
            .unwrap_err();
        assert_eq!(err.item(), Some(items.len()));
    }
}

#[test]
fn change_and_clear_numbering_on_existing_paragraphs() {
    let blank = document(
        "",
        r#"<text:p>one</text:p><text:p>two</text:p><text:p>three</text:p>"#,
    );
    let all = blank
        .set(
            litchi_ops::QueryArg::parse("/body/p").unwrap(),
            props! {Key::wire("listStyle")=>"ordered"},
        )
        .unwrap();
    let path = "/body/p[2]";
    assert_eq!(prop(&all, path, "start"), None);
    for args in [
        props! {Key::wire("listStyle")=>"ordered", Key::wire("numLevel")=>"0"},
        props! {Key::wire("numLevel")=>0,Key::wire("listStyle")=>"ordered"},
    ] {
        assert_eq!(
            all.set(path, args).unwrap().to_bytes().unwrap(),
            all.to_bytes().unwrap()
        );
    }
    let changed = all
        .set(
            path,
            props! {Key::wire("start")=>7,Key::wire("numLevel")=>2},
        )
        .unwrap();
    assert_eq!(prop(&changed, path, "numLevel").as_deref(), Some("2"));
    assert_eq!(prop(&changed, path, "start").as_deref(), Some("7"));
    for args in [
        props! {Key::wire("listStyle")=>"none",Key::wire("start")=>7},
        props! {Key::wire("numLevel")=>2,Key::wire("listStyle")=>"none"},
    ] {
        assert!(changed.set(path, args).is_err());
    }
    let cleared = reopen(
        &changed
            .set(path, props! {Key::wire("listStyle")=>"none"})
            .unwrap(),
    );
    assert_eq!(prop(&cleared, path, "listStyle"), None);
    assert_eq!(text(&cleared, path), "two");
    assert_eq!(prop(&cleared, "/body/p[3]", "start"), None);
    let removed = cleared.remove("/body/p[1]").unwrap();
    assert_eq!(text(&removed, "/body/p[1]"), "two");
    assert_eq!(prop(&removed, "/body/p[2]", "start"), None);
}

#[test]
fn mixed_list_appends_have_the_same_results_and_errors_as_separate_edits() {
    use litchi_ops::ItemResult;
    let mut state = 123u32;
    for blank in [
        litchi_ops::create(FileFormat::Odt).unwrap(),
        document("", ""),
    ] {
        for _ in 0..32 {
            let mut items = Vec::new();
            for _ in 0..6 {
                state = state.wrapping_mul(1664525).wrapping_add(1013904223);
                items.push(add(match (state >> 24) % 7 {
                    0 => &[("listStyle", "ordered"), ("start", "3")],
                    1 => &[
                        ("listStyle", "ordered"),
                        ("text", "two"),
                        ("padding.top", "4pt"),
                    ],
                    2 => &[
                        ("listStyle", "bullet"),
                        ("numLevel", "1"),
                        ("italic", "true"),
                    ],
                    3 => &[("text", "plain")],
                    4 => &[("listStyle", "ordered"), ("tabs", "360,720:right")],
                    5 => &[("text", "clear"), ("listStyle", "none")],
                    _ => &[("text", "item"), ("listStyle", "ordered")],
                }));
            }
            let batch = blank.batch(&items, BatchMode::Atomic).unwrap();
            let mut single = blank.clone();
            for (result, item) in batch.value().iter().zip(&items) {
                let applied = single.apply(item).unwrap();
                let ItemResult::Applied(result) = result else {
                    panic!("append failed")
                };
                assert_eq!(result.path, applied.value().path);
                assert_eq!(result.changed, applied.value().changed);
                assert!(result.warnings.is_empty() && applied.value().warnings.is_empty());
                single = applied.file().clone();
            }
            assert_eq!(
                batch.file().to_bytes().unwrap(),
                single.to_bytes().unwrap(),
                "{state}"
            );
            assert_eq!(
                batch
                    .patch()
                    .inverse()
                    .apply(batch.file())
                    .unwrap()
                    .to_bytes()
                    .unwrap(),
                blank.to_bytes().unwrap()
            );
            let bad = add(&[("listStyle", "ordered"), ("numLevel", "9")]);
            let err = blank.apply(&bad).unwrap_err();
            let index = state as usize % items.len();
            items.insert(index, bad);
            let joined = blank.batch(&items, BatchMode::Atomic).unwrap_err();
            assert_eq!(joined.item(), Some(index));
            assert_eq!(joined.code(), err.code());
            assert_eq!(joined.message(), err.message());
        }
    }
}

#[test]
fn warning_policy_retains_numbering_and_skips_unsupported_spacing() {
    use litchi_ops::batch::{Options, Unsupported};
    let edit = litchi_ops::create(FileFormat::Odt)
        .unwrap()
        .apply_with(
            add(&[("spaceAfterAuto", "true"), ("listStyle", "bullet")]),
            &Options::new().unsupported(Unsupported::Warn),
        )
        .unwrap();
    assert_eq!(edit.value().warnings.len(), 1);
    assert_eq!(
        prop(edit.file(), "/body/p[1]", "listStyle").as_deref(),
        Some("bullet")
    );
}

#[test]
fn implicit_numbering_uses_the_preceding_item_at_staging_time() {
    let set = |path: &'static str, key: &'static str, v: &'static str| {
        let mut item = BatchItem::new("set");
        item.path = Some(path.into());
        item.props = Some(Props::from_wire([(key, v)]));
        item
    };
    let a = "/body/p[1]";
    let b = "/body/p[2]";
    let file = document("", r#"<text:p>First</text:p><text:p>Second</text:p>"#);
    let joined = file
        .batch(
            [
                set(b, "listStyle", "ordered"),
                set(a, "listStyle", "ordered"),
            ],
            BatchMode::Atomic,
        )
        .unwrap();
    let xml = String::from_utf8(joined.file().to_bytes().unwrap()).unwrap();
    assert_eq!(xml.matches("xml:id=").count(), 2);
    assert!(!xml.contains("start-value"));
    let interleaved = document(
        "",
        "<text:p>first</text:p><text:p>second</text:p><text:p>third</text:p>",
    )
    .batch(
        [
            set(a, "start", "4"),
            set("/body/p[3]", "listStyle", "bullet"),
            set(b, "listStyle", "ordered"),
        ],
        BatchMode::Atomic,
    )
    .unwrap();
    assert_eq!(prop(interleaved.file(), b, "start"), None);
    let xml = String::from_utf8(interleaved.file().to_bytes().unwrap()).unwrap();
    assert_eq!(xml.matches("start-value").count(), 1);
    assert_eq!(
        xml.matches(r#"text:continue-list="litchiList1""#).count(),
        1
    );
}

#[test]
fn adjacent_numbers_preserve_unknown_markup_and_whitespace() {
    let raw = r#"<text:p>One<text:span text:style-name='Odd'>payload</text:span>
  <!--keep--> tail</text:p><text:p>Two</text:p>"#;
    let source = document("", raw);
    let file = source
        .set(
            litchi_ops::QueryArg::parse("/body/p").unwrap(),
            props! {Key::wire("listStyle")=>"ordered"},
        )
        .unwrap();
    let out = String::from_utf8(file.to_bytes().unwrap()).unwrap();
    assert!(out.contains(raw.split_once("</text:p>").unwrap().0));
    assert!(!out.contains("start-value"));
}

#[test]
fn dump_warns_once_for_each_unrepresentable_collection() {
    let source = document(
        r#"<style:style style:family="paragraph" style:name="Body"><style:paragraph-properties><style:tab-stops><style:tab-stop style:position="300cm"/></style:tab-stops></style:paragraph-properties></style:style>"#,
        r#"<text:numbered-paragraph text:list-id="Missing"><text:p text:style-name="Body">kept</text:p></text:numbered-paragraph>"#,
    );
    let dump = source.dump().unwrap();
    for key in ["tabs", "listStyle"] {
        assert_eq!(
            dump.warnings()
                .iter()
                .filter(|e| e.property_wire() == Some(key))
                .count(),
            1,
            "{key}"
        );
    }
    let replay = litchi_ops::create(FileFormat::Odt)
        .unwrap()
        .batch(dump.items(), BatchMode::Atomic)
        .unwrap();
    assert_eq!(text(replay.file(), "/body/p[1]"), "kept");
}

#[test]
fn newly_numbered_paragraph_after_a_bullet_starts_a_fresh_sequence() {
    let file = document("", "<text:p>a</text:p><text:p>b</text:p><text:p>c</text:p>");
    let mut changed = file;
    for (i, kind) in ["ordered", "bullet", "ordered"].into_iter().enumerate() {
        changed = changed
            .set(
                &format!("/body/p[{}]", i + 1),
                props! {Key::wire("listStyle")=>kind},
            )
            .unwrap();
    }
    let xml = String::from_utf8(changed.to_bytes().unwrap()).unwrap();
    assert_eq!(xml.matches("xml:id=").count(), 3, "{xml}");
}

#[test]
fn inserting_before_a_list_does_not_continue_the_last_item() {
    use litchi_ops::{NewNode, Placement};
    let source = document("", "<text:p>last</text:p>")
        .set("/body/p[1]", props! {Key::wire("start")=>7})
        .unwrap();
    let added = source
        .add(
            "/body",
            NewNode::wire("paragraph")
                .prop(Key::wire("listStyle"), "ordered")
                .at(Placement::Start),
        )
        .unwrap();
    assert_eq!(prop(&added.file, "/body/p[1]", "start"), None);
    assert_eq!(
        prop(&added.file, "/body/p[2]", "start").as_deref(),
        Some("7")
    );
}
