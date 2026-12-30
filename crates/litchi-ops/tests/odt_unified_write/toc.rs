//! Table of contents edits across the package and flat document paths.
use super::marks::{add, apply, check, set};
use super::regressions::document;
use super::{FileFormat, open, prop, reopen, text};
use litchi_ops::{
    BatchMode, Code, ItemResult,
    batch::{Options, Unsupported},
    create,
};

const PATH: &str = "/toc[1]";
const A: &[(&str, &str)] = &[
    ("title", "One & two"),
    ("levels", "1-2"),
    ("hyperlinks", "true"),
    ("pageNumbers", "true"),
    ("leader", "dot"),
];
const B: &[(&str, &str)] = &[
    ("leader", "hyphen"),
    ("pageNumbers", "false"),
    ("hyperlinks", "false"),
    ("levels", "1-1"),
    ("title", "Guide"),
];

#[test]
fn headings_update_in_both_orders_and_undo() {
    let blank = create(FileFormat::Odt).unwrap();
    let mut toc = add("/body", "toc", A);
    toc.index = Some(0);
    let source = apply(
        &blank,
        &[
            add("/body", "heading", &[("level", "1"), ("text", "First")]),
            add("/body", "p", &[("text", "Body")]),
            add("/body", "h", &[("level", "2"), ("text", "Last")]),
        ],
    );
    let added = source.apply(&toc).unwrap();
    let file = reopen(added.file());
    check(&file, PATH, A);
    assert_eq!(file.query("toc[levels=1-2]").unwrap().count(), 1);
    assert_eq!(text(&file, "/body/p[1]"), "One & two");
    assert!(text(&file, PATH).contains("Last"));
    assert_eq!(
        added
            .patch()
            .inverse()
            .apply(added.file())
            .unwrap()
            .to_bytes()
            .unwrap(),
        source.to_bytes().unwrap()
    );
    for pairs in [A, B] {
        let mut reversed = pairs.to_vec();
        reversed.reverse();
        let first = apply(&file, &[set(PATH, pairs)]);
        let second = apply(&file, &[set(PATH, &reversed)]);
        assert_eq!(first.to_bytes().unwrap(), second.to_bytes().unwrap());
        check(&reopen(&first), PATH, pairs);
        assert_eq!(
            first.to_bytes().unwrap(),
            apply(&first, &[set(PATH, pairs)]).to_bytes().unwrap()
        );
    }
    let changed = apply(&file, &[set(PATH, B)]);
    assert!(!text(&changed, PATH).contains("Last"));
    assert_eq!(text(&changed, "/body/p[3]"), "Body");
    let back = apply(&file, &[set(PATH, B), set(PATH, A)]);
    check(&back, PATH, A);
    assert_eq!(text(&back, PATH), text(&file, PATH));
    let renamed = apply(&file, &[set("/body/h[2]", &[("text", "New heading")])]);
    let refreshed = renamed
        .refresh(&litchi_ops::refresh::Options::new())
        .unwrap();
    assert!(text(refreshed.file(), PATH).contains("New heading"));
    for input in [
        &file,
        &changed,
        &open("corpus/writer-table-of-contents.odt"),
    ] {
        let dump = input.dump().unwrap();
        for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
            let copy = blank.batch(dump.items(), mode).unwrap();
            assert_eq!(text(copy.file(), PATH), text(input, PATH));
            assert_eq!(text(copy.file(), "/body/h[1]"), text(input, "/body/h[1]"));
            for (key, _) in A {
                assert_eq!(prop(input, PATH, key), prop(copy.file(), PATH, key));
            }
        }
    }
    let removed = file.remove(PATH).unwrap();
    assert_eq!(removed.query("toc").unwrap().count(), 0);
    assert_eq!(text(&removed, "/body/p[1]"), "Body");
}

#[test]
fn preserve_writer_settings_and_unrelated_bytes() {
    let file = open("corpus/writer-table-of-contents.odt");
    for (key, _) in A {
        let value = prop(&file, PATH, key).unwrap();
        let same = file.apply(set(PATH, &[(key, &value)])).unwrap();
        assert!(same.patch().is_noop(), "{key}");
    }
    let extra = r#"<text:index-entry-span text:style-name="Kept">literal</text:index-entry-span>"#;
    let body = format!(
        r#"<text:p>before</text:p><text:table-of-content text:name="X" text:style-name="Custom"><text:table-of-content-source text:outline-level="2" text:index-scope="chapter"><text:index-title-template text:style-name="Head">Index</text:index-title-template><text:table-of-content-entry-template text:outline-level="1" text:style-name="Eval">{extra}<text:index-entry-text/><text:index-entry-tab-stop style:type="right" style:leader-char="."/><text:index-entry-page-number/></text:table-of-content-entry-template></text:table-of-content-source><text:index-body><text:index-title text:name="I"><text:p text:style-name="MyHead">Index</text:p></text:index-title><text:p>cached</text:p></text:index-body></text:table-of-content><text:p>after</text:p>"#
    );
    let source = document("", &body);
    let changed = apply(
        &source,
        &[set(PATH, &[("title", "Title"), ("leader", "underscore")])],
    );
    let expected = body
        .replace(">Index<", ">Title<")
        .replace("leader-char=\".\"", "leader-char=\"_\"");
    let xml = String::from_utf8(changed.to_bytes().unwrap()).unwrap();
    assert!(xml.contains(&expected), "{xml}");
}

#[test]
fn warning_names_the_original_key_and_keeps_its_siblings() {
    let source = apply(&create(FileFormat::Odt).unwrap(), &[add("/body", "toc", A)]);
    for (key, value) in [("LeVeLs", "2-3"), ("LeAdEr", "heavy"), ("Foo", "x")] {
        let pairs = [(key, value), ("title", "Kept")];
        let item = set(PATH, &pairs);
        for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
            let options = Options::new().mode(mode).unsupported(Unsupported::Warn);
            let result = source
                .batch_with(std::slice::from_ref(&item), &options)
                .unwrap();
            let ItemResult::Applied(r) = &result.value()[0] else {
                panic!("{key}")
            };
            assert_eq!(r.warnings[0].property_wire(), Some(key));
            check(result.file(), PATH, &[("title", "Kept")]);
        }
    }
    for (key, value) in [
        ("levels", "1-12"),
        ("levels", "bad"),
        ("leader", "bad"),
        ("pageNumbers", "maybe"),
    ] {
        assert_eq!(
            source.apply(set(PATH, &[(key, value)])).unwrap_err().code(),
            Code::InvalidValue
        );
    }
    assert!(
        source
            .apply(set(PATH, &[("title", "A"), ("Title", "B")]))
            .is_err()
    );
}

#[test]
fn note_defaults_use_writer_offsets_and_leave_section_overrides_alone() {
    let inside = r#"<text:section text:name="S"><text:p>First</text:p></text:section>"#;
    let settings = r#"<text:notes-configuration text:note-class="footnote" text:citation-style-name="Symbol" text:start-numbering-at="document" style:num-format="1" text:start-value="0"><text:note-continuation-notice-forward>continued</text:note-continuation-notice-forward></text:notes-configuration>"#;
    let flat = document(settings, inside);
    let restarting = document(&settings.replace("document", "page"), inside);
    let key = "FooTnotePr.numStart";
    let refused = restarting.apply(set("/", &[(key, "5")])).unwrap_err();
    assert_eq!(refused.property_wire(), Some(key));
    assert_eq!(refused.code(), Code::UnsupportedProperty);
    let missing = document("", inside);
    let changed = apply(&missing, &[set("/", &[(key, "5")])]);
    assert!(
        String::from_utf8(changed.to_bytes().unwrap())
            .unwrap()
            .contains(r#"text:start-numbering-at="document""#)
    );
    let values = [
        ("footnotePr.numFmt", "upperLetter"),
        ("footnotePr.numStart", "5"),
        ("endnotePr.numFmt", "lowerRoman"),
        ("endnotePr.numStart", "7"),
    ];
    let blank = create(FileFormat::Odt).unwrap();
    for source in [&flat, &blank] {
        let updated = apply(source, &[set("/", &values)]);
        check(&reopen(&updated), "/", &values);
        let again = updated.apply(set("/", &values)).unwrap();
        assert!(again.patch().is_noop());
        let dump = updated.dump().unwrap();
        check(&apply(&blank, dump.items()), "/", &values);
        let other = [
            ("footnotePr.numFmt", "decimal"),
            ("footnotePr.numStart", "1"),
            ("endnotePr.numFmt", "upperRoman"),
            ("endnotePr.numStart", "2"),
        ];
        check(
            &apply(&updated, &[set("/", &other), set("/", &values)]),
            "/",
            &values,
        );
    }
    let xml = String::from_utf8(apply(&flat, &[set("/", &values)]).to_bytes().unwrap()).unwrap();
    assert!(
        xml.contains(inside)
            && xml.contains("text:start-value=\"4\"")
            && xml.contains("text:start-value=\"6\"")
            && xml.contains("continued")
            && xml.contains("Symbol"),
        "{xml}"
    );
}

#[test]
fn empty_indexes_and_ordered_heading_insertions_replay() {
    let blank = create(FileFormat::Odt).unwrap();
    let seed = apply(
        &blank,
        &[
            add("/body", "toc", &[]),
            add("/body", "p", &[("text", "End")]),
        ],
    );
    let copy = apply(&blank, seed.dump().unwrap().items());
    assert_eq!(text(&copy, PATH), "");
    assert_eq!(text(&copy, "/body/p[1]"), "End");
    let mut heading = add("/body", "heading", &[("text", "First"), ("level", "2")]);
    heading.before = Some("/body/p[1]".into());
    let items = vec![heading; 32];
    let grouped = seed.batch(&items, BatchMode::Atomic).unwrap();
    assert_eq!(grouped.diagnostics().commits(), 1);
    let single = seed.batch(&items, BatchMode::BestEffort).unwrap();
    assert_eq!(
        grouped.file().to_bytes().unwrap(),
        single.file().to_bytes().unwrap()
    );
    let refreshed = grouped
        .file()
        .refresh(&litchi_ops::refresh::Options::new())
        .unwrap();
    let dump = refreshed.file().dump().unwrap();
    let replay = blank.batch(dump.items(), BatchMode::Atomic).unwrap();
    assert!(replay.diagnostics().commits() < 10);
    assert_eq!(text(replay.file(), PATH), text(refreshed.file(), PATH));
    assert_eq!(replay.file().query("heading").unwrap().count(), 32);
}

#[test]
fn multiple_indexes_and_unusual_bindings() {
    let initial = document(
        "",
        r#"<text:p>one</text:p><text:h text:outline-level="1">two</text:h>"#,
    );
    let mut first = add("/body", "toc", A);
    first.before = Some("/body/p[1]".into());
    let both = apply(&initial, &[add("/body", "toc", B), first]);
    check(&both, PATH, A);
    check(&both, "/toc[2]", B);
    let updated = apply(&both, &[set(PATH, B)]);
    check(&updated, "/toc[2]", B);
    let removed = updated.remove(PATH).unwrap();
    check(&removed, PATH, B);
    assert_eq!(text(&removed, "/body/p[1]"), "one");
    let rebound = document("", r#"<text:p xmlns:style="urn:other">old</text:p>"#);
    let bad = rebound
        .apply(add("/body", "toc", &[("TITle", "X")]))
        .unwrap_err();
    assert_eq!(bad.code(), Code::UnsupportedProperty);
    assert_eq!(bad.property_wire(), Some("TITle"));
}

#[test]
fn two_indexes_with_different_depths_share_the_right_heading_anchor() {
    let source = document(
        "",
        r#"<text:h text:outline-level="2">Detail</text:h><text:h text:outline-level="1">Chapter</text:h>"#,
    );
    let both = apply(
        &source,
        &[
            add(
                "/body",
                "toc",
                &[("levels", "1-1"), ("hyperlinks", "false")],
            ),
            add(
                "/body",
                "toc",
                &[("levels", "1-2"), ("hyperlinks", "false")],
            ),
        ],
    );
    let linked = both
        .set(
            litchi_ops::QueryArg::parse("/toc").unwrap(),
            litchi_ops::Props::from_wire([("hyperlinks", "true")]),
        )
        .unwrap();
    let xml = String::from_utf8(linked.to_bytes().unwrap()).unwrap();
    let anchors = xml
        .split("<text:bookmark text:name=\"")
        .skip(1)
        .map(|s| s.split('"').next().unwrap())
        .collect::<Vec<_>>();
    assert_eq!(anchors.len(), 2);
    for (name, uses) in anchors.iter().zip([1, 2]) {
        assert_eq!(
            xml.matches(&format!("xlink:href=\"#{name}\"")).count(),
            uses
        );
    }
}

const SIMPLE_INDEX: &str = r#"<text:table-of-content text:name="Table of Contents1"><text:table-of-content-source text:outline-level="3"/><text:index-body/></text:table-of-content>"#;

#[test]
fn heading_controls_and_inline_content_replay() {
    let mut headings = String::from(
        r#"<text:h text:outline-level="1">A<text:line-break/>B<text:tab/>C<text:s text:c="3"/>D</text:h>"#,
    );
    let controls = (0u8..=159).map(char::from).filter(|c| c.is_control());
    for c in controls {
        let request = format!("a{c}b");
        if c < ' ' && !matches!(c, '\t' | '\r' | '\n' | '\u{b}') {
            assert!(
                document("", "")
                    .apply(add("/body", "heading", &[("text", &request)]))
                    .is_err()
            );
            continue;
        }
        if c != '\u{b}' {
            headings.push_str(&format!(
                r#"<text:h text:outline-level="2">a&#{};b</text:h>"#,
                u32::from(c)
            ));
        }
    }
    for inline in [
        r#"<text:span text:style-name="B">styled</text:span>"#,
        r##"<text:a xlink:href="#there">link</text:a>"##,
        r#"<text:bookmark text:name="own"/><text:soft-page-break/>"#,
        r#"<text:bookmark-start text:name="range"/>label<text:bookmark-end text:name="range"/>"#,
        r#"<text:note text:note-class="footnote"><text:note-citation>1</text:note-citation><text:note-body><text:p>note</text:p></text:note-body></text:note>"#,
        r#"<text:note text:note-class="endnote"><text:note-body><text:p>end</text:p></text:note-body></text:note>"#,
        "<office:annotation><text:p>comment</text:p></office:annotation>",
        "<text:ruby><text:ruby-base>base</text:ruby-base><text:ruby-text>ruby</text:ruby-text></text:ruby>",
        r#"<draw:frame xmlns:draw="urn:oasis:names:tc:opendocument:xmlns:drawing:1.0"><draw:image/></draw:frame>"#,
        "<text:meta>metadata</text:meta><text:reference-mark text:name=\"ref\"/>",
    ] {
        headings.push_str(&format!(
            r#"<text:h text:outline-level="2">x{inline}y</text:h>"#
        ));
    }
    for field in "date time page-number page-count page-continuation title subject description keywords initial-creator creator author-name author-initials creation-date creation-time modification-date modification-time print-date print-time word-count character-count paragraph-count table-count image-count object-count file-name editing-cycles editing-duration printed-by user-defined variable-set variable-get variable-input user-field-get user-field-input sequence expression text-input page-variable-set page-variable-get placeholder chapter template-name sheet-name sender-firstname sender-lastname sender-initials sender-company sender-email sender-title bookmark-ref reference-ref sequence-ref note-ref conditional-text hidden-text database-display database-name execute-macro".split_whitespace() {
        headings.push_str(&format!(r#"<text:h text:outline-level="2">x<text:{field}>field</text:{field}>y</text:h>"#));
    }
    let blank = create(FileFormat::Odt).unwrap();
    for index in ["", SIMPLE_INDEX] {
        let file = document("", &format!("{headings}<text:p>keep me</text:p>{index}"));
        let dump = file.dump().unwrap();
        for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
            let copy = blank.batch(dump.items(), mode).unwrap();
            assert!(
                copy.value()
                    .iter()
                    .all(|r| matches!(r, ItemResult::Applied(_)))
            );
            assert_eq!(text(copy.file(), "/body/p[1]"), "keep me");
            if !index.is_empty() {
                assert_eq!(text(copy.file(), "/body/h[1]"), "A\nB\tC   D");
                assert_eq!(
                    copy.file().query("heading").unwrap().count(),
                    file.query("heading").unwrap().count()
                );
            } else {
                assert!(
                    dump.warnings()
                        .iter()
                        .any(|w| w.message().contains("heading"))
                );
            }
        }
    }
    for kind in ["h", "heading"] {
        let input = add("/body", kind, &[("text", "one\r\ntwo\u{b}three")]);
        assert_eq!(
            text(&apply(&blank, &[input]), "/body/h[1]"),
            "one\ntwo\nthree"
        );
    }
}

#[test]
fn placements_stay_outside_indexes() {
    for name in [
        "illustration-index",
        "table-index",
        "object-index",
        "user-index",
        "alphabetical-index",
        "bibliography",
        "table-of-content",
    ] {
        let xml = format!(
            r#"<text:{name} text:name="A"><text:{name}-source/><text:index-body><text:p>cached</text:p></text:index-body></text:{name}>"#
        );
        let source = String::from_utf8(document("", &xml).to_bytes().unwrap()).unwrap();
        let source = source.replacen(
            "<office:document ",
            r#"<office:document xmlns:table="urn:oasis:names:tc:opendocument:xmlns:table:1.0" "#,
            1,
        );
        let file = litchi_ops::open_bytes(source.into_bytes()).unwrap();
        let comment = add("/body/p[1]", "comment", &[("text", "Note")]);
        assert!(file.apply(comment).unwrap_err().message().contains(name));
        let mut first = add("/body", "toc", &[("title", "New")]);
        first.index = Some(0);
        let inserted = apply(&file, &[first]);
        let bytes = String::from_utf8(inserted.to_bytes().unwrap()).unwrap();
        assert!(
            bytes.contains(&xml) && bytes.find(">New<") < bytes.find(&xml),
            "{name}"
        );
        for (kind, pairs) in [
            ("toc", &[][..]),
            ("paragraph", &[("text", "next")][..]),
            ("table", &[("rows", "1"), ("cols", "1")][..]),
        ] {
            for before in [true, false] {
                let mut item = add("/body", kind, pairs);
                let path = Some("/body/p[1]".into());
                if before {
                    item.before = path;
                } else {
                    item.after = path;
                }
                let error = file.apply(item).unwrap_err();
                assert!(error.message().contains(name), "{kind} {name}: {error}");
            }
            let appended = file
                .apply(add("/body", kind, pairs))
                .unwrap_or_else(|e| panic!("{kind} {name}: {e}"))
                .into_file();
            assert!(
                String::from_utf8(appended.to_bytes().unwrap())
                    .unwrap()
                    .contains(&xml),
                "{kind} {name}"
            );
        }
    }
}

#[test]
fn omissions_identify_each_heading_and_index() {
    let mut xml = String::new();
    for n in 1..=2 {
        xml.push_str(&format!(r#"<text:h text:outline-level="1" text:style-name="B" text:restart-numbering="true">entry<text:span text:style-name="Em">one</text:span><text:bookmark text:name="own{n}"/><office:annotation><text:p>note</text:p></office:annotation></text:h><text:table-of-content text:name="My{n}" text:protected="true" text:style-name="Sect"><text:table-of-content-source text:outline-level="3" text:index-scope="chapter" text:use-index-marks="true"><text:table-of-content-entry-template text:outline-level="1"><text:index-entry-span>prefix</text:index-entry-span></text:table-of-content-entry-template></text:table-of-content-source><text:index-body><text:p>entry</text:p></text:index-body></text:table-of-content>"#));
    }
    let file = document("", &xml);
    let dump = file.dump().unwrap();
    for n in 1..=2 {
        for (path, lost) in [
            (format!("/body/h[{n}]"), "formatting"),
            (format!("/toc[{n}]"), "templates"),
        ] {
            assert!(
                dump.warnings()
                    .iter()
                    .any(|w| w.message().contains(&path) && w.message().contains(lost)),
                "{path} {:?}",
                dump.warnings()
            );
        }
    }
    let blank = create(FileFormat::Odt).unwrap();
    let plain = apply(
        &blank,
        &[
            add("/body", "heading", &[("text", "Plain")]),
            add("/body", "toc", &[]),
        ],
    );
    assert!(
        !plain
            .dump()
            .unwrap()
            .warnings()
            .iter()
            .any(|w| w.message().contains("/body/h[") || w.message().contains("/toc["))
    );
}

#[test]
fn missing_pages_are_counted_per_entry_and_required_before_commit() {
    use litchi_ops::refresh::{Options as Refresh, PageNumbers};
    let file = apply(
        &create(FileFormat::Odt).unwrap(),
        &[
            add("/body", "toc", &[("levels", "1-1")]),
            add("/body", "toc", &[("levels", "1-2")]),
            add("/body", "toc", &[("pageNumbers", "false")]),
            add("/body", "heading", &[("level", "1"), ("text", "One")]),
            add("/body", "heading", &[("level", "2"), ("text", "Two")]),
            add("/body", "heading", &[("level", "1"), ("text", " ")]),
        ],
    );
    let required = Refresh::new().page_numbers(PageNumbers::Require);
    let before = file.to_bytes().unwrap();
    let update = file.refresh(&Refresh::new()).unwrap();
    assert_eq!(update.value().missing_page_numbers(), 3);
    assert_eq!(
        file.refresh(&required).unwrap_err().code(),
        Code::RefreshFailed
    );
    assert_eq!(file.to_bytes().unwrap(), before);
    assert_eq!(
        update.file().refresh(&required).unwrap_err().code(),
        Code::RefreshFailed
    );
    assert_eq!(
        update
            .file()
            .refresh(&Refresh::new())
            .unwrap()
            .value()
            .missing_page_numbers(),
        0
    );
    let unnumbered = apply(
        &file,
        &[
            set("/toc[1]", &[("pageNumbers", "false")]),
            set("/toc[2]", &[("pageNumbers", "false")]),
        ],
    );
    assert_eq!(
        unnumbered
            .refresh(&required)
            .unwrap()
            .value()
            .missing_page_numbers(),
        0
    );
}

#[test]
fn start_alone_keeps_default_endnote_labels() {
    for source in [
        document("", "<text:p>Body</text:p>"),
        create(FileFormat::Odt).unwrap(),
    ] {
        let file = apply(&source, &[set("/", &[("endnotePr.numStart", "4")])]);
        check(
            &reopen(&file),
            "/",
            &[
                ("endnotePr.numFmt", "lowerRoman"),
                ("endnotePr.numStart", "4"),
            ],
        );
        let file = apply(
            &file,
            &[
                set("/", &[("endnotePr.numFmt", "upperLetter")]),
                set("/", &[("endnotePr.numStart", "6")]),
            ],
        );
        check(&file, "/", &[("endnotePr.numFmt", "upperLetter")]);
    }
}

#[test]
fn changing_a_writer_index_reports_stale_entries_only_on_change() {
    let file = open("corpus/writer-table-of-contents.odt");
    let item = set(PATH, &[("levels", "1-1")]);
    let result = file.apply(&item).unwrap();
    assert!(
        result
            .value()
            .warnings
            .iter()
            .any(|w| w.message().contains("Writer"))
    );
    assert!(
        result
            .file()
            .apply(&item)
            .unwrap()
            .value()
            .warnings
            .is_empty()
    );
    let plain = apply(
        &create(FileFormat::Odt).unwrap(),
        &[add("/body", "toc", &[])],
    );
    assert!(plain.apply(&item).unwrap().value().warnings.is_empty());
}

#[test]
fn large_outline_reserves_the_body_before_the_generated_cache() {
    let mut body = String::new();
    for i in 0..5000 {
        body.push_str(&format!(
            r#"<text:h text:outline-level="1">Header {i}</text:h><text:p>Keep {i}</text:p>"#
        ));
    }
    let mut first = add("/body", "toc", &[("title", "Contents")]);
    first.index = Some(0);
    let source = apply(&document("", &body), &[first]);
    let dump = source.dump().unwrap();
    assert!(dump.items().len() <= 10_000, "{}", dump.items().len());
    assert!(
        dump.warnings()
            .iter()
            .any(|w| w.message().contains("/toc[1]"))
    );
    assert_eq!(
        dump.items()
            .iter()
            .filter(|item| item.kind.as_deref() == Some("heading"))
            .count(),
        4999
    );
    assert!(
        !dump
            .items()
            .iter()
            .any(|item| item.kind.as_deref() == Some("toc"))
    );
    for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
        let done = create(FileFormat::Odt)
            .unwrap()
            .batch(dump.items(), mode)
            .unwrap();
        assert!(
            done.value()
                .iter()
                .all(|v| matches!(v, ItemResult::Applied(_)))
        );
        assert_eq!(text(done.file(), "/body/p[5000]"), "Keep 4999");
    }
}

#[test]
fn replay_refusals_keep_their_wire_positions_and_neighbours() {
    let blank = create(FileFormat::Odt).unwrap();
    let mut rows = blank.dump().unwrap().items().to_vec();
    rows.extend([
        add("/body", "p", &[("text", "A")]),
        add("/body", "p", &[("text", "B")]),
    ]);
    let mut bad = add("/body", "heading", &[("level", "11"), ("text", "bad")]);
    bad.before = Some("/body/p[1]".into());
    let at = rows.len();
    rows.push(bad);
    rows.push(add("/body", "p", &[("text", "C")]));
    let failed = blank.batch(&rows, BatchMode::Atomic).unwrap_err();
    assert_eq!(failed.item(), Some(at));
    let result = blank.batch(&rows, BatchMode::BestEffort).unwrap();
    assert!(matches!(&result.value()[at], ItemResult::Failed(e) if e.item()==Some(at)));
    assert_eq!(text(result.file(), "/body/p[3]"), "C");
}

#[test]
fn ordinary_inline_replay_keeps_single_edit_history() {
    let blank = create(FileFormat::Odt).unwrap();
    let mut rows = blank.dump().unwrap().items().to_vec();
    let start = rows.len();
    rows.extend([
        add("/body", "paragraph", &[]),
        add("/body/p[1]", "run", &[("text", "First")]),
        add("/body/p[1]", "run", &[("text", "Second"), ("bold", "true")]),
        add("/body/p[1]", "run", &[("text", "Third")]),
    ]);
    let history = |items: &[litchi_ops::BatchItem<'_>]| {
        blank
            .batch(items, BatchMode::BestEffort)
            .unwrap()
            .diagnostics()
            .snapshot_bytes()
    };
    assert_eq!(history(&rows), history(&rows[start..]));
}

#[test]
fn swaps_cannot_put_body_text_in_a_generated_index() {
    for name in ["table-of-content", "illustration-index"] {
        let file = document(
            "",
            &format!(
                r#"<text:{name}><text:index-body><text:p>Cached</text:p></text:index-body></text:{name}><text:p>Body</text:p>"#
            ),
        );
        let (a, b) = ("/body/p[1]", "/body/p[2]");
        for (from, to) in [(a, b), (b, a)] {
            let error = file.swap(from, to).unwrap_err();
            assert!(error.message().contains(name));
            assert!(error.message().contains("swap"), "{error}");
        }
    }
}

#[test]
fn cached_links_and_rich_runs_count_towards_the_operation_limit() {
    for (n, content) in [
        (3400, "plain"),
        (
            3000,
            r#"first <text:span text:style-name="Red">red</text:span> last"#,
        ),
    ] {
        let xml =
            format!(r#"<text:h text:outline-level="1">Heading</text:h><text:p>{content}</text:p>"#)
                .repeat(n);
        let styles = r##"<style:style style:name="Red" style:family="text"><style:text-properties fo:color="#ff0000"/></style:style>"##;
        let mut first = add("/body", "toc", &[]);
        first.index = Some(0);
        let source = String::from_utf8(document("", &xml).to_bytes().unwrap()).unwrap();
        let source = source.replace(
            "<office:automatic-styles/>",
            &format!("<office:automatic-styles>{styles}</office:automatic-styles>"),
        );
        let file = apply(
            &litchi_ops::open_bytes(source.into_bytes()).unwrap(),
            &[first],
        );
        let dump = file.dump().unwrap();
        assert!(dump.items().len() <= 10_000, "{n}: {}", dump.items().len());
        assert!(
            dump.warnings()
                .iter()
                .any(|w| w.message().contains("cached entries") && w.message().contains("/toc[1]"))
        );
        assert_eq!(
            dump.items()
                .iter()
                .filter(|item| item.kind.as_deref() == Some("heading"))
                .count(),
            // The coloured text keeps its runs, and headings take what is left.
            if n == 3400 { n } else { 999 }
        );
        assert_eq!(
            dump.warnings().iter().any(|w| w
                .message()
                .contains("skipped 2001 headings to stay within replay limits: /body/h[1000]")),
            n == 3000
        );
        assert!(
            dump.warnings()
                .iter()
                .all(|w| w.property_wire() != Some("color"))
        );
        let expected = if n == 3400 { "plain" } else { "first red last" };
        for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
            let done = create(FileFormat::Odt)
                .unwrap()
                .batch(dump.items(), mode)
                .unwrap();
            assert!(
                done.value()
                    .iter()
                    .all(|item| matches!(item, ItemResult::Applied(_)))
            );
            assert_eq!(text(done.file(), &format!("/body/p[{n}]")), expected);
            if n == 3000 {
                assert_eq!(text(done.file(), "/body/p[1]"), expected);
                check(done.file(), "/body/p[3000]/r[2]", &[("color", "#FF0000")]);
            }
        }
    }
}

#[test]
fn packed_paragraphs_replay_soft_breaks_before_other_runs() {
    let file = document(
        "",
        &format!(
            r#"{SIMPLE_INDEX}<text:p>A<text:line-break/>B</text:p><text:p>C<text:line-break/>D<text:span>E</text:span></text:p>"#
        ),
    );
    let dump = file.dump().unwrap();
    for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
        let result = create(FileFormat::Odt)
            .unwrap()
            .batch(dump.items(), mode)
            .unwrap();
        assert!(
            result
                .value()
                .iter()
                .all(|v| matches!(v, ItemResult::Applied(_)))
        );
        assert_eq!(text(result.file(), "/body/p[1]"), "A\nB");
        assert_eq!(text(result.file(), "/body/p[2]"), "C\nDE");
    }
}
