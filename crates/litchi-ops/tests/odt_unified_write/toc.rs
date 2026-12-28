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
        let same = file.apply(&set(PATH, &[(key, &value)])).unwrap();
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
            source
                .apply(&set(PATH, &[(key, value)]))
                .unwrap_err()
                .code(),
            Code::InvalidValue
        );
    }
    assert!(
        source
            .apply(&set(PATH, &[("title", "A"), ("Title", "B")]))
            .is_err()
    );
}
