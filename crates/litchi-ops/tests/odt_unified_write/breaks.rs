//! Page and column breaks at paragraph boundaries.
use super::{
    FileFormat,
    marks::{add, apply, check, set},
    prop,
    regressions::document,
    reopen,
};
use litchi_ops::{BatchMode, Code, Props, create};

const P: &str = "/body/p[1]";
const FIRST: &str = "/body/p[1]/break[1]";
const SECOND: &str = "/body/p[2]/break[1]";

#[test]
fn add_query_switch_and_replay_breaks() {
    let base = create(FileFormat::Odt).unwrap();
    let mut first = add(P, "pagebreak", &[("type", "column")]);
    first.index = Some(0);
    let file = apply(
        &base,
        &[
            add("/body", "p", &[("text", "one")]),
            add("/body", "p", &[("text", "two")]),
            add("/body/p[2]", "pagebreak", &[]),
            first,
        ],
    );
    for doc in [
        &file,
        &reopen(&file),
        &apply(&base, file.dump().unwrap().items()),
    ] {
        check(doc, FIRST, &[("breakType", "column")]);
        check(doc, SECOND, &[("breakType", "page")]);
        assert_eq!(doc.query("break").unwrap().count(), 2);
        assert_eq!(prop(doc, P, "breakAfter"), None);
        assert_eq!(
            doc.set(FIRST, Props::from_wire([("breakType", "column")]))
                .unwrap()
                .to_bytes()
                .unwrap(),
            doc.to_bytes().unwrap()
        );
    }
    let commit = file
        .batch(
            &[
                set(FIRST, &[("breakType", "page")]),
                set(SECOND, &[("breakType", "column")]),
            ],
            BatchMode::Atomic,
        )
        .unwrap();
    check(commit.file(), P, &[("pageBreakBefore", "true")]);
    check(commit.file(), "/body/p[2]", &[("breakAfter", "column")]);
    assert_eq!(
        commit
            .patch()
            .inverse()
            .apply(commit.file())
            .unwrap()
            .to_bytes()
            .unwrap(),
        file.to_bytes().unwrap()
    );
    let back = apply(
        &file,
        &[
            set(FIRST, &[("breakType", "page")]),
            set(FIRST, &[("breakType", "column")]),
        ],
    );
    check(&back, FIRST, &[("breakType", "column")]);
}

#[test]
fn page_break_preserves_the_master_and_its_neighbour() {
    let styles = r#"<style:style style:name="Heading" style:family="paragraph" style:master-page-name="Landscape"><style:paragraph-properties fo:break-before="page"/></style:style>"#;
    let base = document(
        styles,
        r#"<text:p text:style-name="Heading">one</text:p><text:p text:style-name="Heading">two</text:p>"#,
    );
    let same = base
        .set(P, Props::from_wire([("pageBreakBefore", "true")]))
        .unwrap();
    assert_eq!(same.to_bytes().unwrap(), base.to_bytes().unwrap());
    let file = apply(&base, &[set(P, &[("pageBreakBefore", "false")])]);
    // Clearing the explicit property keeps the master page's transition.
    check(&file, P, &[("pageBreakBefore", "false")]);
    check(&file, FIRST, &[("breakType", "page")]);
    check(&file, "/body/p[2]/break[1]", &[("breakType", "page")]);
    assert!(
        String::from_utf8(file.to_bytes().unwrap())
            .unwrap()
            .contains(r#"style:master-page-name="Landscape""#)
    );
    for keys in [
        [("pageBreakBefore", "true"), ("BreakBefore", "column")],
        [("BreakBefore", "column"), ("pageBreakBefore", "true")],
    ] {
        let err = base.set(P, Props::from_wire(keys)).unwrap_err();
        assert_eq!(
            (err.code(), err.property_wire()),
            (Code::UnsupportedProperty, Some(keys[1].0))
        );
    }
}

#[test]
fn changing_to_another_master_keeps_an_explicit_page_break_in_either_order() {
    let styles = r#"<style:style style:name="A" style:family="paragraph" style:master-page-name="First"><style:paragraph-properties fo:break-before="page"/></style:style><style:style style:name="B" style:family="paragraph" style:master-page-name="Landscape"><style:paragraph-properties fo:break-before="auto"/></style:style>"#;
    let base = document(
        styles,
        r#"<text:p text:style-name="A">one</text:p><text:p text:style-name="A">two</text:p>"#,
    );
    for pairs in [
        [("style", "B"), ("pageBreakBefore", "true")],
        [("pageBreakBefore", "true"), ("style", "B")],
    ] {
        let changed = apply(&base, &[set(P, &pairs)]);
        check(&changed, P, &pairs);
        check(&changed, "/body/p[2]", &[("style", "A")]);
        check(&changed, FIRST, &[("breakType", "page")]);
        assert!(
            String::from_utf8(changed.to_bytes().unwrap())
                .unwrap()
                .contains(r#"style:master-page-name="Landscape""#)
        );
    }
}

#[test]
fn opposite_breaks_cannot_displace_each_other() {
    let base = create(FileFormat::Odt).unwrap();
    let file = apply(&base, &[add("/body", "p", &[("text", "one")])]);
    let mut before = add(P, "pagebreak", &[("type", "page")]);
    before.index = Some(0);
    let after = add(P, "pagebreak", &[("type", "column")]);
    for [first, last] in [[before.clone(), after.clone()], [after, before]] {
        let doc = apply(&file, &[first]);
        assert!(doc.apply(&last).is_err());
    }
    for pairs in [
        [("breakBefore", "page"), ("breakAfter", "column")],
        [("breakAfter", "column"), ("breakBefore", "page")],
    ] {
        let error = file.set(P, Props::from_wire(pairs)).unwrap_err();
        assert_eq!(error.property_wire(), Some(pairs[1].0));
    }
}
#[test]
fn legacy_opposite_breaks_keep_writers_last_boundary() {
    for (order, expected) in [
        (
            r#"fo:break-before="page" fo:break-after="column""#,
            "column",
        ),
        (r#"fo:break-after="column" fo:break-before="page""#, "page"),
    ] {
        let file = document(
            &format!(
                r#"<style:style style:name="P" style:family="paragraph"><style:paragraph-properties {order}/></style:style>"#
            ),
            r#"<text:p text:style-name="P">test</text:p>"#,
        );
        let copy = apply(
            &create(FileFormat::Odt).unwrap(),
            file.dump().unwrap().items(),
        );
        for d in [&file, &copy] {
            assert_eq!(d.query("break").unwrap().count(), 1);
            check(d, FIRST, &[("breakType", expected)]);
        }
    }
}

#[test]
fn implicit_breaks_and_restarts_are_visible() {
    for extra in ["", r#"fo:break-before="page""#, r#"fo:break-before="auto""#] {
        let file = document(
            &format!(
                r#"<style:style style:name="First" style:family="paragraph" style:master-page-name="First_20_Page"><style:paragraph-properties style:page-number="5" {extra}/></style:style>"#
            ),
            r#"<text:p>one</text:p><text:p text:style-name="First">two</text:p>"#,
        );
        check(&file, "/body/p[2]/break[1]", &[("breakType", "page")]);
        let dump = file.dump().unwrap();
        assert!(
            dump.warnings()
                .iter()
                .any(|w| w.to_string().contains("page number"))
        );
        if extra.contains("auto") {
            let props = dump.items()[2].props.as_ref().unwrap();
            assert_eq!(
                props.get(litchi_ops::Key::wire("pageBreakBefore")),
                Some(&litchi_ops::PropValue::Bool(false))
            );
        }
        let rebuilt = apply(&create(FileFormat::Odt).unwrap(), dump.items());
        check(&rebuilt, "/body/p[2]/break[1]", &[("breakType", "page")]);
    }
}

#[test]
fn numbered_paragraph_breaks_keep_the_list_reference() {
    let blank = create(FileFormat::Odt).unwrap();
    let file = apply(
        &blank,
        &[
            add("/numbering", "abstractNum", &[("format", "upperRoman")]),
            add("/body", "p", &[("text", "first"), ("numId", "1")]),
            set(P, &[("breakAfter", "column")]),
        ],
    );
    for source in [&file, &apply(&blank, file.dump().unwrap().items())] {
        check(source, P, &[("numId", "1"), ("breakAfter", "column")]);
    }
}

#[test]
fn extra_breaks_give_way_to_existing_settings_at_the_item_limit() {
    let styles = r#"<style:default-style style:family="paragraph"><style:text-properties fo:font-size="14pt"/></style:default-style><style:style style:name="End" style:family="paragraph"><style:paragraph-properties fo:break-after="column"/></style:style>"#;
    let limit = litchi_ops::transaction::SemanticLimits::default().max_operations();
    let body = format!(
        r#"{}<text:p text:style-name="End"/>"#,
        "<text:p/>".repeat(limit - 3)
    );
    let dump = document(styles, &body).dump().unwrap();
    assert_eq!(dump.items().len(), limit);
    assert_eq!(dump.items().last().unwrap().path.as_deref(), Some("/"));
    assert!(
        dump.warnings()
            .iter()
            .any(|w| w.message().contains("break"))
    );
    let copy = apply(&create(FileFormat::Odt).unwrap(), dump.items());
    assert_eq!(copy.query("break").unwrap().count(), 0);
    check(&copy, "/", &[("docDefaults.fontSize", "14pt")]);
}

#[test]
fn break_changes_require_stable_namespace_prefixes() {
    use super::comment_namespaces::refused;
    use litchi_ops::{
        ItemResult,
        batch::{Options, Unsupported},
    };
    let source = document(
        r#"<style:style style:name="A" style:family="paragraph" style:master-page-name="M"><style:paragraph-properties fo:break-after="page"/></style:style>"#,
        r#"<text:p xmlns:office="urn:foreign">a</text:p><text:p text:style-name="A">b</text:p>"#,
    );
    for key in ["BreakBefore", "bReAkAfter"] {
        let props = [("text", "changed"), (key, "column")];
        for item in [set(P, &props), add("/body", "p", &props)] {
            refused(&source, item.clone(), key);
            for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
                let opts = Options::new().mode(mode).unsupported(Unsupported::Warn);
                let commit = source
                    .batch_with(std::slice::from_ref(&item), &opts)
                    .unwrap();
                let ItemResult::Applied(result) = &commit.value()[0] else {
                    panic!("{key}")
                };
                assert_eq!(result.warnings[0].property_wire(), Some(key));
                let target = if item.command == "set" {
                    P
                } else {
                    "/body/p[3]"
                };
                check(commit.file(), target, &[("text", "changed")]);
            }
        }
    }
    refused(&source, add(P, "pagebreak", &[]), "pagebreak");
    refused(&source, add(P, "pagebreak", &[("TyPe", "page")]), "TyPe");
    refused(
        &source,
        set(SECOND, &[("BreakType", "column")]),
        "BreakType",
    );
    assert_eq!(source.query("break").unwrap().count(), 0);
    assert!(prop(&source, "/body/p[2]", "breakAfter").is_none());
    let changed = apply(&source, &[set(P, &[("pageBreakBefore", "true")])]);
    check(&changed, P, &[("pageBreakBefore", "true")]);
    let replayed = apply(
        &create(FileFormat::Odt).unwrap(),
        changed.dump().unwrap().items(),
    );
    check(&replayed, P, &[("pageBreakBefore", "true")]);
    assert!(prop(&replayed, "/body/p[2]", "breakAfter").is_none());
}

#[test]
fn unavailable_breaks_never_hide_a_legacy_assignment() {
    use litchi_ops::{
        ItemResult,
        batch::{Options, Unsupported},
    };
    let base = document("", r#"<text:p xmlns:loext="urn:foreign">Intro</text:p>"#);
    let opts = Options::new().unsupported(Unsupported::Warn);
    for key in ["BrEAkAfter", "bREakBefore"] {
        let page = ("pageBreakBefore", "true");
        let extra = (key, "column");
        for props in [
            [("text", "Next"), extra, page],
            [("text", "Next"), page, extra],
        ] {
            for (item, path) in [
                (add("/body", "paragraph", &props), "/body/p[2]"),
                (set(P, &props), P),
            ] {
                super::comment_namespaces::refused(&base, item.clone(), key);
                let single = base.apply_with(&item, &opts).unwrap();
                assert_eq!(single.value().warnings.len(), 1);
                assert_eq!(single.value().warnings[0].property_wire(), Some(key));
                check(single.file(), path, &[("text", "Next"), page]);
                for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
                    let result = base.batch_with([&item], &opts.mode(mode)).unwrap();
                    let ItemResult::Applied(change) = &result.value()[0] else {
                        panic!("{key}")
                    };
                    assert_eq!(change.warnings.len(), 1);
                    assert_eq!(change.warnings[0].property_wire(), Some(key));
                    assert!(result.file().to_bytes().unwrap() == single.file().to_bytes().unwrap());
                }
            }
        }
        for props in [
            [("pageBreakBefore", "bad"), extra],
            [extra, ("pageBreakBefore", "bad")],
        ] {
            super::comment_namespaces::refused(&base, add("/body", "paragraph", &props), key);
            super::comment_namespaces::refused(&base, set(P, &props), key);
        }
    }
}

#[test]
fn registered_break_spellings_report_the_supplied_name() {
    use super::comment_namespaces::{refused, source};
    let xml = String::from_utf8(source("<text:p>body</text:p>").to_bytes().unwrap()).unwrap();
    let file = super::open_bytes(
        xml.replace(
            "urn:org:documentfoundation:names:experimental:office:xmlns:loext:1.0",
            "urn:custom",
        )
        .into_bytes(),
    )
    .unwrap();
    for alias in ["br", "break", "pagebreak", "Br"] {
        refused(&file, add(P, alias, &[]), alias);
        for property in ["TyPe", "bReakType"] {
            refused(&file, add(P, alias, &[(property, "column")]), property);
            refused(
                &file,
                add(P, alias, &[("text", "one\ntwo"), (property, "column")]),
                property,
            );
        }
    }
}
