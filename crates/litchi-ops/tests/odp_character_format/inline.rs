//! Object boundaries in displayed text, including non-ASCII text and zero-width notes.
use super::{BOX, content, prop, reopen};
use litchi_ops::{BatchItem, BatchMode, File, ItemResult, Key, Props, props};

const P: &str = "/slide[1]/shape[1]/p[1]";
const FIELD: &str = "<text:page-number>1</text:page-number>";
const LINK: &str = r#"<text:a xlink:href="https://example.org" office:title="kept">Site</text:a>"#;
const NOTE: &str = r#"<text:note text:id="ft1" text:note-class="footnote"><text:note-citation>1</text:note-citation><text:note-body><text:p>Foot</text:p></text:note-body></text:note>"#;

fn presentations(mode: &str, paragraphs: &str) -> [File; 3] {
    let [zip, flat] = super::batches::presentations(mode, paragraphs);
    let xml = markup(&flat)
        .replace(
            "<draw:text-box>",
            "<draw:text-box>\n    <text:list>\n      <text:list-item>\n        ",
        )
        .replace(
            "</text:p><text:p>",
            "</text:p>\n      </text:list-item>\n      <text:list-item>\n        <text:p>",
        )
        .replace(
            "</draw:text-box>",
            "\n      </text:list-item>\n    </text:list>\n  </draw:text-box>",
        );
    [zip, flat, litchi_ops::open_bytes(xml.into_bytes()).unwrap()]
}

fn markup(file: &File) -> String {
    let bytes = file.to_bytes().unwrap();
    if bytes.starts_with(b"PK") {
        content(file)
    } else {
        String::from_utf8(bytes).unwrap()
    }
}

fn item<'a>(path: &'a str, props: Props<'a>) -> BatchItem<'a> {
    let mut item = BatchItem::new("set");
    item.path = Some(path.into());
    item.props = Some(props);
    item
}
fn text(file: &File, path: &str) -> String {
    file.get(path)
        .unwrap()
        .view()
        .text()
        .unwrap()
        .unwrap()
        .into_owned()
}

#[test]
fn surrounding_text_keeps_fields_links_notes_and_controls() {
    let middle = format!("{FIELD} {LINK}<text:tab></text:tab>京<text:line-break/>Next");
    let body = format!("<text:p>Å {middle} here{NOTE}!</text:p><text:p>Other</text:p>");
    for file in presentations("lr-tb", &body) {
        for (path, tail) in [(P, ""), (BOX, "\nOther")] {
            let old = text(&file, path);
            let new = format!("É 1 Site\t京\nNext there!{tail}");
            let change = item(path, Props::from_wire([("text", new.as_str())]));
            let saved = file.apply(&change).unwrap();
            assert!(saved.value().warnings.is_empty());
            let edited = reopen(saved.file());
            assert_eq!(text(&edited, path), new);
            assert!(markup(&edited).contains(&middle));
            assert!(markup(&edited).contains(NOTE));
            assert_eq!(
                edited.apply(&change).unwrap().file().to_bytes().unwrap(),
                edited.to_bytes().unwrap()
            );
            let back = item(path, Props::from_wire([("text", old.as_str())]));
            for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
                let batch = file.batch(&[change.clone(), back.clone()], mode).unwrap();
                assert_eq!(text(batch.file(), path), old);
                assert!(markup(batch.file()).contains(&middle));
                assert_eq!(
                    batch
                        .patch()
                        .inverse()
                        .apply(batch.file())
                        .unwrap()
                        .to_bytes()
                        .unwrap(),
                    file.to_bytes().unwrap()
                );
            }
        }
    }
}

#[test]
fn a_covered_object_is_named_on_the_right_item_and_a_control_goes_silently() {
    for (object, display, warning) in [
        (FIELD, "1", Some("text:page-number")),
        (LINK, "Site", Some("hyperlink")),
        (NOTE, "", Some("note")),
        ("<text:tab/>", "\t", None),
        ("<text:line-break/>", "\n", None),
    ] {
        let body = format!("<text:p>ab{object}cd</text:p><text:p>other</text:p>");
        for file in presentations("lr-tb", &body) {
            let find = format!("b{display}c");
            for props in [
                Props::from_wire([("text", "aXd")]),
                Props::from_wire([("find", find.as_str()), ("replace", "X")]),
            ] {
                let edit = item(P, props);
                let result = file.apply(&edit).unwrap();
                assert_eq!(text(result.file(), P), "aXd");
                assert!(!markup(result.file()).contains(object));
                let warnings = &result.value().warnings;
                assert_eq!(warnings.len(), usize::from(warning.is_some()), "{object}");
                assert!(warning.is_none_or(|name| warnings[0].message().contains(name)));
                let prior = item(
                    "/slide[1]/shape[1]/p[2]",
                    Props::from_wire([("text", "new")]),
                );
                for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
                    let batch = file.batch(&[prior.clone(), edit.clone()], mode).unwrap();
                    assert_eq!(text(batch.file(), P), "aXd");
                    assert!(
                        matches!(&batch.value()[1],ItemResult::Applied(a) if a.warnings.len()==usize::from(warning.is_some()) && a.warnings.iter().all(|w| w.item()==Some(1)))
                    );
                    assert_eq!(
                        batch
                            .patch()
                            .inverse()
                            .apply(batch.file())
                            .unwrap()
                            .to_bytes()
                            .unwrap(),
                        file.to_bytes().unwrap()
                    );
                }
            }
        }
    }
}

#[test]
fn formatting_after_an_edit_uses_the_retained_runs() {
    let body = format!(
        "<text:p>Left {FIELD} <text:span text:style-name=\"It\">{LINK}</text:span></text:p>"
    );
    for file in presentations("lr-tb", &body) {
        for props in [
            props! {Key::wire("italic")=>false,Key::wire("text")=>"See Site"},
            props! {Key::wire("text")=>"See Site",Key::wire("italic")=>false},
        ] {
            let saved = reopen(&file.set(P, props).unwrap());
            assert_eq!(text(&saved, P), "See Site");
            assert_eq!(
                prop(&saved, "/slide[1]/shape[1]/p[1]/r[2]", "italic").as_deref(),
                Some("false")
            );
            assert!(!markup(&saved).contains("text:page-number"));
        }
    }
}

#[test]
fn replacing_the_copy_keeps_the_original_and_applies_the_overrides() {
    for file in presentations("lr-tb", &format!("<text:p>Left {FIELD}</text:p>")) {
        let mut copy = BatchItem::new("add");
        copy.parent = Some(BOX.into());
        copy.from = Some(P.into());
        copy.props = Some(Props::from_wire([
            ("text", "Edited 1"),
            ("align", "center"),
        ]));
        let saved = file.apply(&copy).unwrap();
        assert_eq!(text(saved.file(), BOX), "Left 1\nEdited 1");
        assert_eq!(markup(saved.file()).matches(FIELD).count(), 2);
        assert_eq!(
            prop(saved.file(), "/slide[1]/shape[1]/p[2]", "align").as_deref(),
            Some("center")
        );
    }
}

#[test]
fn a_run_replacement_reports_only_a_computed_field() {
    for (body, warning) in [
        (FIELD, Some("text:page-number")),
        ("a<text:tab/>b", None),
        ("c<text:line-break/>d", None),
    ] {
        for file in presentations("lr-tb", &format!("<text:p>{body}</text:p>")) {
            let edit = item(super::FIRST, Props::from_wire([("text", "new")]));
            let saved = file.apply(&edit).unwrap();
            assert_eq!(text(saved.file(), P), "new");
            let warnings = &saved.value().warnings;
            assert_eq!(warnings.len(), usize::from(warning.is_some()));
            assert!(warning.is_none_or(|name| warnings[0].message().contains(name)));
            assert_eq!(
                saved
                    .patch()
                    .inverse()
                    .apply(saved.file())
                    .unwrap()
                    .to_bytes()
                    .unwrap(),
                file.to_bytes().unwrap()
            );
        }
    }
}

#[test]
fn independent_object_edits_share_one_commit() {
    let source = format!("<text:p>Left {FIELD}</text:p>").repeat(40);
    for f in presentations("lr-tb", &source) {
        let calls = (1..=40)
            .map(|n| {
                let mut i = item(P, Props::from_wire([("text", "New")]));
                i.path = Some(format!("{BOX}/p[{n}]").into());
                i
            })
            .collect::<Vec<_>>();
        let result = f.batch(&calls, BatchMode::Atomic).unwrap();
        assert_eq!(result.diagnostics().commits(), 1);
        for (i, r) in result.value().iter().enumerate() {
            assert!(
                matches!(r,ItemResult::Applied(a) if a.warnings.len()==1 && a.warnings[0].item()==Some(i))
            );
        }
    }
}

#[test]
fn an_exact_find_covers_one_link_while_a_partial_label_stays_linked() {
    let body = format!("<text:p>Go {LINK} now</text:p>");
    for f in presentations("lr-tb", &body) {
        for (find, expected, removed) in [("Site", "Go X now", true), ("it", "Go SXe now", false)] {
            let cmd = item(P, Props::from_wire([("find", find), ("replace", "X")]));
            let commit = f.apply(&cmd).unwrap();
            assert_eq!(text(commit.file(), P), expected);
            assert_eq!(commit.value().warnings.len(), usize::from(removed));
            assert_eq!(
                markup(commit.file()).contains("https://example.org"),
                !removed
            );
        }
    }
}

#[test]
fn collapsed_spaces_follow_the_new_text_edges() {
    let link = LINK.replace("Site", "Site ");
    for (body, value) in [
        (format!("{link}B"), "Site "),
        (link, "Site!"),
        (format!("A {NOTE} B"), " B"),
        (format!("A {NOTE}"), "A!"),
        (format!("A {NOTE} B"), "A!B"),
        (format!("A x B {FIELD}"), "A  B 1"),
        (format!("A {NOTE} B"), "AZ B"),
        (format!("A {NOTE} {NOTE}<text:tab/>"), "A!\t"),
        (format!("A<text:line-break/> {NOTE} B"), "ACB"),
        (
            format!("A {NOTE}<text:a xlink:href=\"u\"> B</text:a>"),
            "AB",
        ),
    ] {
        for file in presentations("lr-tb", &format!("<text:p>{body}</text:p>")) {
            let saved = file.set(P, props! {Key::wire("text")=>value}).unwrap();
            assert_eq!(text(&reopen(&saved), P), value);
        }
    }
}
