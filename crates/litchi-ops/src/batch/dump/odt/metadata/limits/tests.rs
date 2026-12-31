use super::{certainly_fits, retained};
use crate::batch::{ItemResult, SourceLimits, from_bytes};
use crate::{BatchMode, create};
use base64::{Engine, engine::general_purpose::STANDARD};
use litchi_core::FileFormat;
use serde_json::json;

#[test]
fn compressed_history_bounds_both_replay_modes() {
    let blank = create(FileFormat::Odt).unwrap();
    let mut seed = 0xaba9_126d_u32;
    let mut pick = |n: usize| {
        seed = seed.wrapping_mul(1664525).wrapping_add(1013904223);
        (seed >> 8) as usize % n
    };
    let image = std::fs::read(concat!(
        env!("CARGO_MANIFEST_DIR"),
        "/../../test-data/images/jpg/abstract3.jpg"
    ))
    .unwrap();
    let src = format!("data:image/jpeg;base64,{}", STANDARD.encode(image));
    let mut commands = 0;
    for case in 0..8 {
        let mut rows = Vec::new();
        let count = 8 + pick(12);
        let cover = 1 + pick(count);
        for p in 1..=count {
            let mut paragraph = json!({"command":"add", "parent":"/body", "type":"paragraph"});
            if pick(3) == 0 {
                paragraph["props"] = json!({"spaceBefore":format!("{}pt",pick(40)), "bold":true});
            }
            if p == cover || pick(5) == 0 {
                let key = if pick(2) == 0 {
                    "breakAfter"
                } else {
                    "breakBefore"
                };
                paragraph["props"][key] = json!(if key == "breakAfter" && pick(2) == 0 {
                    "page"
                } else {
                    "column"
                });
            }
            rows.push(paragraph);
            let parent = format!("/body/p[{p}]");
            if p == cover && case % 2 == 0 {
                rows.push(
                    json!({"command":"add", "parent":parent, "type":"picture","props":{"src":src}}),
                );
            }
            for _ in 0..pick(7) {
                let mut text = "Start".to_owned();
                for _ in 0..pick(80) {
                    text.push_str(
                        ["<", " ", "é", "&", "  ", "\t", "β", "'", "文", "Test"][pick(10)],
                    );
                }
                let mut props = json!({"text":text});
                if pick(2) == 0 {
                    props["bold"] = json!(true);
                    props["color"] = json!(format!("#{:06X}", pick(1 << 24)));
                    props["font"] = json!(format!("Font {}", pick(70)));
                }
                rows.push(json!({"command":"add", "parent":parent,"type":"run","props":props}));
            }
        }
        rows.push(json!({"command":"add","parent":"/body","type":"table","props":{"rows":1+pick(6),"cols":1+pick(4)}}));
        rows.push(json!({"command":"set","path":"/","props":{"title":"Guide","docDefaults.fontSize":"14pt","marginGutter":"12pt","pageWidth":"21cm"}}));
        for n in 0..=pick(6) {
            let mut props = json!({"text": "A & B's <note> ".repeat(pick(20)), "author":"Ed",
                                   "initials":"EA", "date":"2026-01-01", "done":pick(2) == 1});
            if n == 0 {
                props["range"] = json!(true);
                props["endParagraph"] = json!(count);
            } else {
                props["parentId"] = json!(1 + pick(n));
            }
            rows.push(
                json!({"command":"add", "parent":"/body/p[1]", "type":"comment","props":props}),
            );
        }
        let wire = serde_json::to_vec(&rows).unwrap();
        let source = from_bytes(&wire, &SourceLimits::default()).unwrap();
        let file = blank.batch(&source, BatchMode::Atomic).unwrap().into_file();
        let dump = file.dump().unwrap();
        let items = dump.items();
        commands += items.len();
        assert!(
            items
                .iter()
                .any(|item| item.kind.as_deref() == Some("comment"))
        );
        assert!(items.iter().any(|item| item.command == "set"
            && item.props.as_ref().is_some_and(|p| {
                p.iter()
                    .any(|(key, _)| matches!(key.as_str(), "breakBefore" | "breakAfter"))
            })));
        assert!(certainly_fits(items));
        for end in [items.len() / 2, items.len()] {
            let items = &items[..end];
            let bound = retained(&mut items.iter());
            for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
                let done = blank.batch(items, mode).unwrap();
                assert!(
                    !done
                        .value()
                        .iter()
                        .any(|r| matches!(r, ItemResult::Failed(_)))
                );
                let actual = done.diagnostics().snapshot_bytes();
                assert!(
                    actual <= bound,
                    "case {case} {mode:?}, {end} commands, {actual} > {bound}"
                );
            }
        }
    }
    assert!(commands > 300);
}

#[test]
fn ordinary_guides_fit_without_a_trial() {
    use crate::{BatchItem, Props};

    // Use run counts and payload lengths from ordinary formatted guides.
    for (paragraphs, runs, picture) in [(136, 1274, 0), (54, 482, 184_626)] {
        let mut items = Vec::new();
        let mut push = |kind: &'static str, props: Props<'static>| {
            let mut item = BatchItem::new("add");
            item.kind = Some(kind.into());
            item.props = Some(props);
            items.push(item);
        };
        for i in 0..paragraphs {
            let props = if i % 5 == 0 {
                Props::from_wire([
                    ("bold", "true"),
                    ("size", "16pt"),
                    ("spaceBefore", "9pt"),
                    ("spaceAfter", "6pt"),
                ])
            } else {
                Props::new()
            };
            push("paragraph", props);
        }
        if picture > 0 {
            push("picture", Props::from_wire([("src", "a".repeat(picture))]));
        }
        for i in 0..runs {
            let mut props = Props::from_wire([("text", "a".repeat(30))]);
            if i % 2 == 0 {
                props.push(crate::Key::wire("bold"), true);
            }
            push("run", props);
        }
        push(
            "comment",
            Props::from_wire([("text", "check"), ("author", "Ed")]),
        );
        let mut set = BatchItem::new("set");
        set.props = Some(Props::from_wire([
            ("title", "Guide"),
            ("docDefaults.fontSize", "12pt"),
        ]));
        items.push(set);
        assert!(certainly_fits(&items));
    }
}

#[test]
fn a_comment_with_many_xml_events_needs_a_trial() {
    use crate::{BatchItem, Props};
    for field in ["text", "author", "initials"] {
        let mut item = BatchItem::new("add");
        item.kind = Some("comment".into());
        item.props = Some(Props::from_wire([(field, "&".repeat(1_000_000))]));
        assert!(!certainly_fits(&[item]), "{field}");
    }
}

#[test]
fn only_a_large_comment_needs_both_trial_modes() {
    use crate::batch::dump::trial::REPLAYS;

    let blank = create(FileFormat::Odt).unwrap();
    for (length, expected) in [(20, 0), (80_000, 2)] {
        let commands = json!([
            {"command": "add", "parent": "/body", "type": "paragraph"},
            {"command": "add", "parent": "/body/p[1]", "type": "comment",
             "props": {"text": "&".repeat(length)}}
        ]);
        let wire = serde_json::to_vec(&commands).unwrap();
        let source = from_bytes(&wire, &SourceLimits::default()).unwrap();
        let file = blank.batch(&source, BatchMode::Atomic).unwrap().into_file();
        REPLAYS.set(0);
        let dump = file.dump().unwrap();
        assert_eq!(REPLAYS.get(), expected);
        assert_eq!(
            dump.items().last().unwrap().kind.as_deref(),
            Some("comment")
        );
    }
}

fn check_charge(blank: &crate::File, items: &[crate::BatchItem<'static>], name: &str) {
    // The estimate for an outline must hold for any dump as well.
    let outline = crate::batch::dump::odt::toc::room::charge(items);
    let bound = retained(&mut items.iter()).min(outline);
    for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
        let replay = blank.batch(items, mode).unwrap();
        assert!(
            replay
                .value()
                .iter()
                .all(|r| !matches!(r, ItemResult::Failed(_))),
            "{name}"
        );
        let actual = replay.diagnostics().snapshot_bytes();
        assert!(actual <= bound, "{name} {mode:?}: {actual} > {bound}");
    }
}

#[test]
fn repeated_short_runs_are_certain_without_trial() {
    use crate::batch::dump::trial::REPLAYS;
    let blank = create(FileFormat::Odt).unwrap();
    let spans =
        "<text:span>start</text:span><text:span>middle</text:span><text:span>end</text:span>";
    for (name, style, mark) in [
        (
            "comment",
            "",
            r#"<office:annotation office:name="1"><text:p>Single</text:p></office:annotation><office:annotation-end office:name="1"/>"#,
        ),
        ("page break", r#" text:style-name="Break""#, ""),
    ] {
        let mut body = format!("<text:p>{spans}</text:p>").repeat(699);
        body.push_str(&format!("<text:p{style}>{spans}{mark}</text:p>"));
        let xml = format!(
            r#"<office:document office:mimetype="application/vnd.oasis.opendocument.text" office:version="1.3" xmlns:office="urn:oasis:names:tc:opendocument:xmlns:office:1.0" xmlns:text="urn:oasis:names:tc:opendocument:xmlns:text:1.0" xmlns:style="urn:oasis:names:tc:opendocument:xmlns:style:1.0" xmlns:fo="urn:oasis:names:tc:opendocument:xmlns:xsl-fo-compatible:1.0"><office:styles/><office:automatic-styles><style:style style:family="paragraph" style:name="Break"><style:paragraph-properties fo:break-after="page"/></style:style></office:automatic-styles><office:body><office:text>{body}</office:text></office:body></office:document>"#
        );
        let source = crate::open_bytes(xml.into_bytes()).unwrap();
        REPLAYS.set(0);
        let dump = source.dump().unwrap();
        let items = dump.items();
        assert_eq!(REPLAYS.get(), 0, "{name}");
        assert!(certainly_fits(items), "{name}");
        assert!(items.len() >= 2801);
        check_charge(&blank, items, name);
    }
}

#[test]
fn fixture_replays_never_exceed_the_history_bound() {
    let blank = create(FileFormat::Odt).unwrap();
    let mut dirs = vec![std::path::Path::new(env!("CARGO_MANIFEST_DIR")).join("../../test-data")];
    let mut checked = 0;
    while let Some(dir) = dirs.pop() {
        for entry in std::fs::read_dir(dir).unwrap() {
            let entry = entry.unwrap();
            let path = entry.path();
            if entry.file_type().unwrap().is_dir() {
                dirs.push(path);
                continue;
            }
            if !matches!(
                path.extension().and_then(|e| e.to_str()),
                Some("odt" | "fodt")
            ) {
                continue;
            }
            // Some malformed corpus inputs have no dump.
            let Ok(dump) =
                crate::open_bytes(std::fs::read(&path).unwrap()).and_then(|file| file.dump())
            else {
                continue;
            };
            check_charge(&blank, dump.items(), &path.to_string_lossy());
            checked += 1;
        }
    }
    assert!(checked > 0);
}

#[test]
fn a_comment_at_the_operation_limit_needs_no_replay() {
    use crate::batch::dump::trial::REPLAYS;
    let limit = crate::transaction::SemanticLimits::default().max_operations();
    let paragraphs = "<text:p>x</text:p>".repeat(limit / 2 - 2);
    let comment = "<office:annotation><text:p>check</text:p></office:annotation>";
    for tail in [comment.to_owned(), comment.repeat(2)] {
        let xml = format!(
            r#"<office:document office:mimetype="application/vnd.oasis.opendocument.text" office:version="1.3"
            xmlns:office="urn:oasis:names:tc:opendocument:xmlns:office:1.0" xmlns:text="urn:oasis:names:tc:opendocument:xmlns:text:1.0">
            <office:body><office:text>{paragraphs}<text:p>y{tail}</text:p></office:text></office:body></office:document>"#
        );
        let source = crate::open_bytes(xml.into_bytes()).unwrap();
        REPLAYS.set(0);
        let dump = source.dump().unwrap();
        assert_eq!(REPLAYS.get(), 0);
        assert_eq!(dump.items().len(), limit);
        assert_eq!(
            dump.items().last().unwrap().kind.as_deref(),
            Some("comment")
        );
    }
}

#[test]
fn one_trial_finds_the_last_independent_comment_that_replays() {
    use crate::batch::dump::trial::{REPLAYS, odt_prefix};
    use crate::{BatchItem, Props};
    let mut paragraph = BatchItem::new("add");
    paragraph.kind = Some("paragraph".into());
    paragraph.parent = Some("/body".into());
    let mut items = vec![crate::batch::dump::meta(), paragraph];
    for parent in ["/body/p[1]", "/body/p[2]", "/body/p[1]"] {
        let mut item = BatchItem::new("add");
        item.kind = Some("comment".into());
        item.parent = Some(parent.into());
        item.props = Some(Props::from_wire([("text", "check")]));
        items.push(item);
    }
    REPLAYS.set(0);
    assert_eq!(odt_prefix(&items, 2), Some(3));
    assert_eq!(REPLAYS.get(), 2, "once per mode");
    assert_eq!(odt_prefix(&items, 4), None);
}

/// The paragraphs alone exceed the history in one step, so no comment is
/// tried with them again.
#[test]
fn a_body_that_does_not_replay_costs_one_trial() {
    use crate::batch::dump::trial::{REPLAYS, odt_prefix};
    use crate::{BatchItem, Props, transaction::SemanticLimits};
    let count = SemanticLimits::default().max_operations() + 1;
    let mut paragraph = BatchItem::new("add");
    paragraph.kind = Some("paragraph".into());
    paragraph.parent = Some("/body".into());
    let mut items = vec![crate::batch::dump::meta()];
    items.resize(count, paragraph);
    let mut comment = BatchItem::new("add");
    comment.kind = Some("comment".into());
    comment.parent = Some("/body/p[1]".into());
    comment.props = Some(Props::from_wire([("text", "check")]));
    items.push(comment);
    REPLAYS.set(0);
    assert_eq!(odt_prefix(&items, count), Some(count));
    assert_eq!(REPLAYS.get(), 1);
}

#[test]
fn compressed_estimate_covers_individual_unpacked_publications() {
    use crate::batch::dump::trial::REPLAYS;
    let text = "a".repeat(10_000);
    let paragraphs = format!("<text:p>{text}</text:p>").repeat(120);
    let xml = format!(
        r#"<office:document office:mimetype="application/vnd.oasis.opendocument.text" office:version="1.3"
        xmlns:office="urn:oasis:names:tc:opendocument:xmlns:office:1.0" xmlns:text="urn:oasis:names:tc:opendocument:xmlns:text:1.0">
        <office:body><office:text>{paragraphs}<text:p>y<office:annotation><text:p>Check</text:p></office:annotation></text:p></office:text></office:body></office:document>"#
    );
    REPLAYS.set(0);
    let dump = crate::open_bytes(xml.into_bytes()).unwrap().dump().unwrap();
    let items = dump.items();
    assert_eq!(REPLAYS.get(), 0);
    assert!(!certainly_fits(items));
    assert!(!items.iter().any(super::starts_outline));
    assert_eq!(items[2].kind.as_deref(), Some("run"));
    check_charge(&create(FileFormat::Odt).unwrap(), items, "unpacked");
}
