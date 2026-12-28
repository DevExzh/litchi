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
