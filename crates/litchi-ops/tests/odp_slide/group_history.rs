//! Replay under both history policies when groups expand into separate edits.
use super::FLAT;
use litchi_ops::BatchMode;

fn noisy_text(len: usize) -> String {
    let mut state = 179_u32;
    let alphabet = b"abcdefghijklmnopqrstuvwxyzABCDEFGHIJKLMNOPQRSTUVWXYZ0123456789+/";
    (0..len)
        .map(|_| {
            state ^= state << 13;
            state ^= state >> 17;
            state ^= state << 5;
            alphabet[(state % 64) as usize] as char
        })
        .collect()
}

#[test]
fn grouped_replay_retains_the_large_ungrouped_story() {
    let story = noisy_text(1_000_000);
    let frame = |s: &str| {
        format!(
            r#"<d:frame svg:width="3cm" svg:height="2cm"><d:text-box><text:p>{s}</text:p></d:text-box></d:frame>"#
        )
    };
    let groups = format!("<d:g>{}{}</d:g>", frame("L"), frame("R")).repeat(75);
    let xml = FLAT.replace("<p:notes>", &format!("{}{groups}<p:notes>", frame(&story)));
    let file = litchi_ops::open_bytes(xml.into_bytes()).unwrap();
    let dump = file.dump().unwrap();
    let blank = litchi_ops::create(litchi_core::FileFormat::Odp).unwrap();
    for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
        let replay = blank.batch(dump.items(), mode).unwrap();
        assert_eq!(replay.file().query("group").unwrap().count(), 75);
        assert_eq!(
            replay
                .file()
                .get("/slide[1]/shape[1]")
                .unwrap()
                .view()
                .text()
                .unwrap()
                .as_deref(),
            Some(story.as_str())
        );
    }
}

#[test]
fn best_effort_replay_shares_snapshots_and_recovers_at_the_bad_item() {
    use litchi_ops::{BatchItem, ItemResult, Props};
    let blank = litchi_ops::create(litchi_core::FileFormat::Odp).unwrap();
    let mut items = blank.dump().unwrap().into_items();
    let initial = items.len();
    for _ in 0..24 {
        let mut item = BatchItem::new("add");
        item.parent = Some("/slide[1]".into());
        item.kind = Some("shape".into());
        item.props = Some(Props::from_wire([
            ("width", "2cm"),
            ("height", "1cm"),
            ("name", "box"),
        ]));
        items.push(item);
    }
    let atomic = blank.batch(&items, BatchMode::Atomic).unwrap();
    let best = blank.batch(&items, BatchMode::BestEffort).unwrap();
    assert_eq!(
        best.diagnostics().snapshot_bytes(),
        atomic.diagnostics().snapshot_bytes()
    );
    items[initial + 9].props = Some(Props::from_wire([("width", "bad"), ("height", "1cm")]));
    let edited = blank.batch(&items, BatchMode::BestEffort).unwrap();
    assert!(
        matches!(&edited.value()[initial+9],ItemResult::Failed(err) if err.item()==Some(initial+9))
    );
    assert_eq!(edited.file().query("shape").unwrap().count(), 23);
    assert_eq!(
        edited
            .patch()
            .inverse()
            .apply(edited.file())
            .unwrap()
            .to_bytes()
            .unwrap(),
        blank.to_bytes().unwrap()
    );
}

#[test]
fn required_drawings_at_the_operation_limit_get_an_explicit_omission_warning() {
    let max = litchi_ops::transaction::SemanticLimits::default().max_operations();
    let body = r#"<d:frame svg:width="2cm" svg:height="1cm"/>"#.repeat(max);
    let source = FLAT.replace("<p:notes>", &format!("{body}<p:notes>"));
    let deck = litchi_ops::open_bytes(source.into_bytes()).unwrap();
    let dump = deck.dump().unwrap();
    assert_eq!(dump.items().len(), max);
    assert!(
        dump.warnings()
            .iter()
            .any(|w| w.message().contains("remaining drawings"))
    );
}

#[test]
fn nested_group_replay_shares_disjoint_runs_at_each_depth() {
    let frame = r#"<d:frame svg:width="3cm" svg:height="1cm"><d:text-box><text:p>box</text:p></d:text-box></d:frame>"#;
    let body = format!("<d:g><d:g>{frame}{frame}</d:g>{frame}</d:g>").repeat(24);
    let source = FLAT.replace("<p:notes>", &format!("{body}<p:notes>"));
    let deck = litchi_ops::open_bytes(source.into_bytes()).unwrap();
    let dump = deck.dump().unwrap();
    let blank = litchi_ops::create(litchi_core::FileFormat::Odp).unwrap();
    for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
        let replay = blank.batch(dump.items(), mode).unwrap();
        assert_eq!(replay.file().query("group").unwrap().count(), 48);
        let size = replay.file().to_bytes().unwrap().len();
        // The slide, the first drawing, the rest of the drawings, the
        // two group levels and a possible boundary item each retain a pair.
        // Three more pairs cover the layout, placeholder role and notes.
        assert!(
            replay.diagnostics().snapshot_bytes() < 24 * size,
            "{mode:?} {} vs {size}",
            replay.diagnostics().snapshot_bytes()
        );
    }
}

const LINE: &str = r#"<d:connector d:name="Arrow" d:type="line" svg:x1="1cm" svg:y1="2cm" svg:x2="6cm" svg:y2="2cm"/>"#;
const BOX: &str = r#"<d:frame d:name="Box" svg:x="1cm" svg:y="1cm" svg:width="2cm" svg:height="1cm"><d:text-box><text:p>x</text:p></d:text-box></d:frame>"#;

fn two_slides(first: &str, second: &str) -> litchi_ops::File {
    let (head, tail) = FLAT.split_once("<d:frame").unwrap();
    let (_, end) = tail.split_once("</office:presentation>").unwrap();
    let source = format!(
        r#"{head}{first}</d:page><d:page d:name="Two">{second}</d:page></office:presentation>{end}"#
    );
    litchi_ops::open_bytes(source.into_bytes()).unwrap()
}

#[test]
fn interleaved_drawings_share_history_without_changing_order() {
    let source = two_slides(BOX, &format!("{LINE}{BOX}").repeat(30));
    let dump = source.dump().unwrap();
    let blank = litchi_ops::create(litchi_core::FileFormat::Odp).unwrap();
    for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
        let result = blank.batch(dump.items(), mode).unwrap();
        let raw = super::xml(result.file());
        let scene = litchi_odp::scene::Scene::parse(&raw).unwrap();
        let names: Vec<_> = scene.pages()[1]
            .objects()
            .iter()
            .map(|o| o.name().unwrap())
            .collect();
        assert_eq!(names, ["Arrow", "Box"].repeat(30));
        assert!(
            result.diagnostics().snapshot_bytes() < 20 * result.file().to_bytes().unwrap().len()
        );
    }
}

#[test]
fn group_overflow_keeps_the_required_drawing_order_and_targets() {
    let pair = format!("<d:g d:name=\"Pair\">{BOX}{BOX}</d:g>");
    let target = BOX.replace("<d:frame ", r#"<d:frame d:id="box0" "#);
    let forward = LINE.replace("Arrow", "Forward").replace(
        "<d:connector ",
        r#"<d:connector d:start-shape="box0" d:start-glue-point="1" "#,
    );
    let first = format!("{LINE}{forward}{target}{BOX}{pair}");
    let limit = litchi_ops::transaction::SemanticLimits::default().max_operations();
    let deck = two_slides(&first, &pair.repeat(limit / 3 + 1));
    let dump = deck.dump().unwrap();
    let blank = litchi_ops::create(litchi_core::FileFormat::Odp).unwrap();
    for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
        let commit = blank.batch(dump.items(), mode).unwrap();
        let raw = super::xml(commit.file());
        let scene = litchi_odp::scene::Scene::parse(&raw).unwrap();
        let objects = scene.pages()[0].objects();
        assert_eq!(
            objects
                .iter()
                .map(|o| o.name().unwrap())
                .collect::<Vec<_>>(),
            ["Box", "Box", "Arrow", "Forward", "Pair"]
        );
        assert_eq!(objects[4].children().len(), 2);
        // The operation limit can cut the second slide's group additions,
        // never a member out of a retained group.
        let pairs = scene.pages()[1].objects();
        assert!(!pairs.is_empty());
        assert!(pairs.iter().all(|p| p.children().len() == 2));
        assert!(objects[0].id().is_some());
        assert_eq!(
            scene.connector_routing(&raw, &objects[3]).targets[0].as_deref(),
            objects[0].id()
        );
    }
    assert!(
        dump.warnings()
            .iter()
            .any(|w| w.message().contains("groups") && w.message().contains("/slide[2]"))
    );
}

#[test]
fn forward_moves_cannot_displace_the_required_last_story() {
    let target = BOX.replace("<d:frame ", r#"<d:frame d:id="a" "#);
    let arrow = LINE.replace(
        "<d:connector ",
        r#"<d:connector d:start-shape="a" d:start-glue-point="3" "#,
    );
    let limit = litchi_ops::transaction::SemanticLimits::default().max_operations();
    // Meta, two slide commands and five drawings, followed by the last story.
    let body = format!("{arrow}{BOX}{arrow}{target}{BOX}");
    let padding = r#"<d:frame svg:width="3cm" svg:height="2cm"/>"#.repeat(limit - 9);
    let file = two_slides(&body, &format!("{padding}{}", BOX.replace(">x<", ">Last<")));
    let dump = file.dump().unwrap();
    assert_eq!(dump.items().len(), limit);
    assert!(
        dump.warnings()
            .iter()
            .any(|w| w.message().contains("stacking order"))
    );
    assert_eq!(
        dump.items()
            .last()
            .unwrap()
            .props
            .as_ref()
            .unwrap()
            .get(litchi_ops::Key::wire("text"))
            .and_then(|v| v.as_text()),
        Some("Last")
    );
    let blank = litchi_ops::create(litchi_core::FileFormat::Odp).unwrap();
    for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
        let commit = blank.batch(dump.items(), mode).unwrap();
        let raw = super::xml(commit.file());
        let scene = litchi_odp::scene::Scene::parse(&raw).unwrap();
        let objects = scene.pages()[0].objects();
        let names: Vec<_> = objects.iter().map(|o| o.name().unwrap()).collect();
        assert_eq!(names, ["Box", "Box", "Box", "Arrow", "Arrow"]);
        let target = objects[1].id().unwrap();
        for i in [3, 4] {
            assert_eq!(
                scene.connector_routing(&raw, &objects[i]).targets[0].as_deref(),
                Some(target)
            );
        }
    }
}

#[test]
fn many_forward_connections_keep_every_label_target_and_final_slide() {
    let story = noisy_text(1_200_000);
    let mut body = String::new();
    for i in 0..163 {
        use std::fmt::Write as _;
        write!(body, r#"<d:connector d:name="Arrow{i}" d:start-shape="T" d:start-glue-point="1" svg:x1="2cm" svg:y1="5cm" svg:x2="14cm" svg:y2="8cm"><text:p>Link{i}</text:p></d:connector>"#).unwrap();
    }
    body.push_str(&BOX.replace("<d:frame ", r#"<d:frame d:id="T" "#));
    body.push_str(&LINE.replace("/>", &format!("><text:p>{story}</text:p></d:connector>")));
    let deck = two_slides(&body, &BOX.replace(">x<", ">EndMarker<"));
    let dump = deck.dump().unwrap();
    assert_eq!(dump.items().len(), 170);
    assert!(
        dump.items()[169]
            .props
            .as_ref()
            .unwrap()
            .get(litchi_ops::Key::wire("layout"))
            .is_some()
    );
    assert!(
        dump.warnings()
            .iter()
            .any(|w| w.message().contains("stacking order"))
    );
    let blank = litchi_ops::create(litchi_core::FileFormat::Odp).unwrap();
    for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
        let replay = blank.batch(dump.items(), mode).unwrap();
        let raw = super::xml(replay.file());
        let scene = litchi_odp::scene::Scene::parse(&raw).unwrap();
        let objects = scene.pages()[0].objects();
        assert_eq!(objects.len(), 165);
        let target = objects[0].id().unwrap();
        for (i, line) in objects[1..164].iter().enumerate() {
            assert_eq!(line.text(), format!("Link{i}"));
            assert_eq!(
                scene.connector_routing(&raw, line).targets[0].as_deref(),
                Some(target)
            );
        }
        assert_eq!(objects[164].text(), story);
        assert_eq!(scene.pages()[1].objects()[0].text(), "EndMarker");
    }
}

#[test]
fn crowded_decks_keep_the_original_command_prefix() {
    // With fewer slots than stacking edits, the original projection emits
    // boxes first, then connectors, each in XML order. Extra paint comes last.
    let limit = litchi_ops::transaction::SemanticLimits::default().max_operations();
    let mut seed = 63u32;
    for room in [0, 1, 7] {
        let mut first = String::new();
        let mut expected = [Vec::new(), Vec::new()];
        for i in 0..16 {
            seed = seed.wrapping_mul(1664525).wrapping_add(1013904223);
            let line = seed >> 31 != 0;
            let name = format!("Object{i}");
            let drawing = if line { LINE } else { BOX };
            first.push_str(&drawing.replace(
                if line {
                    r#"d:name="Arrow""#
                } else {
                    r#"d:name="Box""#
                },
                &format!(
                    r#"d:name="{name}" d:z-index="{}" d:style-name="color""#,
                    seed % 6
                ),
            ));
            expected[usize::from(line)].push(name);
        }
        let padding = r#"<d:frame svg:width="3cm" svg:height="2cm"/>"#.repeat(limit - 20 - room);
        let story = BOX.replace(">x<", ">EndMarker<");
        let file = two_slides(&first, &format!("{padding}{story}"));
        let source=String::from_utf8(file.to_bytes().unwrap()).unwrap().replace("<office:automatic-styles>", r##"<office:automatic-styles><style:style style:name="color" style:family="graphic"><style:graphic-properties d:fill="solid" d:fill-color="#123456" d:stroke="solid" svg:stroke-color="#654321"/></style:style>"##);
        let file = litchi_ops::open_bytes(source.into_bytes()).unwrap();
        let dump = file.dump().unwrap();
        let property = |i: usize, name: &'static str| {
            dump.items()[i]
                .props
                .as_ref()
                .unwrap()
                .get(litchi_ops::Key::wire(name))
                .and_then(|v| v.as_text())
        };
        for (i, name) in expected.iter().flatten().enumerate() {
            assert_eq!(property(i + 2, "name"), Some(name.as_str()));
            assert_eq!(
                property(
                    i + 2,
                    if i < expected[0].len() {
                        "line"
                    } else {
                        "color"
                    }
                ),
                Some("#654321")
            );
        }
        assert_eq!(property(limit - room - 1, "text"), Some("EndMarker"));
        assert!(
            dump.warnings()
                .iter()
                .any(|w| w.message().contains("stacking order"))
        );
        if room == 0 {
            assert!(dump.warnings().iter().any(|w| w.message().contains("fill")));
        }
        assert_eq!(dump.items().len(), limit);
    }
}

#[path = "group_history/outline.rs"]
mod outline;
