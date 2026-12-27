//! Replay under both history policies when groups expand into separate edits.
use super::FLAT;
use litchi_ops::BatchMode;

#[test]
fn grouped_replay_retains_the_large_ungrouped_story() {
    let mut state = 179_u32;
    let alphabet = b"abcdefghijklmnopqrstuvwxyzABCDEFGHIJKLMNOPQRSTUVWXYZ0123456789+/";
    let story: String = (0..1_000_000)
        .map(|_| {
            state ^= state << 13;
            state ^= state >> 17;
            state ^= state << 5;
            alphabet[(state % 64) as usize] as char
        })
        .collect();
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
        assert!(
            replay.diagnostics().snapshot_bytes() < 18 * size,
            "{mode:?} {} vs {size}",
            replay.diagnostics().snapshot_bytes()
        );
    }
}
