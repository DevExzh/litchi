//! Ordering and error handling when note additions share an edit.
use super::{FIRST, FLAT, presentations, xml};
use litchi_ops::{BatchItem, BatchMode, ItemResult, Props};

fn add(parent: &str, kind: &str, text: &str) -> BatchItem<'static> {
    let mut item = BatchItem::new("add");
    item.parent = Some(parent.to_owned().into());
    item.kind = Some(kind.to_owned().into());
    item.props = Some(Props::from_wire([("text", text.to_owned())]));
    item
}

#[test]
fn consecutive_note_runs_share_history_and_equal_individual_commands() {
    let path = "/slide[1]/notes/paragraph[1]";
    let mut items = Vec::new();
    for i in 0..32 {
        let mut item = add(path, "run", &format!(" word {i}"));
        item.props
            .as_mut()
            .unwrap()
            .push(litchi_ops::Key::wire("italic"), i % 2 == 0);
        items.push(item);
    }
    for file in presentations(FLAT) {
        let mut one = file.clone();
        let mut paths = Vec::new();
        for item in &items {
            let edit = one.apply(item).unwrap();
            paths.push(edit.value().path.as_ref().unwrap().to_string());
            one = edit.into_parts().0;
        }
        for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
            let replay = file.batch(&items, mode).unwrap();
            assert_eq!(xml(&one), xml(replay.file()));
            for (item, path) in replay.value().iter().zip(&paths) {
                assert!(
                    matches!(item,ItemResult::Applied(a) if a.changed && &a.path.as_ref().unwrap().to_string()==path)
                );
            }
            assert!(replay.diagnostics().snapshot_bytes() < 8 * one.to_bytes().unwrap().len());
            assert_eq!(
                replay
                    .patch()
                    .inverse()
                    .apply(replay.file())
                    .unwrap()
                    .to_bytes()
                    .unwrap(),
                file.to_bytes().unwrap()
            );
        }
        let mut bad = add(path, "run", "bad\nrun");
        bad.props
            .as_mut()
            .unwrap()
            .push(litchi_ops::Key::wire("italic"), true);
        let single = one.apply(&bad).unwrap_err();
        let mut broken = items.clone();
        broken.insert(8, bad);
        let atomic = file.batch(&broken, BatchMode::Atomic).unwrap_err();
        assert_eq!(atomic.item(), Some(8));
        assert_eq!(atomic.message(), single.message());
        let best = file.batch(&broken, BatchMode::BestEffort).unwrap();
        assert!(
            matches!(&best.value()[8],ItemResult::Failed(e) if e.item()==Some(8) && e.message()==single.message())
        );
        assert_eq!(xml(&one), xml(best.file()));
    }
}

#[test]
fn notes_on_separate_slides_keep_order_and_repeated_page_sees_its_note() {
    let first = add(FIRST, "notes", "First");
    let second = add("/slide[2]", "notes", "Second");
    for file in presentations(&FLAT.replace(r#"<p:notes><d:frame p:class="notes"><d:text-box><text:p>Speak</text:p></d:text-box></d:frame></p:notes>"#,"")) {
        for mode in [BatchMode::Atomic,BatchMode::BestEffort] {
            let replay=file.batch([&first,&second,&second],mode).unwrap();
            assert!(matches!(&replay.value()[2],ItemResult::Applied(a) if !a.changed));
            let one=file.apply(&first).unwrap().into_parts().0.apply(&second).unwrap().into_parts().0;
            assert_eq!(xml(&one),xml(replay.file()));
            assert!(replay.diagnostics().snapshot_bytes()<5*one.to_bytes().unwrap().len());
        }
    }
}
