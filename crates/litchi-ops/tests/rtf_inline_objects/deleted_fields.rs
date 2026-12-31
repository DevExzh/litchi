//! Edits around fields whose results survive only in the revision history.
use super::{BatchItem, BatchMode, File, Key, item, open_bytes};
use litchi_ops::Props;

const DELETED: &str = r"{\field{\*\fldinst {\deleted PAGE}}{\fldrslt {\deleted 77}}}";
const LIVE: &str = r"{\field{\*\fldinst PAGE}{\fldrslt 8}}";

fn document(story: &str) -> File {
    let input = format!(
        r"{{\rtf1\ansi {story}\pard Aaa {{\b Bbb}} ccc\par\pard Left@Right\par\pard End{LIVE}\par}}",
    );
    let input = if story.is_empty() {
        input.replace('@', DELETED)
    } else {
        input.replace('@', "").replace('~', DELETED)
    };
    open_bytes(input.into_bytes()).unwrap()
}

fn set(path: &'static str, key: &'static str, value: &'static str) -> BatchItem<'static> {
    let mut edit = BatchItem::new("set");
    edit.path = Some(path.into());
    edit.props = Some(Props::new().with(Key::wire(key), value));
    edit
}

fn check(file: &File, edit: BatchItem<'static>, kept: &str) -> File {
    let before = file.to_bytes().unwrap();
    let single = file.apply(&edit).unwrap();
    let bytes = single.file().to_bytes().unwrap();
    assert_ne!(before, bytes);
    assert!(String::from_utf8_lossy(&bytes).contains(kept));
    for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
        let batch = file.batch([edit.clone()], mode).unwrap();
        assert_eq!(batch.file().to_bytes().unwrap(), bytes);
        let undo = batch.patch().inverse().apply(batch.file()).unwrap();
        assert_eq!(undo.to_bytes().unwrap(), before);
    }
    open_bytes(bytes).unwrap()
}

#[test]
fn deleted_cache_is_outside_the_edited_run_and_paragraph() {
    for story in ["", r"{\footer\pard Left~Right\par}"] {
        let f = document(story);
        for edit in [
            set("/body/p[1]/r[2]", "text", "New"),
            set("/body/p[1]/r[2]", "bold", "false"),
            set("/body/p[2]", "text", "LongerThanLeft"),
            item("footnote", &[("text", "Note")]),
            item("comment", &[("text", "Comment")]),
            item("bookmark", &[("name", "Here")]),
        ] {
            let next = check(&f, edit, DELETED);
            assert!(!next.text().unwrap().contains("77"));
        }
    }
}

#[test]
fn a_genuine_body_change_still_protects_its_runs() {
    let input = format!(r"{{\rtf1\pard A{{\revised New}}{DELETED}B\par}}");
    let f = open_bytes(input.as_bytes()).unwrap();
    assert!(f.apply(set("/body/p[1]/r[1]", "text", "Edit")).is_err());
    assert_eq!(f.to_bytes().unwrap(), input.as_bytes());
}
