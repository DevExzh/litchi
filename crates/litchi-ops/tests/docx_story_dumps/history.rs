//! What the replay keeps for undo decides whether the stories travel.
use super::{BatchMode, blank, modify, sample};
use litchi_ops::{File, ItemResult};

const BOTH: [BatchMode; 2] = [BatchMode::Atomic, BatchMode::BestEffort];

/// A footnote of 3.5 MB behind `count` paragraphs of `size` characters.
fn noted(count: usize, size: usize) -> File {
    let file = sample("ooxml/docx/table_footnotes.docx");
    let file = modify(&file, "word/footnotes.xml", |s| {
        let (start, rest) = s.rsplit_once("</w:p>").unwrap();
        let text = "n".repeat(3_500_000);
        format!("{start}<w:r><w:t>{text}</w:t></w:r></w:p>{rest}")
    });
    modify(&file, "word/document.xml", |s| {
        let text = format!("<w:p><w:r><w:t>{}</w:t></w:r></w:p>", "x".repeat(size));
        let (start, rest) = s.split_once("<w:body>").unwrap();
        let section = rest.rfind("<w:sectPr").unwrap();
        let note = r#"<w:p><w:r><w:footnoteReference w:id="1"/></w:r></w:p>"#;
        format!(
            "{start}<w:body>{}{note}{}",
            text.repeat(count),
            &rest[section..]
        )
    })
}

fn check(file: &File, kept: bool, modes: &[BatchMode]) {
    let dump = file.dump().unwrap();
    let last = dump.items().last().unwrap();
    assert_eq!(last.command == "import", kept);
    assert_eq!(
        dump.warnings().iter().any(|w| w
            .message()
            .contains("1 DOCX footnotes starting at /body/p[")),
        !kept,
        "{:?}",
        dump.warnings()
    );
    for &mode in modes {
        let change = blank()
            .batch(dump.items(), mode)
            .unwrap_or_else(|error| panic!("{mode:?}: {error}"));
        let failed = |r: &ItemResult| matches!(r, ItemResult::Failed(_));
        assert!(!change.value().iter().any(failed), "{mode:?}");
    }
}

#[test]
fn stories_stay_out_where_an_interrupted_run_of_additions_fills_the_history() {
    check(&noted(80, 32_950), true, &BOTH);
    // Best effort does not even take the paragraphs.
    check(&noted(89, 32_950), false, &BOTH[..1]);
}

#[test]
fn stories_stay_out_where_only_a_best_effort_replay_fills_the_history() {
    check(&noted(480, 1024), true, &BOTH);
    check(&noted(500, 1024), false, &BOTH);
}
