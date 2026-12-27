//! Large files whose sections leave the dump. No text may leave with them.
use super::edits::{run, texts};
use super::*;

/// The paragraphs without the breaks before them.
fn plain(file: &File) -> Vec<String> {
    let texts = texts(file).into_iter();
    texts.map(|t| t.trim_start().to_owned()).collect()
}

fn section() -> String {
    r#"{"command":"add","parent":"/body","type":"section","props":{"columns":2}}"#.into()
}

fn paragraph(text: &str) -> String {
    format!(r#"{{"command":"add","parent":"/body","type":"p","props":{{"text":"{text}"}}}}"#)
}

/// Replay the dump of `file` in both modes, and compare the text with it.
fn replay(file: &File, case: &str) -> File {
    let dump = file.dump().unwrap();
    let skipped = |text: &str| dump.warnings().iter().any(|w| w.message().contains(text));
    assert!(skipped("section settings"), "{case}: {:?}", dump.warnings());
    assert!(!skipped("cannot replay with this body"), "{case}");
    let blank = create(FileFormat::Doc).unwrap();
    let [copy, _] = [BatchMode::Atomic, BatchMode::BestEffort].map(|mode| {
        let copy = blank
            .batch(dump.items(), mode)
            .unwrap_or_else(|e| panic!("{case} {mode:?}: {e} {:?}", e.item()));
        assert!(plain(copy.file()) == plain(file), "{case} {mode:?}");
        copy.file().clone()
    });
    copy
}

#[test]
fn sections_give_way_to_headers_and_notes_in_a_large_dump() {
    let mut commands = vec![
        r#"{"command":"set","path":"/body/p[1]","props":{"text":"First"}}"#.to_owned(),
        r#"{"command":"add","parent":"/","type":"header","props":{"text":"Header"}}"#.to_owned(),
        r#"{"command":"add","parent":"/body/p[1]","type":"footnote","props":{"text":"Note"}}"#
            .to_owned(),
    ];
    for i in 0..80 {
        commands.push(section());
        commands.push(paragraph(&format!("Word {i}")));
    }
    commands.resize_with(commands.len() + 40, || paragraph(&"a".repeat(25_000)));
    let file = create(FileFormat::Doc).unwrap();
    let file = run(&file, &format!("[{}]", commands.join(","))).unwrap();
    let copy = replay(&file, "notes");
    assert_eq!(texts(&copy)[1], "Word 0");
    for kind in ["header", "footnote"] {
        assert_eq!(copy.query(kind).unwrap().count(), 1, "{kind}");
    }
}

#[test]
fn text_behind_a_break_stays_when_its_section_leaves_the_dump() {
    let first = |props: &str| format!(r#"{{"command":"set","path":"/body/p[1]","props":{props}}}"#);
    let start = |n: usize| format!(r#"{{"command":"move","path":"/section[{n}]","index":0}}"#);
    let plain = first(r#"{"text":"Opening"}"#);
    let centered = first(r#"{"text":"Opening","align":"center"}"#);
    let bold = format!(
        r#"{centered},{{"command":"set","path":"/body/p[1]/r[1]","props":{{"bold":true}}}}"#
    );
    let empty = first(r#"{"align":"center"}"#);
    let long = "a".repeat(3_000_000);
    for (case, first, moves) in [
        ("formatted, no break before it", &centered, 0),
        ("plain, break at the start", &plain, 1),
        ("formatted, break at the start", &centered, 1),
        ("bold, three breaks at the start", &bold, 3),
        ("empty, break at the start", &empty, 1),
    ] {
        let mut commands = vec![first.clone()];
        for i in 0..12 {
            // Some sections begin with several breaks in a row.
            commands.resize_with(commands.len() + 1 + i % 3 / 2, section);
            commands.push(paragraph(&format!("Chapter {i}")));
            if i % 4 == 0 {
                let at = r#""type":"p","props":{"text":"Centered","align":"center"}"#;
                commands.push(format!(r#"{{"command":"add","parent":"/body",{at}}}"#));
            }
        }
        commands.extend((1..=moves).map(start));
        commands.push(paragraph(&long));
        let file = create(FileFormat::Doc).unwrap();
        let file = run(&file, &format!("[{}]", commands.join(","))).unwrap();
        let copy = replay(&file, case);
        let all = texts(&copy).join(" ");
        for i in 0..12 {
            assert!(all.contains(&format!("Chapter {i} ")), "{case} {i}");
        }
    }
}
