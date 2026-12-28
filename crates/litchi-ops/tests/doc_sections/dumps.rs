//! Files whose dumps come near the limits of a replay. Sections and extra
//! paragraph settings can leave such a dump, but no text may leave with them.
use super::edits::{run, texts};
use super::*;

/// The paragraphs without the breaks before them.
fn shown(file: &File) -> Vec<String> {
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
    assert!(!skipped("cannot replay with this body"), "{case}");
    let blank = create(FileFormat::Doc).unwrap();
    let [copy, _] = [BatchMode::Atomic, BatchMode::BestEffort].map(|mode| {
        let copy = blank
            .batch(dump.items(), mode)
            .unwrap_or_else(|e| panic!("{case} {mode:?}: {e} {:?}", e.item()));
        assert!(shown(copy.file()) == shown(file), "{case} {mode:?}");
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
    commands.resize_with(commands.len() + 20, || paragraph(&"a".repeat(25_000)));
    let file = create(FileFormat::Doc).unwrap();
    let file = run(&file, &format!("[{}]", commands.join(","))).unwrap();
    let copy = replay(&file, "notes");
    assert_eq!(shown(&copy)[1], "Word 0");
    // As many sections stay as fit, the first ones.
    let left = copy.query("section").unwrap().count();
    assert!((2..81).contains(&left), "{left} sections");
    assert_eq!(prop(&copy, "/section[1]", "columns").as_deref(), Some("2"));
    for kind in ["header", "footnote"] {
        assert_eq!(copy.query(kind).unwrap().count(), 1, "{kind}");
    }
}

#[test]
fn text_behind_a_break_stays_when_its_section_leaves_the_dump() {
    let first = |props: &str| format!(r#"{{"command":"set","path":"/body/p[1]","props":{props}}}"#);
    let start = |n: usize| format!(r#"{{"command":"move","path":"/section[{n}]","index":0}}"#);
    let centered = first(r#"{"text":"Opening","align":"center"}"#);
    let bold = format!(
        r#"{centered},{{"command":"set","path":"/body/p[1]/r[1]","props":{{"bold":true}}}}"#
    );
    let empty = first(r#"{"align":"center"}"#);
    let long = "a".repeat(3_000_000);
    for (case, first, moves) in [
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
        let all = shown(&copy).join(" ");
        for i in 0..12 {
            assert!(all.contains(&format!("Chapter {i} ")), "{case} {i}");
        }
    }
}

#[test]
fn grouped_paragraphs_leave_room_for_all_the_mark_sizes() {
    let file = create(FileFormat::Doc).unwrap();
    let mut commands = Vec::new();
    commands.resize_with(200, || paragraph("Text"));
    // Each value needs a command of its own.
    commands.extend((1..=160).map(|i| {
        format!(r#"{{"command":"set","path":"/body/p[{i}]","props":{{"markRPr.size":"{i}pt"}}}}"#)
    }));
    let file = run(&file, &format!("[{}]", commands.join(","))).unwrap();
    let dump = file.dump().unwrap();
    let extra = |w: &litchi_ops::Error| w.message().contains("extra DOC paragraph formatting");
    assert!(!dump.warnings().iter().any(extra), "{:?}", dump.warnings());
    let blank = create(FileFormat::Doc).unwrap();
    for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
        let copy = blank.batch(dump.items(), mode).unwrap();
        assert!(shown(copy.file()) == shown(&file), "{mode:?}");
        for i in 1..=160 {
            assert_eq!(
                prop(copy.file(), &format!("/body/p[{i}]"), "markRPr.size"),
                Some(format!("{i}pt")),
                "{mode:?} paragraph {i}"
            );
        }
    }
}

#[test]
fn list_definitions_do_not_hide_that_a_replay_comes_near_its_limit() {
    let add = |kind: &str, props: &str| {
        format!(r#"{{"command":"add","parent":"/numbering","type":"{kind}","props":{{{props}}}}}"#)
    };
    let mut commands = Vec::new();
    for list in 1..=16 {
        commands.push(add(
            "abstractNum",
            r#""format":"decimal","type":"multilevel""#,
        ));
        commands.push(add("num", &format!(r#""abstractNumId":"{}""#, list - 1)));
        commands.extend((1..=9).map(|level| {
            format!(
                r#"{{"command":"set","path":"/numbering/abstractNum[{list}]/level[{level}]","props":{{"lvlText":"{list}.%1"}}}}"#
            )
        }));
    }
    // In best effort, these paragraphs fit without the sections alone.
    for i in 0..238 {
        if i % 40 == 39 {
            commands.push(section());
        }
        commands.push(paragraph(&format!("Text {i}")));
    }
    let file = create(FileFormat::Doc).unwrap();
    let file = run(&file, &format!("[{}]", commands.join(","))).unwrap();
    replay(&file, "lists");
}

/// The dump replays in each mode in which the text alone, with the first
/// header and the notes, replays.
#[test]
fn settings_of_many_marks_leave_a_dump_that_replays_as_one_step() {
    for sections in [0, 1] {
        let mut commands = Vec::new();
        commands.resize_with(sections, section);
        let text = "a".repeat(600);
        commands.extend((0..330).map(|i| paragraph(&format!("Item {i} {text}"))));
        let mut file = create(FileFormat::Doc).unwrap();
        file = run(&file, &format!("[{}]", commands.join(","))).unwrap();
        let marks: Vec<_> = (2..=330)
            .map(|i| {
                format!(
                    r#"{{"command":"set","path":"/body/p[{i}]","props":{{"markRPr.size":"{i}pt"}}}}"#
                )
            })
            .collect();
        for some in marks.chunks(50) {
            file = run(&file, &format!("[{}]", some.join(","))).unwrap();
        }
        let dump = file.dump().unwrap();
        let blank = create(FileFormat::Doc).unwrap();
        let copy = blank.batch(dump.items(), BatchMode::Atomic);
        let copy = copy.unwrap_or_else(|e| panic!("{sections}: {e} {:?}", e.item()));
        assert!(shown(copy.file()) == shown(&file), "{sections}");
        let size = prop(copy.file(), "/body/p[2]", "markRPr.size");
        assert_eq!(size.as_deref(), Some("2pt"), "{sections}");
        let extra = |w: &litchi_ops::Error| w.message().contains("extra DOC paragraph formatting");
        assert!(dump.warnings().iter().any(extra), "{sections}");
    }
}

#[test]
fn many_sections_leave_a_dump_that_replays_command_by_command() {
    let mut commands = vec![
        r#"{"command":"set","path":"/body/p[1]","props":{"text":"Opening"}}"#.to_owned(),
        r#"{"command":"add","parent":"/section[1]","type":"header","props":{"text":"First"}}"#
            .to_owned(),
        r#"{"command":"add","parent":"/body/p[1]","type":"footnote","props":{"text":"Note"}}"#
            .to_owned(),
    ];
    for i in 0..220 {
        if i < 80 {
            commands.push(section());
        }
        commands.push(paragraph(&format!("Chapter {i}")));
    }
    let file = create(FileFormat::Doc).unwrap();
    let file = run(&file, &format!("[{}]", commands.join(","))).unwrap();
    let copy = replay(&file, "chapters");
    for kind in ["header", "footnote"] {
        assert_eq!(copy.query(kind).unwrap().count(), 1, "{kind}");
    }
}

/// The font table is written again for each font that it does not have yet.
#[test]
fn many_fonts_of_marks_leave_a_dump_that_replays() {
    for with_section in [false, true] {
        let mut commands = Vec::new();
        commands.extend((1..=80).map(|i| paragraph(&format!("Text {i}"))));
        if with_section {
            commands.insert(40, section());
            commands.push(
                r#"{"command":"add","parent":"/section[1]","type":"header","props":{"text":"Head"}}"#
                    .into(),
            );
            commands.push(
                r#"{"command":"add","parent":"/body/p[3]","type":"footnote","props":{"text":"Note"}}"#
                    .into(),
            );
        }
        let mut file = create(FileFormat::Doc).unwrap();
        file = run(&file, &format!("[{}]", commands.join(","))).unwrap();
        let marks: Vec<_> = (2..=81)
            .map(|i| {
                let fonts = ["ascii", "hAnsi", "ea", "cs"].map(|slot| {
                    format!(r#""markRPr.font.{slot}":"UniqueFamilyForSample{slot}{i}""#)
                });
                let fonts = fonts.join(",");
                format!(r#"{{"command":"set","path":"/body/p[{i}]","props":{{{fonts}}}}}"#)
            })
            .collect();
        for some in marks.chunks(20) {
            file = run(&file, &format!("[{}]", some.join(","))).unwrap();
        }
        let copy = replay(&file, "fonts");
        let font = prop(&copy, "/body/p[2]", "markRPr.font.ascii");
        assert_eq!(font.as_deref(), Some("UniqueFamilyForSampleascii2"));
        for kind in ["header", "footnote"] {
            let count = copy.query(kind).unwrap().count();
            assert_eq!(count, usize::from(with_section), "{kind}");
        }
    }
}
