//! The bound against what replays of random documents retain.
use super::*;
use crate::batch::{ItemResult, SourceLimits, from_bytes};
use crate::{BatchMode, File, create, open_bytes};

struct Random(u64);

impl Random {
    fn below(&mut self, limit: usize) -> usize {
        self.0 ^= self.0 << 13;
        self.0 ^= self.0 >> 7;
        self.0 ^= self.0 << 17;
        (self.0 % limit as u64) as usize
    }

    fn one_in(&mut self, count: usize) -> bool {
        self.below(count) == 0
    }
}

fn run(file: &File, commands: &[String]) -> File {
    let json = format!("[{}]", commands.join(","));
    let items = from_bytes(json.as_bytes(), &SourceLimits::default()).unwrap();
    let done = file.batch(&items, BatchMode::Atomic);
    let done = done.unwrap_or_else(|e| panic!("{e} {:?}", e.item().map(|at| &commands[at])));
    open_bytes(done.file().to_bytes().unwrap()).unwrap()
}

fn add(parent: &str, kind: &str, props: &str) -> String {
    format!(r#"{{"command":"add","parent":"{parent}","type":"{kind}","props":{{{props}}}}}"#)
}

fn set(path: &str, props: &str) -> String {
    format!(r#"{{"command":"set","path":"{path}","props":{{{props}}}}}"#)
}

/// Tables, text, sections, lists, styles and stories, and settings of
/// paragraphs, of their marks and of their runs. Each document has more of
/// one or the other.
fn document(random: &mut Random) -> File {
    let mut builder = litchi_doc::Builder::new();
    let mut tables = random.below(4);
    let count = 20 + random.below(70);
    let longest = [10, 200, 3_000][random.below(3)];
    for at in 0..count {
        let text = "a".repeat(random.below(longest));
        builder.add_paragraph(&format!("P{at} {text}")).unwrap();
        if tables > 0 && random.one_in(8) {
            tables -= 1;
            let (rows, columns) = (1 + random.below(6), 1 + random.below(4));
            builder.add_table_in_flow(rows, columns).unwrap();
        }
    }
    let mut bytes = std::io::Cursor::new(Vec::new());
    builder.build().unwrap().write_to(&mut bytes).unwrap();
    let file = open_bytes(bytes.into_inner()).unwrap();

    let mut commands = Vec::new();
    let lists = random.below(4);
    for list in 1..=lists {
        commands.push(add(
            "/numbering",
            "abstractNum",
            r#""format":"decimal","type":"multilevel""#,
        ));
        let instance = format!(r#""abstractNumId":"{}""#, list - 1);
        commands.push(add("/numbering", "num", &instance));
        for level in 1..=random.below(10) {
            let path = format!("/numbering/abstractNum[{list}]/level[{level}]");
            commands.push(set(&path, &format!(r#""lvlText":"{list}.%{level}""#)));
        }
    }
    for style in 0..random.below(12) {
        let props = format!(r#""name":"Style {style}","type":"paragraph","bold":true"#);
        commands.push(add("/styles", "style", &props));
    }
    let fonts = random.below(3) * 40;
    let often: [usize; 4] = std::array::from_fn(|_| [1, 3, 10, 1_000][random.below(4)]);
    // A command that turns a path aside would change the paths behind it.
    for at in 1..=count {
        let path = format!("/body/p[{at}]");
        if random.one_in(often[0]) {
            let mut props = format!(r#""markRPr.size":"{}pt""#, 1 + random.below(600));
            if fonts > 0 {
                let [ascii, asian] = [0; 2].map(|_| random.below(fonts));
                props += &format!(r#","markRPr.font.ascii":"Latin sample {ascii}""#);
                props += &format!(r#","markRPr.font.ea":"Asian sample {asian}""#);
                props += &format!(r#","markRPr.color":"{:06X}""#, random.below(1 << 24));
            }
            commands.push(set(&path, &props));
        }
        if random.one_in(often[1]) {
            let props = [
                r#""align":"center""#.to_owned(),
                format!(r#""spaceBeforeLines":{}"#, random.below(300)),
                format!(r#""indent":"{}pt","keepNext":true"#, random.below(90)),
            ];
            commands.push(set(&path, &props[random.below(3)]));
        }
        if lists > 0 && random.one_in(often[2]) {
            let list = 1 + random.below(lists);
            commands.push(set(&path, &format!(r#""numId":{list},"ilvl":0"#)));
        }
        if random.one_in(often[3]) {
            for size in 0..=random.below(3) {
                let run = format!(r#""text":"run {size}","bold":true,"size":"{}pt""#, 8 + size);
                commands.push(add(&path, "run", &run));
            }
        }
        if random.one_in(12) {
            let note = ["footnote", "endnote"][random.below(2)];
            commands.push(add(&path, note, r#""text":"Note""#));
        }
        if random.one_in(12) {
            let field = format!(r#""instruction":"REF mark{at}","text":"Field""#);
            commands.push(add(&path, "field", &field));
            commands.push(add(&path, "bookmark", &format!(r#""name":"mark{at}""#)));
        }
    }
    for _ in 0..[0, 3, 40][random.below(3)] {
        commands.push(add("/body", "section", r#""columns":2"#));
        commands.push(add("/body", "p", r#""text":"Behind a break""#));
        if random.one_in(3) {
            commands.push(add("/body", "p", r#""text":"More","align":"right""#));
        }
    }
    let mut file = run(&file, &commands);
    let sections = file.query("section").unwrap().count();
    let mut commands = Vec::new();
    for section in 1..=sections.min(20) {
        for kind in ["header", "footer"] {
            if random.one_in(3) {
                let parent = format!("/section[{section}]");
                commands.push(add(&parent, kind, r#""text":"Story""#));
            }
        }
    }
    if !commands.is_empty() {
        file = run(&file, &commands);
    }
    file
}

#[test]
fn the_bound_is_never_below_what_a_replay_retains() {
    let blank = create(FileFormat::Doc).unwrap();
    let mut random = Random(0x9e37_79b9_7f4a_7c15);
    let mut commands = 0;
    for case in 0..10 {
        let file = document(&mut random);
        let dump = file.dump_with(true, Some(usize::MAX)).unwrap();
        let all = dump.items.len();
        commands += all;
        // The beginning of a dump is one too.
        for end in [all / 4, all / 2, all] {
            let items = &dump.items[..end.max(1)];
            let bound = retained(&mut items.iter());
            for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
                let done = blank.batch(items, mode);
                let done = done.unwrap_or_else(|e| panic!("{case}: {e} {:?}", e.item()));
                let real = done.diagnostics().snapshot_bytes();
                assert!(bound >= real, "{case} {mode:?} {end}: {bound} < {real}");
            }
        }
    }
    assert!(commands > 1_000, "{commands} commands");
}

/// What many different values of one kind retain. Each may be kept in a table
/// that a later edit writes again.
#[test]
fn the_bound_holds_for_many_distinct_values() {
    let blank = create(FileFormat::Doc).unwrap();
    let name = |at: usize, slot: &str| format!("Name of a sample {slot} {at}");
    // The first paragraph of a new document has no text.
    let path = |at: usize| format!("/body/p[{}]", at + 1);
    let fonts = |prefix: &str, at: usize| {
        ["ascii", "hAnsi", "ea", "cs"]
            .map(|slot| format!(r#""{prefix}font.{slot}":"{}""#, name(at, slot)))
            .join(",")
    };
    type Make<'a> = &'a dyn Fn(usize) -> Vec<String>;
    let kinds: [(&str, Make<'_>); 10] = [
        ("fonts of marks", &|at| {
            vec![set(&path(at), &fonts("markRPr.", at))]
        }),
        // A run of the body takes no font that the table does not have.
        ("fonts of styles", &|at| {
            let style = format!(
                r#""name":"Style {at}","type":"paragraph",{}"#,
                fonts("", at)
            );
            let id = format!(r#""styleId":"Style{at}""#);
            vec![add("/styles", "style", &style), set(&path(at), &id)]
        }),
        ("fonts of lists", &|at| {
            let level = format!("/numbering/abstractNum[{at}]/level[1]");
            vec![
                add("/numbering", "abstractNum", r#""type":"multilevel""#),
                add(
                    "/numbering",
                    "num",
                    &format!(r#""abstractNumId":"{}""#, at - 1),
                ),
                set(&level, &format!(r#""font":"{}""#, name(at, "level"))),
                set(&path(at), &format!(r#""numId":{at},"ilvl":0"#)),
            ]
        }),
        ("fonts of stories", &|at| {
            let run = format!("/header[{at}]/p[1]/r[1]");
            vec![
                add("/body", "section", r#""columns":2"#),
                add(&format!("/section[{at}]"), "header", r#""text":"Story""#),
                set(&run, &fonts("", at)),
            ]
        }),
        ("colours", &|at| {
            let mark = format!(r#""markRPr.color":"{at:06X}""#);
            let run = format!(r#""text":"Run","color":"{:06X}""#, at * 77);
            vec![set(&path(at), &mark), add(&path(at), "run", &run)]
        }),
        ("footnotes", &|at| {
            vec![add(&path(at), "footnote", r#""text":"Note""#)]
        }),
        ("endnotes", &|at| {
            vec![add(&path(at), "endnote", r#""text":"Note""#)]
        }),
        ("fields", &|at| {
            let field = format!(r#""instruction":"REF mark{at}","text":"Field""#);
            vec![add(&path(at), "field", &field)]
        }),
        ("bookmarks", &|at| {
            vec![add(&path(at), "bookmark", &format!(r#""name":"mark{at}""#))]
        }),
        ("stories", &|at| {
            let parent = format!("/section[{at}]");
            let mut all = vec![add("/body", "section", r#""columns":2"#)];
            all.extend(["header", "footer"].map(|kind| add(&parent, kind, r#""text":"Story""#)));
            all
        }),
    ];
    for (kind, make) in kinds {
        let count = 40;
        let mut commands = vec![add("/body", "p", r#""text":"Text""#); count];
        commands.extend((1..=count).flat_map(make));
        let json = format!("[{}]", commands.join(","));
        let items = from_bytes(json.as_bytes(), &SourceLimits::default()).unwrap();
        let items: Vec<_> = items.into_iter().map(BatchItem::into_owned).collect();
        let bound = retained(&mut items.iter());
        for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
            let done = blank.batch(&items, mode).unwrap_or_else(|e| {
                let command = e.item().map(|at| &commands[at]);
                panic!("{kind} {mode:?}: {e} {command:?}")
            });
            let failed = |result: &ItemResult| matches!(result, ItemResult::Failed(_));
            assert!(!done.value().iter().any(failed), "{kind}");
            let real = done.diagnostics().snapshot_bytes();
            assert!(bound >= real, "{kind} {mode:?}: {bound} < {real}");
        }
    }
}

/// A replay publishes the setting of each mark alone, in both modes.
#[test]
fn settings_of_marks_do_not_share_an_edit() {
    let mark = |at: usize| {
        set(
            &format!("/body/p[{at}]"),
            &format!(r#""markRPr.size":"{at}pt""#),
        )
    };
    let mut commands = vec![add("/body", "p", r#""text":"Text""#); 30];
    commands.extend((1..=30).map(mark));
    let json = format!("[{}]", commands.join(","));
    let items = from_bytes(json.as_bytes(), &SourceLimits::default()).unwrap();
    let blank = create(FileFormat::Doc).unwrap();
    let done = blank.batch(&items, BatchMode::Atomic).unwrap();
    assert!(done.diagnostics().commits() > 30);
    let items: Vec<_> = items.into_iter().map(BatchItem::into_owned).collect();
    assert!(retained(&mut items.iter()) >= done.diagnostics().snapshot_bytes());
}

#[test]
fn row_overrides_do_not_add_trial_replays() {
    use litchi_doc::CharacterFormatting as Ch;
    for (paras, tables, formatted) in [
        (200, 1, false),
        (700, 1, false),
        (100, 50, false),
        (30, 1, true),
        (200, 1, true),
    ] {
        let mut b = litchi_doc::Builder::new();
        for n in 0..paras {
            if formatted {
                let ch = Ch {
                    font_name: Some("Calibri".into()),
                    other_font: Some("Calibri".into()),
                    complex_script_font: Some("Calibri".into()),
                    font_size: Some(22),
                    ..Ch::default()
                };
                b.add_paragraph_runs(vec![("word ".repeat(10), ch)], Default::default())
                    .unwrap();
            } else {
                b.add_paragraph("word ").unwrap();
            }
            if n % (paras / tables) == 0 {
                let table = b.add_table_in_flow(3, 3).unwrap();
                b.set_table_cell_paragraph_runs(
                    table,
                    0,
                    0,
                    vec![(
                        "Cell".into(),
                        Ch {
                            bold: formatted.then_some(true),
                            ..Ch::default()
                        },
                    )],
                    Default::default(),
                )
                .unwrap();
            }
        }
        let file = open_bytes(b.build().unwrap().to_bytes().unwrap()).unwrap();
        // Near the history cap, the required table data alone can trigger
        // trials. Adding a row override must never require another one.
        let baseline = if paras == 700 {
            trial::REPLAYS.set(0);
            file.dump().unwrap();
            let baseline = trial::REPLAYS.get();
            let uneven = file.remove("/body/tbl[1]/tr[2]/tc[2]").unwrap();
            trial::REPLAYS.set(0);
            let dump = uneven.dump().unwrap();
            assert_eq!(trial::REPLAYS.get(), baseline);
            assert_eq!(
                dump.items()
                    .iter()
                    .filter(|item| item.kind.as_deref() == Some("table"))
                    .count(),
                1
            );
            baseline
        } else {
            0
        };
        let file = if tables == 1 && !formatted {
            file.set("/body/tbl[1]/tr[1]", Props::from_wire([("header", true)]))
                .unwrap()
        } else {
            file
        };
        trial::REPLAYS.set(0);
        let dump = file.dump().unwrap();
        let items = dump.items();
        assert_eq!(
            items
                .iter()
                .filter(|i| i.kind.as_deref() == Some("table"))
                .count(),
            tables
        );
        assert_eq!(
            trial::REPLAYS.get(),
            baseline,
            "{paras} {tables} {formatted}"
        );
        if baseline > 0 {
            assert!(
                dump.warnings()
                    .iter()
                    .any(|w| w.message().contains("row formatting"))
            );
            continue;
        }
        let blank = create(FileFormat::Doc).unwrap();
        let h = history(&mut items.iter());
        for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
            let bound = if mode == BatchMode::Atomic {
                h.atomic
            } else {
                h.total
            };
            let result = blank.batch(items, mode).unwrap();
            let real = result.diagnostics().snapshot_bytes();
            assert!(bound >= real, "{mode:?} {bound} < {real}");
            assert!(
                result
                    .value()
                    .iter()
                    .all(|r| matches!(r, ItemResult::Applied(_)))
            );
            if formatted && paras == 200 {
                let text = result.file().text().unwrap();
                assert_eq!(text.matches("word").count(), 10 * paras);
                assert!(text.contains("Cell"));
            }
        }
    }
}

#[test]
fn history_bounds_cover_doc_fixtures() {
    let blank = create(FileFormat::Doc).unwrap();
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
            if !entry.file_type().unwrap().is_file() || path.extension().is_none_or(|e| e != "doc")
            {
                continue;
            }
            let Ok(dump) = open_bytes(std::fs::read(&path).unwrap()).and_then(|f| f.dump()) else {
                continue;
            };
            let bound = history(&mut dump.items().iter());
            for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
                let done = blank.batch(dump.items(), mode);
                let ceiling = if mode == BatchMode::Atomic {
                    bound.atomic
                } else {
                    bound.total
                };
                let real = match done {
                    Ok(done) => {
                        let real = done.diagnostics().snapshot_bytes();
                        if mode == BatchMode::BestEffort {
                            assert!(bound.required_min <= real, "{path:?}");
                        }
                        real
                    },
                    Err(e) if e.code() == Code::LimitExceeded => {
                        SemanticLimits::default().max_snapshot_bytes() + 1
                    },
                    Err(_) => continue,
                };
                assert!(ceiling >= real, "{path:?} {mode:?} {ceiling} < {real}");
                checked += 1;
            }
        }
    }
    assert!(checked > 100, "{checked} replays");
}

#[test]
fn a_picture_after_plain_paragraphs_needs_no_trial() {
    let mut writer = litchi_doc::Builder::new();
    for _ in 0..700 {
        writer.add_paragraph("word").unwrap();
    }
    let bytes =
        include_bytes!("../../../../../../../test-data/officecli/examples/word/pictures-logo.png");
    writer
        .insert_picture(litchi_doc::writer::Picture::new(bytes.to_vec()).unwrap())
        .unwrap();
    let file = open_bytes(writer.build().unwrap().to_bytes().unwrap()).unwrap();
    trial::REPLAYS.set(0);
    let dump = file.dump().unwrap();
    assert_eq!(trial::REPLAYS.get(), 0);
    assert!(
        dump.items()
            .iter()
            .any(|i| i.kind.as_deref() == Some("picture"))
    );
}

#[test]
fn a_picture_shares_the_replay_trial_for_paragraph_formatting() {
    let mut writer = litchi_doc::Builder::new();
    for _ in 0..270 {
        writer
            .add_paragraph_with_format(
                "text",
                Default::default(),
                litchi_doc::ParagraphFormatting {
                    left_indent_chars: Some(100),
                    ..Default::default()
                },
            )
            .unwrap();
    }
    let source = open_bytes(writer.build().unwrap().to_bytes().unwrap()).unwrap();
    let picture = crate::NewNode::wire("picture").prop(
        crate::Key::wire("src"),
        "data:image/png;base64,iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAIAAACQd1PeAAAAD0lEQVR4AQEEAPv/AP8AAAMBAQCNHeWCAAAAAElFTkSuQmCC",
    );
    let edited = source.add("/body/p[1]", picture).unwrap();
    trial::REPLAYS.set(0);
    source.dump().unwrap();
    let baseline = trial::REPLAYS.replace(0);
    let dump = edited.file.dump().unwrap();
    assert!(
        dump.items()
            .iter()
            .any(|i| i.kind.as_deref() == Some("picture"))
    );
    assert!(baseline > 0);
    assert_eq!(trial::REPLAYS.get(), baseline);
}

#[test]
fn one_comment_among_plain_paragraphs_needs_no_trial() {
    let mut builder = litchi_doc::Builder::new();
    for _ in 0..700 {
        builder.add_paragraph("Text").unwrap();
    }
    let file = open_bytes(builder.build().unwrap().to_bytes().unwrap()).unwrap();
    let new = crate::NewNode::wire("comment").prop(crate::Key::wire("author"), "Ann");
    let added = file.add("/body/p[350]", new).unwrap();
    trial::REPLAYS.set(0);
    let dump = added.file.dump().unwrap();
    assert_eq!(trial::REPLAYS.get(), 0);
    assert_eq!(dump.items().iter().filter(|i| comment(i)).count(), 1);
    let h = history(&mut dump.items().iter());
    let blank = create(FileFormat::Doc).unwrap();
    for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
        let done = blank.batch(dump.items(), mode).unwrap();
        assert!(h.atomic + h.file * 4 * 3 >= done.diagnostics().snapshot_bytes());
    }
}

#[test]
fn a_text_watermark_after_many_paragraphs_needs_no_trial() {
    let mut builder = litchi_doc::Builder::new();
    for _ in 0..700 {
        builder.add_paragraph("Text").unwrap();
    }
    let file = open_bytes(builder.build().unwrap().to_bytes().unwrap()).unwrap();
    let added = file
        .add(
            "/",
            crate::NewNode::wire("watermark").prop(crate::Key::wire("text"), "Draft"),
        )
        .unwrap();
    trial::REPLAYS.set(0);
    let dump = added.file.dump().unwrap();
    assert_eq!(trial::REPLAYS.get(), 0);
    assert_eq!(
        dump.items().last().unwrap().kind.as_deref(),
        Some("watermark")
    );
    for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
        let done = create(FileFormat::Doc)
            .unwrap()
            .batch(dump.items(), mode)
            .unwrap();
        assert!(done.file().get("/watermark").is_ok());
    }
}
