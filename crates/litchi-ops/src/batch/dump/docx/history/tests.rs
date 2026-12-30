use super::trial::REPLAYS;
use super::*;
use serde_json::{Value, json};

fn parse(items: &[Value]) -> Vec<BatchItem<'static>> {
    let bytes = serde_json::to_vec(items).unwrap().leak();
    crate::batch::from_bytes(bytes, &crate::batch::SourceLimits::default()).unwrap()
}

struct Random(u64);

impl Random {
    fn below(&mut self, n: usize) -> usize {
        self.0 ^= self.0 << 13;
        self.0 ^= self.0 >> 7;
        self.0 ^= self.0 << 17;
        (self.0 % n as u64) as usize
    }

    fn text(&mut self, large: bool) -> String {
        const PIECES: [&str; 10] = [
            "word ", "a=b;", "& ", "<", "\u{e9}", "\u{2011}", "\u{ad}", "\t", "\n", "\u{4e2d}",
        ];
        let size = match self.below(if large { 6 } else { 3 }) {
            0 => 0,
            1 => self.below(12),
            2 => self.below(400),
            // Around the size that leaves an append run.
            _ => 32 * 1024 - 40 + self.below(80),
        };
        let mixed = self.below(3) == 0;
        let mut text = String::new();
        while text.len() < size {
            text += if mixed { PIECES[self.below(10)] } else { "x" };
        }
        text
    }

    fn props(&mut self, run: bool, large: bool) -> Value {
        let mut props = serde_json::Map::new();
        if self.below(4) != 0 {
            props.insert("text".into(), self.text(large).into());
        }
        let choices: &[(&str, Value)] = if run {
            &[
                ("bold", json!(true)),
                ("size", json!("13.5pt")),
                ("color", json!("#C00000")),
                ("font.latin", json!("A&B \"Sans\"")),
                ("font.cs", json!("Hiragino Mincho ProN W3")),
                ("underline", json!("single")),
                ("lang.latin", json!("en-US")),
                ("shading", json!("#E6E6E6")),
                ("textOutline", json!("2pt;accent1+lumMod75+alpha60;round")),
                ("w14glow", json!("accent2+satMod175;5;40")),
            ]
        } else {
            &[
                ("align", json!("justify")),
                ("indent", json!("28.8pt")),
                ("border.top", json!("single;4;5B9BD5;10")),
                ("border.left", json!("single;4;5B9BD5;10")),
                ("spaceAfter", json!("3.75pt")),
                ("lineSpacing", json!("1.15x")),
                ("tabs", json!("720:left,1440:right,9070:center")),
                ("markRPr.bold", json!(true)),
                ("markRPr.font.latin", json!("Times New Roman")),
                ("shd", json!("clear;auto;C0C0C0")),
            ]
        };
        for (key, value) in choices {
            if self.below(5) == 0 {
                props.insert((*key).into(), value.clone());
            }
        }
        Value::Object(props)
    }

    fn items(&mut self, count: usize, large: bool) -> Vec<BatchItem<'static>> {
        let mut items = vec![json!({"command": "meta", "dumpVersion": 2})];
        let (mut paragraphs, mut tables) = (0, 0);
        while items.len() < count {
            let kind = self.below(12);
            if kind < 6 || paragraphs == 0 {
                paragraphs += 1;
                let props = self.props(false, large);
                items.push(
                    json!({"command": "add", "parent": "/body", "type": "paragraph", "props": props}),
                );
            } else if kind < 10 {
                let props = self.props(true, large);
                let parent = format!("/body/p[{paragraphs}]");
                items.push(
                    json!({"command": "add", "parent": parent, "type": "run", "props": props}),
                );
            } else if kind == 10 {
                tables += 1;
                let (rows, cols) = (1 + self.below(4), 1 + self.below(4));
                let cell = format!("/body/tbl[{tables}]/tr[{rows}]/tc[{cols}]");
                items.push(json!({"command": "add", "parent": "/body", "type": "table",
                    "props": {"rows": rows, "cols": cols, "align": "center"}}));
                items.push(json!({"command": "set", "path": cell, "props": {"width": "821dxa"}}));
                for _ in 0..self.below(4) {
                    let props = self.props(true, large);
                    items.push(json!({"command": "add", "parent": format!("{cell}/p[1]"),
                        "type": "run", "props": props}));
                }
            } else {
                let path = format!("/body/p[{paragraphs}]");
                items.push(json!({"command": "set", "path": path, "props": {"align": "right"}}));
            }
        }
        parse(&items)
    }
}

fn spent(items: &[BatchItem<'_>], mode: BatchMode) -> usize {
    let blank = crate::create(FileFormat::Docx).unwrap();
    let commit = blank
        .batch(items, mode)
        .unwrap_or_else(|error| panic!("{error}: {:?}", error.item().map(|item| &items[item])));
    for result in commit.value() {
        assert!(!matches!(result, ItemResult::Failed(_)), "{result:?}");
    }
    commit.diagnostics().snapshot_bytes()
}

/// No bound may lie on the wrong side of what the replay retains.
fn check(items: &[BatchItem<'_>], what: &str) -> [usize; 6] {
    let (together, alone) = (
        spent(items, BatchMode::Atomic),
        spent(items, BatchMode::BestEffort),
    );
    let steps = steps(items);
    let (_, each) = separate(&steps);
    let (upper, least) = (atomic(&steps), least_separate(&steps));
    let ceiling = ceiling(items, items.len(), 0) - import(0, 0, 0);
    assert!(together <= upper, "{what}: atomic {together} > {upper}");
    if shared_appends(items) {
        assert!(alone <= upper, "{what}: grouped {alone} > {upper}");
    }
    assert!(together <= alone, "{what}: {together} > {alone}");
    assert!(alone <= each, "{what}: separate {alone} > {each}");
    assert!(each <= ceiling, "{what}: ceiling {each} > {ceiling}");
    assert!(least <= alone, "{what}: least {least} > {alone}");
    [together, upper, least, alone, each, ceiling]
}

#[test]
fn the_history_bounds_hold_for_random_documents() {
    let rounds = std::env::var("LITCHI_HISTORY_ROUNDS").map_or(12, |n| n.parse().unwrap());
    for seed in 1..=rounds {
        let mut random = Random(u64::wrapping_mul(seed, 0x9e37_79b9_7f4a_7c15));
        let count = 2 + random.below(if rounds > 12 { 60 } else { 24 });
        let large = seed % 3 == 0;
        let items = random.items(count, large);
        let found = check(&items, &format!("seed {seed}"));
        if rounds > 12 {
            println!("{seed} {count} {found:?}");
        }
    }
}

#[test]
fn a_value_past_the_append_size_ends_a_run_of_additions() {
    let build = |size: usize| {
        let text = "x".repeat(size);
        let mut items = vec![json!({"command": "meta", "dumpVersion": 2})];
        for _ in 0..20 {
            items.push(
                json!({"command": "add", "parent": "/body", "type": "paragraph",
                "props": {"text": text, "align": "right"}}),
            );
            items.push(
                json!({"command": "add", "parent": "/body", "type": "paragraph",
                "props": {"text": "between", "align": "right"}}),
            );
        }
        parse(&items)
    };
    let [joined, ..] = check(&build(32 * 1024), "joined");
    let [split, ..] = check(&build(32 * 1024 + 1), "split");
    assert!(split > joined * 5, "{joined} {split}");
}

#[test]
fn a_new_document_is_not_larger_than_assumed() {
    let paragraph = json!({"command": "add", "parent": "/body", "type": "paragraph"});
    let items = parse(&[json!({"command": "meta", "dumpVersion": 2}), paragraph]);
    let [spent, ..] = check(&items, "one paragraph");
    assert!((spent - EMPTY.len()) / 2 <= BLANK, "{spent}");
}

#[test]
fn runs_behind_their_paragraph_share_one_step() {
    let mut items = vec![json!({"command": "meta", "dumpVersion": 2})];
    for at in 1..=50 {
        items.push(json!({"command": "add", "parent": "/body", "type": "paragraph"}));
        for bold in [true, false] {
            items.push(json!({"command": "add", "parent": format!("/body/p[{at}]"),
                "type": "run", "props": {"text": "x".repeat(200), "bold": bold}}));
        }
    }
    let [together, upper, ..] = check(&parse(&items), "runs");
    assert!(upper < together * 3 / 2, "{together} {upper}");
}

#[test]
fn a_smart_tag_after_plain_paragraphs_needs_no_trial() {
    let mut commands = vec![json!({"command":"meta", "dumpVersion":2})];
    for n in 1..=2000 {
        commands.push(json!({"command":"add","parent":"/body","type":"paragraph"}));
        commands.push(
            json!({"command":"add","parent":format!("/body/p[{n}]"),"type":"run",
            "props":{"text":format!("{}{n}", "word ".repeat(8))}}),
        );
    }
    let ordinary = commands.len();
    let xml = r#"<w:p xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:smartTag w:uri="u" w:element="e"><w:r><w:t>tag</w:t></w:r></w:smartTag></w:p>"#;
    commands.push(
        json!({"command":"import","path":"/","type":"wordStories","props":{"block/2001":xml}}),
    );
    let mut out = crate::batch::dump::Out::new(FileFormat::Docx);
    out.items = parse(&commands);
    let bytes = "block/2001".len() + xml.len();
    assert!(ceiling(&out.items, ordinary, bytes) > SemanticLimits::default().max_snapshot_bytes());
    REPLAYS.set(0);
    assert!(fits(&mut out, ordinary, bytes, Selection::Independent));
    assert_eq!(REPLAYS.get(), 0);
    assert!(crate::batch::execute::permits_stories(
        &out.items[..ordinary]
    ));
}

#[test]
fn formatted_cells_and_list_paragraphs_keep_their_story_without_a_trial() {
    use crate::tests::{content_type, minimal_ooxml};
    let runs = r#"<w:r><w:rPr><w:b/></w:rPr><w:t>w0</w:t></w:r><w:r><w:t>x</w:t></w:r>"#.repeat(3);
    let paragraph = format!(
        r#"<w:p><w:pPr><w:numPr><w:ilvl w:val="0"/><w:numId w:val="1"/></w:numPr></w:pPr>{runs}</w:p>"#
    );
    let cell = r#"<w:tc><w:tcPr><w:vAlign w:val="center"/></w:tcPr><w:p><w:pPr><w:snapToGrid w:val="0"/></w:pPr><w:r><w:rPr><w:b/></w:rPr><w:t>word word word word 123.1</w:t></w:r></w:p></w:tc>"#;
    let row = format!("<w:tr>{}</w:tr>", cell.repeat(3));
    for (paragraphs, rows) in [(0, 2), (0, 225), (1100, 60)] {
        let xml = format!(
            r#"<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:body>{}<w:tbl><w:tblPr/><w:tblGrid>{}</w:tblGrid>{}</w:tbl><w:p/><w:p><w:smartTag w:uri="u" w:element="e"><w:r><w:t>tag</w:t></w:r></w:smartTag></w:p></w:body></w:document>"#,
            paragraph.repeat(paragraphs),
            r#"<w:gridCol w:w="3120"/>"#.repeat(3),
            row.repeat(rows)
        );
        let file = crate::open_bytes(minimal_ooxml(
            "word/document.xml",
            content_type::DOCX,
            xml.as_bytes(),
            None,
        ))
        .unwrap();
        REPLAYS.set(0);
        let dump = file.dump().unwrap();
        assert_eq!(REPLAYS.get(), 0, "{rows} rows");
        assert_eq!(dump.items().last().unwrap().command, "import");
        if rows == 2 {
            check(&dump.items()[..dump.items().len() - 1], "formatted cells");
        }
    }
}

#[test]
fn mixed_stories_need_only_the_uncertain_best_effort_replay() {
    // Repeated tab stops keep the actual edits small while the upper
    // bound reserves a full stop list for each. The final paragraphs
    // share one atomic step but push the separate bound over the limit.
    let paragraph = json!({"command":"add","parent":"/body","type":"paragraph"});
    let mut commands = vec![json!({"command":"meta","dumpVersion":2}), paragraph.clone()];
    let tabs = json!({"command":"set","path":"/body/p[1]","props":{"tabs":"720:left"}});
    commands.extend(std::iter::repeat_n(tabs, 243));
    commands.extend(std::iter::repeat_n(paragraph, 8));
    let ordinary = commands.len();
    let link = r#"<w:p xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:hyperlink w:anchor="here"><w:r><w:t>link</w:t></w:r></w:hyperlink></w:p>"#;
    let tag = r#"<w:p xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:smartTag w:uri="u" w:element="e"><w:r><w:t>tag</w:t></w:r></w:smartTag></w:p>"#;
    commands.push(json!({"command":"import","path":"/","type":"wordStories","props":{"block/10":link,"block/11":tag}}));
    let mut out = crate::batch::dump::Out::new(FileFormat::Docx);
    out.items = parse(&commands);
    let bytes = link.len() + tag.len() + "block/10block/11".len();
    REPLAYS.set(0);
    assert!(fits(&mut out, ordinary, bytes, Selection::All));
    assert_eq!(REPLAYS.get(), 1);
    assert_eq!(out.items.last().unwrap().command, "import");
}

#[test]
fn a_default_language_after_plain_paragraphs_needs_no_trial() {
    let mut commands = vec![json!({"command":"meta", "dumpVersion":2})];
    for _ in 0..700 {
        commands.push(json!({"command":"add","parent":"/body","type":"paragraph","props":{"text":"word ".repeat(8)}}));
    }
    commands.push(json!({"command":"set","path":"/","props":{"locale":"en-GB"}}));
    let file = crate::create(FileFormat::Docx)
        .unwrap()
        .batch(&parse(&commands), BatchMode::Atomic)
        .unwrap()
        .into_file();
    REPLAYS.set(0);
    let dump = file.dump().unwrap();
    assert_eq!(REPLAYS.get(), 0);
    assert!(dump.items().iter().any(|item| {
        item.props
            .as_ref()
            .and_then(|p| p.get(crate::Key::wire("locale")))
            .is_some()
    }));
}

#[test]
fn one_frame_beside_plain_paragraphs_needs_no_trial() {
    use crate::tests::{content_type, minimal_ooxml};
    let run = format!("<w:r><w:t>{}</w:t></w:r>", "x".repeat(50));
    let plain = format!("<w:p>{run}</w:p>").repeat(700);
    let xml = format!(
        r#"<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:body><w:p><w:pPr><w:framePr w:w="4320" w:h="720" w:x="120" w:y="60" w:hAnchor="margin" w:vAnchor="text" w:hSpace="180" w:vSpace="180" w:wrap="around"/></w:pPr>{run}</w:p>{plain}</w:body></w:document>"#
    );
    let file = crate::open_bytes(minimal_ooxml(
        "word/document.xml",
        content_type::DOCX,
        xml.as_bytes(),
        None,
    ))
    .unwrap();
    REPLAYS.set(0);
    let dump = file.dump().unwrap();
    assert_eq!(REPLAYS.get(), 0);
    assert_eq!(
        dump.items()
            .iter()
            .filter_map(|item| item.props.as_ref())
            .filter(|p| p.get(crate::Key::wire("framePr.w")).is_some())
            .count(),
        1
    );
}

#[test]
fn tables_between_paragraph_groups_leave_room_for_a_header_and_title() {
    let mut commands = Vec::new();
    for _ in 0..6 {
        for _ in 0..40 {
            commands.push(json!({"command":"add","parent":"/body","type":"paragraph",
                "props":{"text":"word ".repeat(1000)}}));
        }
        commands.push(json!({"command":"add","parent":"/body","type":"table",
            "props":{"rows":2,"cols":2,"data":"a,b;c,d"}}));
    }
    commands.push(json!({"command":"add","parent":"/","type":"header","props":{"text":"Report"}}));
    let file = crate::create(FileFormat::Docx)
        .unwrap()
        .batch(&parse(&commands), BatchMode::Atomic)
        .unwrap()
        .into_file();
    let titled = file
        .set("/", crate::Props::from_wire([("title", "Report")]))
        .unwrap();
    for (source, title) in [(&file, false), (&titled, true)] {
        REPLAYS.set(0);
        let dump = source.dump().unwrap();
        assert_eq!(REPLAYS.get(), 0);
        let items = dump.items();
        assert_eq!(items.last().unwrap().kind.as_deref(), Some("wordStories"));
        assert_eq!(items.iter().filter(|i| is(i, &["table"])).count(), 6);
        assert_eq!(
            items.iter().any(|i| i.path.as_deref() == Some("/metadata")),
            title
        );
        let ordinary = &items[..items.len() - 1 - usize::from(title)];
        assert!(shared_appends(ordinary));
        let [atomic, _, _, best, ..] = check(ordinary, "report");
        assert_eq!(atomic, best);
        for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
            assert!(spent(items, mode) <= super::atomic(&steps(items)));
        }
    }
}

#[test]
fn a_title_does_not_retry_a_body_that_exhausted_history() {
    let file = crate::create(FileFormat::Docx)
        .unwrap()
        .set("/metadata", crate::Props::from_wire([("title", "Report")]))
        .unwrap();
    let mut out = crate::batch::dump::Out::new(FileFormat::Docx);
    // Each new table keeps the large paragraph before and after the edit.
    let mut commands = vec![
        json!({"command":"meta","dumpVersion":2}),
        json!({"command":"add","parent":"/body","type":"paragraph","props":{"text":"x".repeat(3_800_000)}}),
    ];
    commands.extend(std::iter::repeat_n(
        json!({"command":"add","parent":"/body","type":"table","props":{"rows":1,"cols":1}}),
        36,
    ));
    let ordinary = commands.len();
    let xml = r#"<w:p xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:hyperlink w:anchor="here"><w:r><w:t>link</w:t></w:r></w:hyperlink></w:p>"#;
    commands
        .push(json!({"command":"import","path":"/","type":"wordStories","props":{"block/1":xml}}));
    out.items = parse(&commands);
    let bytes = "block/1".len() + xml.len();
    assert!(fits(&mut out, ordinary, bytes, Selection::Anchors));
    REPLAYS.set(0);
    crate::batch::dump::metadata::emit(&mut out, &file, 0);
    assert_eq!(out.items.len(), ordinary + 1);
    assert!(
        out.warnings
            .iter()
            .any(|e| e.property_wire() == Some("metadata"))
    );
    assert_eq!(REPLAYS.get(), 0);
}
