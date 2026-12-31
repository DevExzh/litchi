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
                let mut props = json!({"rows": rows, "cols": cols + 1});
                if tables % 2 == 0 {
                    props["align"] = json!("center");
                }
                items.push(json!({"command": "add", "parent": "/body", "type": "table",
                    "props": props}));
                if self.below(2) == 0 {
                    let last = format!("/body/tbl[{tables}]/tr[{rows}]/tc[{}]", cols + 1);
                    items.push(json!({"command": "remove", "path": last}));
                }
                for (path, props) in [
                    (cell.clone(), json!({"width": "821dxa"})),
                    (cell.clone(), json!({"valign": "center"})),
                    (cell.clone(), json!({"shd": "#FF0000"})),
                    (
                        cell.clone(),
                        json!({"padding.top": "100", "textDirection": "btLr"}),
                    ),
                    (format!("{cell}/p[1]"), json!({"align": "center"})),
                    (
                        format!("{cell}/p[1]"),
                        json!({"spaceAfter": "3.75pt", "tabs": "720:left,1440:right,9070:center"}),
                    ),
                    (
                        format!("{cell}/p[1]"),
                        json!({"shd": "clear;auto;C0C0C0", "indent": "28.8pt"}),
                    ),
                    (
                        format!("/body/tbl[{tables}]/tr[1]"),
                        json!({"header": true}),
                    ),
                ] {
                    if self.below(3) != 0 {
                        items.push(json!({"command": "set", "path": path, "props": props}));
                    }
                }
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
    let (_, each) = ungrouped(&steps);
    let (upper, least) = (grouped(&steps, BatchMode::Atomic), least_best(&steps));
    let ceiling = ceiling(items, items.len(), 0) - import(0, 0, 0);
    assert!(together <= upper, "{what}: atomic {together} > {upper}");
    let best = grouped(&steps, BatchMode::BestEffort);
    assert!(alone <= best, "{what}: grouped {alone} > {best}");
    assert!(together <= alone, "{what}: {together} > {alone}");
    assert!(alone <= each, "{what}: separate {alone} > {each}");
    assert!(each <= ceiling, "{what}: ceiling {each} > {ceiling}");
    assert!(least <= alone, "{what}: least {least} > {alone}");
    let (floor, maximum) = table_history(items, &steps);
    assert!(
        alone <= maximum,
        "{what}: table ceiling {maximum} < {alone}"
    );
    assert!(
        floor <= together,
        "{what}: table prefix {floor} > {together}"
    );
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
    let blank = (spent - EMPTY.len()) / 2;
    assert!(blank <= APPEND_BLANK, "{spent}");
    for cols in [1, 5, 9, 10, 14, 40] {
        let items = parse(&[
            json!({"command":"meta","dumpVersion":2}),
            json!({"command":"add","parent":"/body","type":"table","props":{"rows":2,"cols":cols}}),
        ]);
        let [spent, ..] = check(&items, "plain table");
        let (least, most) = table_markup(&items[1]).unwrap();
        assert!((least..=most).contains(&(spent - 2 * blank)));
        if cols <= 9 {
            assert_eq!(least, most);
        }
    }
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
fn mixed_stories_after_grouped_paragraphs_need_no_replay() {
    // Repeated tab stops keep the actual edits small while the upper
    // bound reserves a full stop list for each. The final paragraphs
    // share one step in both modes despite the preceding settings.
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
    assert_eq!(REPLAYS.get(), 0);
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
            assert!(spent(items, mode) <= grouped(&steps(items), mode));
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

#[test]
fn interruptions_only_split_their_own_append_group() {
    let mut items = vec![
        json!({"command":"meta","dumpVersion":2}),
        json!({"command":"add","parent":"/numbering","type":"abstractNum","props":{"id":100,"format":"decimal"}}),
        json!({"command":"add","parent":"/numbering","type":"num","props":{"id":100,"abstractNumId":100,"continue":true}}),
    ];
    let paragraph = json!({"command":"add","parent":"/body","type":"paragraph",
        "props":{"text":"word ".repeat(1000)}});
    items.extend(std::iter::repeat_n(paragraph.clone(), 120));
    items.push(json!({"command":"add","parent":"/body","type":"paragraph",
        "props":{"numId":100,"numLevel":"0","text":"List"}}));
    items
        .push(json!({"command":"add","parent":"/body","type":"table","props":{"rows":1,"cols":1}}));
    let cell = "/body/tbl[1]/tr[1]/tc[1]";
    for style in ["bold", "italic"] {
        items.push(
            json!({"command":"add","parent":format!("{cell}/p[1]"),"type":"run",
            "props":{"text":style,(style):true}}),
        );
    }
    items.push(json!({"command":"add","parent":cell,"type":"paragraph","props":{"text":"Second"}}));
    items.extend(std::iter::repeat_n(paragraph, 120));
    items.push(json!({"command":"add","parent":"/","type":"header","props":{"text":"Report"}}));
    let file = crate::create(FileFormat::Docx)
        .unwrap()
        .batch(&parse(&items), BatchMode::Atomic)
        .unwrap()
        .into_file();
    let titled = file
        .set("/", crate::Props::from_wire([("title", "Report")]))
        .unwrap();
    for (source, title) in [(&file, false), (&titled, true)] {
        REPLAYS.set(0);
        let dump = source.dump().unwrap();
        let commands = dump.items();
        assert_eq!(
            commands.last().unwrap().kind.as_deref(),
            Some("wordStories")
        );
        assert!(commands.iter().any(|i| {
            i.props
                .as_ref()
                .is_some_and(|p| p.get(crate::Key::wire("numId")).is_some())
        }));
        assert_eq!(
            commands
                .iter()
                .filter(|i| i.parent.as_deref() == Some("/body/tbl[1]/tr[1]/tc[1]/p[1]"))
                .count(),
            2
        );
        assert!(
            commands
                .iter()
                .any(|i| i.parent.as_deref() == Some(cell) && is(i, &["paragraph"]))
        );
        assert_eq!(
            commands
                .iter()
                .any(|i| i.path.as_deref() == Some("/metadata")),
            title
        );
        assert_eq!(REPLAYS.get(), 0);
        check(
            &commands[..commands.len() - 1 - usize::from(title)],
            "interrupted report",
        );
    }
}

#[test]
fn staging_restarts_after_a_full_window_or_a_list_item() {
    let p = json!({"command":"add","parent":"/body","type":"paragraph"});
    let list = json!({"command":"add","parent":"/body","type":"paragraph","props":{"numId":1}});
    let items = parse(&[p.clone(), p, list]);
    let mut room = 0;
    assert!(!continues_append(&items[0], &mut room));
    let remaining = room;
    assert!(continues_append(&items[1], &mut room));
    assert!(room < remaining);
    room = 1;
    assert!(!continues_append(&items[1], &mut room));
    assert_eq!(room, remaining);
    assert!(!continues_append(&items[2], &mut room));
    assert!(!continues_append(&items[0], &mut room));
    assert_eq!(room, remaining);
}

#[test]
fn run_at_a_window_boundary_only_retains_its_inserted_bytes() {
    let items = parse(&[
        json!({"command":"meta","dumpVersion":2}),
        json!({"command":"add","parent":"/body","type":"paragraph","props":{"text":"x".repeat(32000)}}),
        json!({"command":"add","parent":"/body/p[1]","type":"run","props":{"text":"continued"}}),
        json!({"command":"add","parent":"/body","type":"paragraph","props":{"text":"next"}}),
    ]);
    let limits = SemanticLimits::builder()
        .max_staged_bytes(1)
        .unwrap()
        .build()
        .unwrap();
    let mode = BatchMode::BestEffort;
    let options = crate::batch::Options::new()
        .mode(mode)
        .edit_options(crate::EditOptions::new().semantic_limits(limits));
    let blank = crate::create(FileFormat::Docx).unwrap();
    let mut steps = steps(&items);
    steps[2] = Step::read(&items[2], false, false);
    steps[3] = Step::read(&items[3], false, false);
    let charge = |n| {
        blank
            .batch_with(&items[..n], &options)
            .unwrap()
            .diagnostics()
            .snapshot_bytes()
    };
    assert_eq!(charge(3) - charge(2), steps[2].most.bytes());
    assert!(charge(4) <= grouped(&steps, mode));
}

#[test]
fn a_formatted_early_table_does_not_cause_a_trial() {
    let list = [
        json!({"command":"meta","dumpVersion":2}),
        json!({"command":"add","parent":"/numbering","type":"abstractNum","props":{"id":100,"format":"decimal"}}),
        json!({"command":"add","parent":"/numbering","type":"num","props":{"id":100,"abstractNumId":100}}),
    ];
    let cell = "/body/tbl[1]/tr[1]/tc[1]";
    let set = |path: &str, props: Value| json!({"command":"set","path":path,"props":props});
    let table = |cols: usize| json!({"command":"add","parent":"/body","type":"table","props":{"rows":4,"cols":cols}});
    for (what, table) in [
        ("plain", vec![table(4)]),
        ("ten columns", vec![table(10)]),
        ("fourteen columns", vec![table(14)]),
        (
            "centred table",
            vec![table(4), set("/body/tbl[1]", json!({"align":"center"}))],
        ),
        (
            "centred cell",
            vec![
                table(4),
                set(&format!("{cell}/p[1]"), json!({"align":"center"})),
            ],
        ),
        (
            "cell in the middle",
            vec![table(4), set(cell, json!({"valign":"center"}))],
        ),
        (
            "space after",
            vec![
                table(4),
                set(&format!("{cell}/p[1]"), json!({"spaceAfter":"0pt"})),
            ],
        ),
        (
            "two settings",
            vec![
                table(4),
                set(
                    &format!("{cell}/p[1]"),
                    json!({"align":"center","spaceAfter":"0pt"}),
                ),
            ],
        ),
        (
            "padding",
            vec![table(4), set(cell, json!({"padding.top":"100"}))],
        ),
        (
            "merged cell",
            vec![
                table(4),
                json!({"command":"remove","path":"/body/tbl[1]/tr[1]/tc[4]"}),
                set("/body/tbl[1]/tr[1]/tc[3]", json!({"width":"4680dxa"})),
            ],
        ),
    ] {
        let mut items = list.to_vec();
        items.extend(table);
        for _ in 0..300 {
            items.push(json!({"command":"add","parent":"/body","type":"paragraph",
                "props":{"text":"word ".repeat(600)}}));
            items.push(json!({"command":"add","parent":"/body","type":"paragraph",
                "props":{"numId":100,"numLevel":"0","text":"List"}}));
        }
        items.push(json!({"command":"add","parent":"/","type":"header","props":{"text":"Report"}}));
        let file = crate::create(FileFormat::Docx)
            .unwrap()
            .batch(&parse(&items), BatchMode::Atomic)
            .unwrap()
            .into_file();
        let titled = file
            .set("/", crate::Props::from_wire([("title", "Report")]))
            .unwrap();
        for source in [&file, &titled] {
            REPLAYS.set(0);
            let dump = source.dump().unwrap();
            assert!(dump.items().len() > 600, "{what}");
            assert_eq!(REPLAYS.get(), 0, "{what}");
        }
    }
}

#[test]
fn uneven_tables_need_no_trial_for_locale_or_title() {
    // The first two large cases straddle the history limit. Every other table
    // loses one empty cell on three rows during replay.
    let mut source = vec![json!({"command":"meta","dumpVersion":2})];
    for table in 1..=100 {
        source.push(json!({"command":"add","parent":"/body","type":"table",
            "props":{"rows":20,"cols":4}}));
        for row in 1..=20 {
            let short = table % 2 == 1 && row % 7 == 1;
            let path = format!("/body/tbl[{table}]/tr[{row}]");
            for col in 1..=if short { 3 } else { 4 } {
                let text = if short {
                    "a".to_owned()
                } else {
                    format!("{}a", row - 1)
                };
                source.push(
                    json!({"command":"add","parent":format!("{path}/tc[{col}]/p[1]"),
                    "type":"run","props":{"text":text}}),
                );
            }
            if short {
                source.push(json!({"command":"remove","path":format!("{path}/tc[4]")}));
            }
        }
        source.push(json!({"command":"add","parent":"/body","type":"paragraph"}));
        if table == 2 {
            check(&parse(&source), "uneven rows");
        }
        if !matches!(table, 94 | 95 | 100) {
            continue;
        }
        let mut out = crate::batch::dump::Out::new(FileFormat::Docx);
        out.items = parse(&source);
        let ordinary = out.items.len();
        out.set("/", crate::Props::from_wire([("locale", "en-US")]));
        let limit = SemanticLimits::default().max_snapshot_bytes();
        let steps = steps(&out.items[..ordinary]);
        if table == 94 {
            assert!(table_history(&out.items, &steps).1 < limit);
        } else {
            assert!(table_history(&out.items, &steps).0 > limit);
        }
        REPLAYS.set(0);
        let fits = fits(&mut out, ordinary, REFERENCES, Selection::Independent);
        assert_eq!(fits, table == 94);
        out.items.truncate(ordinary + usize::from(fits));
        let titled = crate::create(FileFormat::Docx)
            .unwrap()
            .set("/metadata", crate::Props::from_wire([("title", "Report")]))
            .unwrap();
        crate::batch::dump::metadata::emit(&mut out, &titled, 0);
        assert_eq!(out.items.len(), ordinary + if fits { 2 } else { 0 });
        assert_eq!(REPLAYS.get(), 0);
    }
}

#[test]
fn one_chart_beside_plain_paragraphs_needs_no_trial() {
    let mut commands = vec![
        json!({"command":"add","parent":"/body","type":"paragraph","props":{"text":"word ".repeat(8)}});
        700
    ];
    commands.push(json!({"command":"add","parent":"/body/p[420]","type":"chart","props":{"data":"Sales:1,2,3","refline":"2"}}));
    let blank = crate::create(FileFormat::Docx).unwrap();
    let file = blank
        .batch(&parse(&commands), BatchMode::Atomic)
        .unwrap()
        .into_file();
    REPLAYS.set(0);
    let dump = file.dump().unwrap();
    assert_eq!(REPLAYS.get(), 0);
    let chart = dump
        .items()
        .iter()
        .find(|i| i.kind.as_deref() == Some("chart"))
        .unwrap();
    assert_eq!(chart.parent.as_deref(), Some("/body/p[420]"));
    for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
        let replay = blank.batch(dump.items(), mode).unwrap();
        replay.file().get("/body/p[420]/chart[1]").unwrap();
    }
}

#[test]
fn a_chart_after_a_large_atomic_append_does_not_retry_the_failed_prefix() {
    let paragraph = json!({"command":"add","parent":"/body","type":"paragraph"});
    let text = "x".repeat(10_000);
    let mut commands = Vec::new();
    for i in 1..=500 {
        commands.push(paragraph.clone());
        commands.push(json!({"command":"add","parent":format!("/body/p[{i}]"),"type":"run","props":{"text":text}}));
    }
    commands.push(
        json!({"command":"add","parent":"/body/p[1]","type":"chart","props":{"data":"A:3,6"}}),
    );
    let items = parse(&commands);
    let (_, near) = tail_near(&items[..items.len() - 1], &[256 * 1024], 0, false);
    assert!(!near.atomic && !near.best_effort);
}

#[test]
fn chart_budget_measures_text_before_replaying_a_report() {
    let mut commands = vec![json!({"command":"meta","dumpVersion":2})];
    for i in 1..=900 {
        commands.push(json!({"command":"add","parent":"/body","type":"paragraph"}));
        commands.push(json!({"command":"add","parent":format!("/body/p[{i}]"),"type":"run","props":{"text":"A & B ".repeat(72)}}));
        if i % 12 == 0 {
            commands.push(json!({"command":"add","parent":"/body","type":"table","props":{"rows":5,"cols":3}}));
        }
    }
    commands.push(json!({"command":"add","parent":"/body/p[1]","type":"chart","props":{"data":"Sales:1,2,3"}}));
    let mut items = parse(&commands);
    let start = items.len() - 1;
    let (_, near) = tail_near(&items[..start], &[256 * 1024], 0, false);
    assert!(!near.atomic && !near.best_effort);
    let mut ranks = vec![0; items.len()];
    ranks[start] = 1;
    REPLAYS.set(0);
    trial::settle(
        FileFormat::Docx,
        &mut items,
        &mut ranks,
        near,
        &|items, _| items.count(),
        &mut |_, _, _| {},
    );
    assert_eq!(REPLAYS.get(), 0);
}

#[test]
fn chart_budget_does_not_retry_a_full_prefix() {
    use crate::batch::dump::{Out, embedded};
    let mut out = Out::new(FileFormat::Docx);
    out.docx_prefix_full = Some(BatchMode::Atomic);
    out.embedded.record(
        "/body/p[1]",
        crate::format::chart::dump::Embedded {
            props: crate::Props::from_wire([("data", "A:1,2")]),
            omitted: None,
            bytes: 600_000,
        },
    );
    REPLAYS.set(0);
    embedded::finish(&mut out, 0);
    assert_eq!(REPLAYS.get(), 0);
    assert!(out.items.is_empty());
    assert!(out.warnings.iter().any(|w| w.message().contains("chart")));
}

#[test]
fn chart_budget_keeps_story_and_series_payloads_out_of_append_groups() {
    let mut commands = vec![json!({"command":"meta","dumpVersion":2})];
    for i in 1..=900 {
        commands.push(json!({"command":"add","parent":"/body","type":"paragraph"}));
        commands.push(json!({"command":"add","parent":format!("/body/p[{i}]"),"type":"run","props":{"text":"X".repeat(400)}}));
    }
    commands.push(json!({"command":"import","path":"/","type":"wordStories","props":{"block/1":"x".repeat(200_000)}}));
    let required = commands.len();
    for _ in 0..30 {
        commands.push(json!({"command":"add","parent":"/body/p[1]","type":"chart","props":{"series1.values":"10,".repeat(1000)+"20"}}));
    }
    let items = parse(&commands);
    let (keep, near) = tail_near(&items[..required], &[20 * 1024 * 1024; 30], 200_000, false);
    assert_eq!(keep, 30);
    assert!(!near.atomic && !near.best_effort);

    let (keep, near) = tail_near(&items[..required], &[1024, usize::MAX], 200_000, false);
    assert_eq!(keep, 1);
    assert!(!near.atomic && !near.best_effort);
}

#[test]
fn table_bounds_include_formats_more_paragraphs_and_body_runs() {
    let cell = "/body/tbl[1]/tr[1]/tc[1]";
    let items = parse(&[
        json!({"command":"meta","dumpVersion":2}),
        json!({"command":"add","type":"table","parent":"/body","props":{"rows":2,"cols":2}}),
        json!({"command":"set","path":cell,"props":{"valign":"center"}}),
        json!({"command":"set","path":format!("{cell}/p[1]"),"props":{"align":"center"}}),
        json!({"command":"add","type":"run","parent":format!("{cell}/p[1]"),"props":{"text":"A"}}),
        json!({"command":"add","type":"paragraph","parent":cell}),
        json!({"command":"add","type":"run","parent":format!("{cell}/p[2]"),"props":{"text":"B"}}),
        json!({"command":"remove","path":"/body/tbl[1]/tr[2]/tc[2]"}),
        json!({"command":"add","type":"paragraph","parent":"/body"}),
        json!({"command":"add","type":"run","parent":"/body/p[1]","props":{"text":"after"}}),
    ]);
    let (least, most) = table_history(&items, &steps(&items));
    assert!(least > 0 && most < usize::MAX);
    for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
        assert!((least..=most).contains(&spent(&items, mode)));
    }
}

#[test]
fn one_styled_table_after_grouped_paragraphs_needs_no_trial() {
    let mut items = vec![
        json!({"command":"meta", "dumpVersion":2}),
        json!({"command":"add","parent":"/styles","type":"style","props":{"id":"Grid","type":"table"}}),
    ];
    let text = "word ".repeat(120);
    for _ in 0..700 {
        items.push(json!({"command":"add","parent":"/body","type":"paragraph","props":{"text":text,"align":"center"}}));
    }
    items.push(json!({"command":"add","parent":"/body","type":"table","props":{"style":"Grid","rows":2,"cols":2}}));
    let file = crate::create(FileFormat::Docx)
        .unwrap()
        .batch(&parse(&items), BatchMode::Atomic)
        .unwrap()
        .into_file();
    REPLAYS.set(0);
    let dump = file.dump().unwrap();
    assert_eq!(REPLAYS.get(), 0);
    let last = dump.items().last().unwrap();
    assert_eq!(last.command, "import");
    assert!(
        last.props
            .as_ref()
            .unwrap()
            .get(crate::Key::wire("styles"))
            .is_some()
    );
}
