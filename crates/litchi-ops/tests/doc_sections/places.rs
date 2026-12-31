//! Places of paragraphs among tables and section breaks. Text stands directly
//! beside the tables here, with no empty paragraph between.
use super::edits::run;
use super::random::Random;
use super::*;
use std::io::Cursor;

/// The body in order: the text of each paragraph with its path, `|` for each
/// section break and `#` for each table.
type Order = Vec<(String, String)>;

fn order(file: &File) -> Order {
    let mut found = Order::new();
    let nodes: Vec<_> = file
        .query("body > *")
        .unwrap()
        .map(|n| n.unwrap())
        .collect();
    for (at, node) in nodes.iter().enumerate() {
        let view = node.view();
        let path = view.path().to_string();
        if path.starts_with("/section") {
            continue;
        }
        if path.starts_with("/body/tbl") {
            found.push(("#".into(), path));
            continue;
        }
        let shown = view.text().unwrap().unwrap().into_owned();
        let text = shown.trim_start_matches('\n');
        let before_table = nodes
            .get(at + 1)
            .is_some_and(|n| n.view().path().to_string().starts_with("/body/tbl"));
        // A break that stands alone ends its paragraph itself.
        let alone = text.is_empty() && before_table;
        for _ in 0..shown.len() - text.len() + usize::from(alone) {
            found.push(("|".into(), path.clone()));
        }
        if !alone {
            found.push((text.to_owned(), path));
        }
    }
    found
}

fn names(order: &Order) -> Vec<&str> {
    order.iter().map(|(name, _)| name.as_str()).collect()
}

/// A document with its paragraphs, tables and breaks in the given order.
fn build(wanted: &[&str]) -> File {
    let mut builder = litchi_doc::Builder::new();
    let mut breaks = Vec::new();
    for (at, &name) in wanted.iter().enumerate() {
        match name {
            "#" => {
                builder.add_table_in_flow(1, 1).unwrap();
            },
            "|" => breaks.push(at),
            _ => builder.add_paragraph(name).unwrap(),
        }
    }
    let mut bytes = Cursor::new(Vec::new());
    builder.build().unwrap().write_to(&mut bytes).unwrap();
    let mut file = open_bytes(bytes.into_inner()).unwrap();
    for (done, at) in breaks.into_iter().enumerate() {
        file = run(
            &file,
            r#"[{"command":"add","parent":"/body","type":"section"}]"#,
        )
        .unwrap();
        let beside = if matches!(wanted[at - 1], "#" | "|") {
            ("before", wanted[at + 1])
        } else {
            ("after", wanted[at - 1])
        };
        let found = order(&file);
        let (_, path) = found.iter().find(|(name, _)| name == beside.1).unwrap();
        let command = format!(
            r#"[{{"command":"move","path":"/section[{}]","{}":"{path}"}}]"#,
            done + 1,
            beside.0
        );
        file = run(&file, &command).unwrap();
    }
    // Leave no empty paragraph behind a table or at the end.
    while let Some((_, path)) = order(&file).iter().find(|(name, _)| name.is_empty()) {
        file = run(
            &file,
            &format!(r#"[{{"command":"remove","path":"{path}"}}]"#),
        )
        .unwrap();
    }
    assert_eq!(names(&order(&file)), wanted);
    file
}

fn path<'o>(order: &'o Order, name: &str) -> &'o str {
    let (_, path) = order.iter().find(|(n, _)| n == name).unwrap();
    path
}

#[test]
fn a_swap_across_a_table_exchanges_the_places() {
    for wanted in [
        ["A", "#", "B", "C", "D"].as_slice(),
        &["A", "|", "#", "B", "C"],
        &["A", "#", "|", "B", "C"],
        &["A", "|", "#", "|", "B", "C"],
        &["A", "#", "X", "#", "B", "C"],
        &["A", "|", "#", "X", "|", "#", "B", "C"],
        &["A", "|", "B", "C"],
        &["A", "B", "#", "C"],
    ] {
        let file = build(wanted);
        let found = order(&file);
        let (a, b) = (path(&found, "A"), path(&found, "B"));
        let mut expected = wanted.to_vec();
        let at = |name| wanted.iter().position(|n| *n == name).unwrap();
        expected.swap(at("A"), at("B"));
        for (left, right) in [(a, b), (b, a)] {
            let command = format!(r#"[{{"command":"swap","path":"{left}","to":"{right}"}}]"#);
            let done = run(&file, &command).unwrap_or_else(|e| panic!("{wanted:?}: {e}"));
            assert_eq!(names(&order(&done)), expected);
        }
    }
}

#[test]
fn a_move_goes_to_the_named_side_of_a_table_or_break() {
    for (wanted, command, expected) in [
        (
            ["A", "B", "|", "#", "C", "D"].as_slice(),
            ("A", "before", "C"),
            ["B", "|", "#", "A", "C", "D"].as_slice(),
        ),
        (
            &["A", "B", "|", "#", "C", "D"],
            ("B", "before", "C"),
            &["A", "|", "#", "B", "C", "D"],
        ),
        (
            &["A", "B", "|", "#", "C", "D"],
            ("A", "after", "B"),
            &["B", "A", "|", "#", "C", "D"],
        ),
        (
            &["A", "B", "|", "#", "C", "D"],
            ("C", "after", "B"),
            &["A", "B", "C", "|", "#", "D"],
        ),
        (
            &["A", "B", "#", "C", "D"],
            ("D", "after", "B"),
            &["A", "B", "D", "#", "C"],
        ),
        (
            &["A", "B", "#", "C", "D"],
            ("B", "before", "C"),
            &["A", "#", "B", "C", "D"],
        ),
        (
            &["A", "|", "B", "C"],
            ("C", "before", "B"),
            &["A", "|", "C", "B"],
        ),
        (
            &["A", "|", "B", "C"],
            ("B", "after", "A"),
            &["A", "B", "|", "C"],
        ),
    ] {
        let file = build(wanted);
        let found = order(&file);
        let (from, side, to) = command;
        let json = format!(
            r#"[{{"command":"move","path":"{}","{side}":"{}"}}]"#,
            path(&found, from),
            path(&found, to)
        );
        let done = run(&file, &json).unwrap_or_else(|e| panic!("{wanted:?} {command:?}: {e}"));
        assert_eq!(names(&order(&done)), expected, "{command:?}");
    }
}

/// What a query of the body shows. Several breaks alone before a table are one
/// node, and the first break behind a table has none.
fn listed(all: &[String]) -> Vec<&str> {
    let mut shown: Vec<&str> = Vec::new();
    for name in all {
        if name == "#" {
            let breaks = shown.iter().rev().take_while(|n| **n == "|").count();
            let before = shown.len() - breaks;
            let behind_table = before > 0 && shown[before - 1] == "#";
            shown.truncate(before + usize::from(breaks > usize::from(behind_table)));
        }
        shown.push(name);
    }
    shown
}

/// The order after `from` moves beside `to`.
fn moved(before: &[&str], from: usize, to: usize, behind: bool) -> Vec<String> {
    let mut all: Vec<String> = before.iter().map(ToString::to_string).collect();
    // The paragraph's position is already after its leading section
    // breaks. After its predecessor stays on the other side of those marks.
    let at = to + usize::from(behind);
    let name = all.remove(from);
    all.insert(at - usize::from(from < at), name);
    all
}

#[test]
fn random_swaps_and_moves_keep_the_order_of_everything_else() {
    let (mut done, mut refused, mut across) = (0, 0, 0);
    for seed in 1..60 {
        let mut random = Random(seed * 0x9e37_79b9);
        let mut wanted = vec!["A"];
        for name in ["B", "C", "D", "E", "F"] {
            for _ in 0..random.below(3) {
                let last = *wanted.last().unwrap();
                // Two tables or two breaks side by side read as one.
                let next = ["#", "|"][random.below(2)];
                if next != last {
                    wanted.push(next);
                }
            }
            // A break needs a paragraph beside it to be placed.
            let end = &wanted[wanted.len().saturating_sub(3)..];
            if end == ["#", "|", "#"] {
                wanted.pop();
            }
            wanted.push(name);
        }
        let mut file = build(&wanted);
        for _ in 0..6 {
            let found = order(&file);
            let before = names(&found);
            let places: Vec<_> = (0..before.len())
                .filter(|&n| !matches!(before[n], "#" | "|" | ""))
                .collect();
            let from = places[random.below(places.len())];
            let to = places[random.below(places.len())];
            if from == to {
                continue;
            }
            let (kind, expected) = match random.below(4) {
                0 => ("before", moved(&before, from, to, false)),
                1 => ("after", moved(&before, from, to, true)),
                _ => {
                    let mut all: Vec<_> = before.iter().map(ToString::to_string).collect();
                    all.swap(from, to);
                    ("to", all)
                },
            };
            let json = format!(
                r#"[{{"command":"{}","path":"{}","{kind}":"{}"}}]"#,
                if kind == "to" { "swap" } else { "move" },
                found[from].1,
                found[to].1
            );
            let Ok(after) = run(&file, &json) else {
                refused += 1;
                continue;
            };
            let mut found = order(&after);
            // The last section keeps an empty paragraph when its text leaves.
            if found.len() > expected.len() {
                assert_eq!(found.pop().unwrap().0, "");
            }
            assert_eq!(names(&found), listed(&expected), "{seed} {json} {before:?}");
            let sections = |file: &File| file.query("section").unwrap().count();
            assert_eq!(sections(&after), sections(&file), "{seed} {json}");
            done += 1;
            let between = &before[from.min(to)..from.max(to)];
            across += usize::from(kind == "to" && between.contains(&"#"));
            file = after;
        }
    }
    assert!(
        done > 150 && across > 40,
        "{done} edits, {across} swaps across tables, {refused} refused"
    );
}

#[test]
fn a_break_alone_before_a_table_takes_no_edit() {
    let file = build(&["A", "|", "#", "B", "C"]);
    let link = r#""url":"https://example.com/","text":"New""#;
    let bold = format!(r#"{link},"bold":true"#);
    let mut commands: Vec<_> = [
        ("hyperlink", link),
        ("hyperlink", bold.as_str()),
        ("run", r#""text":"New""#),
        ("footnote", r#""text":"New""#),
        ("endnote", r#""text":"New""#),
        ("field", r#""instruction":"PAGE","text":"1""#),
        ("page", ""),
        ("pagebreak", ""),
        ("bookmark", r#""name":"New""#),
        ("tab", r#""pos":2880"#),
        ("section", ""),
        #[cfg(feature = "equation")]
        ("equation", r#""latex":"x""#),
    ]
    .into_iter()
    .map(|(kind, props)| {
        format!(r#""add","parent":"/body/p[2]","type":"{kind}","props":{{{props}}}"#)
    })
    .collect();
    for props in [
        r#""text":"New""#,
        r#""bold":true"#,
        r#""align":"right""#,
        r#""text":"New","align":"right""#,
    ] {
        commands.push(format!(r#""set","path":"/body/p[2]","props":{{{props}}}"#));
    }
    for rest in [
        r#""remove","path":"/body/p[2]""#,
        r#""swap","path":"/body/p[1]","to":"/body/p[2]""#,
        r#""move","path":"/body/p[2]","index":0"#,
        r#""move","path":"/body/p[1]","after":"/body/p[2]""#,
        r#""move","path":"/body/p[1]","before":"/body/p[2]""#,
    ] {
        commands.push(rest.into());
    }
    for command in commands {
        let error = run(&file, &format!(r#"[{{"command":{command}}}]"#)).unwrap_err();
        let code = litchi_ops::Code::UnsupportedCapability;
        assert_eq!(error.code(), code, "{command}");
        assert_eq!(error.item(), Some(0), "{command}");
    }
}

#[test]
fn a_refused_text_is_reported_for_its_own_command() {
    let file = build(&["A", "|", "#", "B", "C"]);
    let texts = [("3", "One"), ("2", "Two"), ("4", "Three")].map(|(at, text)| {
        format!(r#"{{"command":"set","path":"/body/p[{at}]","props":{{"text":"{text}"}}}}"#)
    });
    let json = format!("[{}]", texts.join(","));
    assert_eq!(run(&file, &json).unwrap_err().item(), Some(1));
    let commands = from_bytes(json.as_bytes(), &SourceLimits::default()).unwrap();
    let result = file.batch(&commands, BatchMode::BestEffort).unwrap();
    assert!(matches!(&result.value()[1], ItemResult::Failed(e) if e.item() == Some(1)));
    assert_eq!(
        names(&order(result.file())),
        ["A", "|", "#", "One", "Three"]
    );
}

#[test]
fn a_text_that_holds_a_note_is_refused_for_its_own_command() {
    let file = build(&["A", "|", "B", "C", "D"]);
    let note =
        r#"[{"command":"add","parent":"/body/p[4]","type":"footnote","props":{"text":"N"}}]"#;
    let file = run(&file, note).unwrap();
    for (texts, refused) in [
        (["2", "4", "3"], 1),
        (["4", "3", "2"], 0),
        (["3", "2", "4"], 2),
    ] {
        let commands = texts.map(|at| {
            format!(r#"{{"command":"set","path":"/body/p[{at}]","props":{{"text":"New"}}}}"#)
        });
        let single = format!("[{}]", commands[refused]);
        assert_eq!(run(&file, &single).unwrap_err().item(), Some(0));
        let json = format!("[{}]", commands.join(","));
        assert_eq!(run(&file, &json).unwrap_err().item(), Some(refused));
    }
}
