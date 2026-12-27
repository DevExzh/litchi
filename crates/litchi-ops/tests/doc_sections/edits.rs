//! Edits of paragraphs beside section breaks change what their path names,
//! and leave the neighbours alone.
use super::*;

/// The file after `json`, which undo takes back exactly.
pub(super) fn run(file: &File, json: &str) -> litchi_ops::Result<File> {
    let commands = from_bytes(json.as_bytes(), &SourceLimits::default()).unwrap();
    let result = file.batch(&commands, BatchMode::Atomic)?;
    let undone = result.patch().inverse().apply(result.file()).unwrap();
    assert!(
        undone.to_bytes().unwrap() == file.to_bytes().unwrap(),
        "{json}"
    );
    Ok(open_bytes(result.file().to_bytes().unwrap()).unwrap())
}

fn texts(file: &File) -> Vec<String> {
    file.query("body > p")
        .unwrap()
        .map(|p| p.unwrap().view().text().unwrap().unwrap().into_owned())
        .collect()
}

/// Each paragraph with the bold and italic state of its last text and its
/// alignment.
pub(super) fn looks(file: &File) -> Vec<[String; 4]> {
    file.query("body > p")
        .unwrap()
        .map(|node| {
            let node = node.unwrap();
            let view = node.view();
            let align = view.format().unwrap().find(|p| p.key() == "align");
            let mut look = [
                view.text().unwrap().unwrap().into_owned(),
                String::new(),
                String::new(),
                align.map(|p| p.to_string()).unwrap_or_default(),
            ];
            // The last run with text, not the mark of a note.
            let runs = view.children().map(Result::unwrap);
            let shown = |run: &litchi_ops::node::Node<'_>| {
                let text = run.view().text().unwrap().unwrap_or_default();
                text.contains(char::is_alphanumeric)
            };
            if let Some(run) = runs.filter(shown).last() {
                for (at, key) in [(1, "bold"), (2, "italic")] {
                    let own = run.view().format().unwrap().find(|p| p.key() == key);
                    look[at] = own.map(|p| p.to_string()).unwrap_or_default();
                }
            }
            look
        })
        .collect()
}

/// Three sections of one paragraph each, with two, three and one columns.
fn three() -> File {
    let file = create(FileFormat::Doc).unwrap();
    run(
        &file,
        r#"[{"command":"set","path":"/body/p[1]","props":{"text":"Alpha"}},
            {"command":"add","parent":"/body","type":"section","props":{"columns":2}},
            {"command":"add","parent":"/body","type":"p","props":{"text":"Bravo"}},
            {"command":"add","parent":"/body","type":"section","props":{"columns":3}},
            {"command":"add","parent":"/body","type":"p","props":{"text":"Charlie"}}]"#,
    )
    .unwrap()
}

#[test]
fn a_break_before_a_table_does_not_shift_the_edits_behind_it() {
    let file = open_bytes(
        include_bytes!("../../../../test-data/microsoft-office/word/word-tables-layout.doc")
            .to_vec(),
    )
    .unwrap();
    let file = run(
        &file,
        r#"[{"command":"move","path":"/section[1]","after":"/body/p[3]"}]"#,
    )
    .unwrap();
    let before = looks(&file);
    let at = before
        .iter()
        .position(|p| p[0].contains("AFTER_TABLE_MARKER"))
        .unwrap();
    // The break counts as a paragraph that cannot be edited.
    assert_eq!(at, 5);
    let set = r#"[{"command":"set","path":"/body/p[4]","props":{"text":"No"}}]"#;
    let error = run(&file, set).unwrap_err();
    assert_eq!(error.code(), litchi_ops::Code::UnsupportedCapability);
    let path = format!("/body/p[{}]", at + 1);
    let next = format!("/body/p[{}]", at + 2);
    let command = |rest: &str| format!(r#"[{{"command":{rest}}}]"#);

    let done = run(&file, &command(&format!(r#""remove","path":"{path}""#))).unwrap();
    let mut expected = before.clone();
    expected.remove(at);
    assert_eq!(looks(&done), expected);

    let sets: [(&str, &[(usize, &str)]); 5] = [
        (r#""italic":true"#, &[(2, "true")]),
        (r#""bold":true,"italic":true"#, &[(1, "true"), (2, "true")]),
        (r#""text":"New","italic":true"#, &[(0, "New"), (2, "true")]),
        (r#""text":"New""#, &[(0, "New")]),
        (r#""align":"right""#, &[(3, "right")]),
    ];
    for (props, change) in sets {
        let set = command(&format!(r#""set","path":"{path}","props":{{{props}}}"#));
        let mut expected = before.clone();
        for &(field, value) in change {
            expected[at][field] = value.into();
        }
        assert_eq!(looks(&run(&file, &set).unwrap()), expected, "{props}");
    }
    let mut expected = before.clone();
    expected[at][0] = "Run".into();
    let set = format!(r#""set","path":"{path}/r[1]","props":{{"text":"Run"}}"#);
    assert_eq!(looks(&run(&file, &command(&set)).unwrap()), expected);

    let mut expected = before.clone();
    expected[at][0] = expected[at][0].replace("AFTER_TABLE", "Behind");
    let find = r#""set","path":"/body","props":{"find":"AFTER_TABLE","replace":"Behind"}"#;
    assert_eq!(looks(&run(&file, &command(find)).unwrap()), expected);

    let mut expected = before.clone();
    expected.swap(at, at + 1);
    let swap = format!(r#""swap","path":"{path}","to":"{next}""#);
    assert_eq!(looks(&run(&file, &command(&swap)).unwrap()), expected);

    let mut expected = texts(&file);
    let moved = expected.remove(at);
    expected.insert(0, moved);
    let done = run(
        &file,
        &command(&format!(r#""move","path":"{path}","index":0"#)),
    )
    .unwrap();
    assert_eq!(texts(&done), expected);

    // Links, bookmarks, tabs, notes, fields and runs go to the same place.
    for (kind, props) in [
        (
            "hyperlink",
            r#""url":"https://example.com/","text":"Added""#,
        ),
        ("run", r#""text":"Added""#),
        ("field", r#""instruction":"PAGE","text":"Added""#),
        ("footnote", r#""text":"Added""#),
        ("bookmark", r#""name":"Added""#),
        ("tab", r#""pos":2880"#),
    ] {
        let add = format!(r#""add","parent":"{path}","type":"{kind}","props":{{{props}}}"#);
        let done = run(&file, &command(&add)).unwrap_or_else(|e| panic!("{kind}: {e}"));
        let after = texts(&done);
        let mut same = texts(&file);
        assert!(after[at].starts_with(&same[at]), "{kind} {after:?}");
        same[at].clone_from(&after[at]);
        assert_eq!(after, same, "{kind}");
        if kind == "tab" {
            assert_eq!(
                paths(&done, "body > p > tab").len(),
                paths(&file, "body > p > tab").len() + 1
            );
            assert!(
                done.find(format!("{path}/tab[1]").as_str())
                    .unwrap()
                    .is_some()
            );
        }
    }

    // Both ways of appending count the break.
    let last = |file: &File| texts(file).pop().unwrap();
    let plain = r#"[{"command":"add","parent":"/body","type":"section"},
        {"command":"add","parent":"/body","type":"p","props":{"text":"One"}},
        {"command":"add","parent":"/body","type":"p","props":{"text":"Two"}}]"#;
    let done = run(&file, plain).unwrap();
    assert_eq!(last(&done), "Two");
    assert!(texts(&done).contains(&"\nOne".to_owned()));
}

#[test]
fn swapped_paragraphs_leave_the_breaks_of_their_sections() {
    let file = three();
    for (left, right, expected) in [
        (1, 2, ["Bravo", "\nAlpha", "\nCharlie"]),
        (2, 1, ["Bravo", "\nAlpha", "\nCharlie"]),
        (1, 3, ["Charlie", "\nBravo", "\nAlpha"]),
        (2, 3, ["Alpha", "\nCharlie", "\nBravo"]),
        (2, 2, ["Alpha", "\nBravo", "\nCharlie"]),
    ] {
        let swap =
            format!(r#"[{{"command":"swap","path":"/body/p[{left}]","to":"/body/p[{right}]"}}]"#);
        let done = run(&file, &swap).unwrap();
        assert_eq!(texts(&done), expected, "{left} {right}");
        let columns: Vec<_> = (1..=3)
            .map(|n| prop(&done, &format!("/section[{n}]"), "columns").unwrap())
            .collect();
        assert_eq!(columns, ["2", "3", "1"]);
    }
}

#[test]
fn text_behind_a_break_is_searched_and_merged() {
    let file = three();
    for path in ["/", "/body", "/body/p[2]", "/body/p[2]/r[last()]"] {
        let set = format!(
            r#"[{{"command":"set","path":"{path}","props":{{"find":"Bravo","replace":"Changed"}}}}]"#
        );
        let done = run(&file, &set).unwrap();
        assert_eq!(texts(&done), ["Alpha", "\nChanged", "\nCharlie"], "{path}");
    }
    let split = run(
        &three(),
        r#"[{"command":"set","path":"/body/p[2]","props":{"text":"{{name}} and {{name}}","bold":true}}]"#,
    )
    .unwrap();
    let record: litchi_ops::merge::Record =
        [(litchi_ops::merge::FieldName::wire("name"), "Updated")]
            .into_iter()
            .collect();
    let merged = split
        .merge(&record, &litchi_ops::merge::Options::new())
        .unwrap();
    assert_eq!(
        texts(merged.file()),
        ["Alpha", "\nUpdated and Updated", "\nCharlie"]
    );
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
        commands.push(format!(
            r#"{{"command":"add","parent":"/body","type":"section","props":{{"columns":{}}}}}"#,
            i % 2 + 1
        ));
        commands.push(format!(
            r#"{{"command":"add","parent":"/body","type":"p","props":{{"text":"Word {i}"}}}}"#
        ));
    }
    for _ in 0..40 {
        commands.push(format!(
            r#"{{"command":"add","parent":"/body","type":"p","props":{{"text":"{}"}}}}"#,
            "a".repeat(25_000)
        ));
    }
    let file = create(FileFormat::Doc).unwrap();
    let file = run(&file, &format!("[{}]", commands.join(","))).unwrap();
    let dump = file.dump().unwrap();
    assert!(
        dump.warnings()
            .iter()
            .any(|w| w.message().contains("section settings")),
        "{:?}",
        dump.warnings()
    );
    let copy = create(FileFormat::Doc)
        .unwrap()
        .batch(dump.items(), BatchMode::Atomic)
        .unwrap();
    let copy = copy.file();
    let plain = |file: &File| -> Vec<String> {
        let texts = texts(file).into_iter();
        texts.map(|t| t.trim_start().to_owned()).collect()
    };
    assert_eq!(plain(copy), plain(&file));
    assert_eq!(texts(copy)[1], "Word 0");
    for kind in ["header", "footnote"] {
        assert_eq!(copy.query(kind).unwrap().count(), 1, "{kind}");
    }
}
