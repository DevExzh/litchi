//! A sort in a command list follows the discarded value of the original cell.

use super::{BatchMode, File, ItemResult, read, sheet};
use litchi_ops::batch;
use serde_json::{Value, json};

fn prices() -> File {
    let mut xml = String::new();
    for (i, (item, b, c)) in [
        ("p", 5, 2),
        ("q", 9, 3),
        ("r", 1, 4),
        ("s", 7, 5),
        ("t", 3, 6),
        ("u", 8, 7),
    ]
    .into_iter()
    .enumerate()
    {
        let n = i + 2;
        xml.push_str(&format!(r#"<row r="{n}"><c r="A{n}" t="str"><v>{item}</v></c><c r="B{n}"><v>{b}</v></c><c r="C{n}"><v>{c}</v></c><c r="D{n}"><f>B{n}*C{n}</f><v>{}</v></c></row>"#,b*c));
    }
    sheet(&xml, "")
}

fn sort(range: &str, key: &str) -> Value {
    json!({"command":"set","path":range,"props":{"sort":key}})
}
fn run(commands: Vec<Value>, first: usize, want: &str) {
    let file = prices();
    let script = serde_json::to_vec(&commands).unwrap();
    let mut previous = None;
    for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
        let items = batch::from_bytes(&script, &Default::default()).unwrap();
        let commit = file
            .batch(items, mode)
            .unwrap_or_else(|e| panic!("{commands:?} {e}"));
        for item in commit.value() {
            assert!(matches!(item, ItemResult::Applied(_)), "{item:?}");
        }
        let ItemResult::Applied(last) = commit.value().last().unwrap() else {
            unreachable!()
        };
        assert_eq!(last.warnings.len(), 1, "{commands:?}");
        let after = commit.file();
        let order: String = (first..first + want.len())
            .map(|row| read(after, &format!("/sheet[1]/A{row}"), "value").unwrap())
            .collect();
        assert_eq!(order, want, "{commands:?}");
        let bytes = after.to_bytes().unwrap();
        if let Some(old) = previous.replace(bytes) {
            assert_eq!(old, after.to_bytes().unwrap());
        }
        let undo = commit.patch().inverse().apply(after).unwrap();
        assert_eq!(undo.to_bytes().unwrap(), file.to_bytes().unwrap());
    }
}

#[test]
fn single_changed_key_survives_grid_edits_and_rename() {
    for (edit, area, key, first, want) in [
        (
            json!({"command":"remove","path":"/Sheet1/row[2]"}),
            "/Sheet1/A2:D6",
            "D asc",
            2,
            "rtqsu",
        ),
        (
            json!({"command":"add","parent":"/Sheet1","type":"row","index":1}),
            "/Sheet1/A3:D8",
            "D asc",
            3,
            "rptqsu",
        ),
        (
            json!({"command":"add","parent":"/Sheet1","type":"col","index":1}),
            "/Sheet1/A2:E7",
            "E asc",
            2,
            "rptqsu",
        ),
        (
            json!({"command":"set","path":"/Sheet1","props":{"name":"Prices"}}),
            "/Prices/A2:D7",
            "D asc",
            2,
            "rptqsu",
        ),
        (
            json!({"command":"remove","path":"/Sheet1/A2:D2","props":{"shift":"up"}}),
            "/Sheet1/A2:D6",
            "D asc",
            2,
            "rtqsu",
        ),
    ] {
        run(
            vec![
                json!({"command":"set","path":"/Sheet1/B3","props":{"value":10}}),
                edit,
                sort(area, key),
            ],
            first,
            want,
        );
    }
}

#[test]
fn every_sort_moves_the_saved_values_in_its_own_rectangle() {
    let all = "/Sheet1/A2:D7";
    for sorts in [
        vec![sort(all, "A desc"), sort(all, "B asc")],
        vec![sort(all, "D desc"), sort(all, "B asc"), sort(all, "C desc")],
        vec![sort(all, "A desc"), sort("/Sheet1/A2:D4", "A asc")],
    ] {
        let mut items = changes();
        items.extend(sorts);
        items.push(sort(all, "D asc"));
        run(items, 2, "rptqsu");
    }
}

#[test]
fn replacing_a_formula_even_with_the_old_expression_discards_its_key() {
    let file = prices();
    let script = json!([
        {"command":"set","path":"/Sheet1/B3","props":{"value":10}},
        {"command":"set","path":"/Sheet1/D3","props":{"formula":"B3+C3"}},
        {"command":"set","path":"/Sheet1/D3","props":{"formula":"B3*C3"}},
        sort("/Sheet1/A2:D7","D asc")
    ])
    .to_string();
    for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
        let result = file.batch(
            batch::from_bytes(script.as_bytes(), &Default::default()).unwrap(),
            mode,
        );
        if mode == BatchMode::Atomic {
            assert!(result.is_err());
        } else {
            assert!(matches!(
                result.unwrap().value().last(),
                Some(ItemResult::Failed(_))
            ));
        }
    }
}

fn changes() -> Vec<Value> {
    [5.5, 9.5, 1.5, 7.5, 3.5, 8.5]
        .into_iter()
        .enumerate()
        .map(
            |(i, b)| json!({"command":"set","path":format!("/Sheet1/B{}",i+2),"props":{"value":b}}),
        )
        .collect()
}

#[test]
fn moving_all_discarded_keys_keeps_the_original_order() {
    for (edit, range, first, want) in [
        (
            json!({"command":"remove","path":"/Sheet1/row[2]"}),
            "/Sheet1/A2:D6",
            2,
            "rtqsu",
        ),
        (
            json!({"command":"add","parent":"/Sheet1","type":"row","index":1}),
            "/Sheet1/A3:D8",
            3,
            "rptqsu",
        ),
    ] {
        let mut items = changes();
        items.extend([edit, sort(range, "D asc")]);
        run(items, first, want);
    }
}

#[test]
fn a_saved_key_does_not_escape_the_batch() {
    let f = prices();
    let input = br#"[{"command":"set","path":"/Sheet1/B3","props":{"value":10}}]"#;
    let change = f
        .batch(
            batch::from_bytes(input, &Default::default()).unwrap(),
            BatchMode::Atomic,
        )
        .unwrap();
    let path = "/Sheet1/A2:D7";
    assert!(change.file().apply(super::set(path, "D asc")).is_err());
    assert!(
        change
            .file()
            .batch([super::set(path, "D asc")], BatchMode::Atomic)
            .is_err()
    );
}

#[test]
fn grouped_formats_and_widths_keep_the_saved_sort_keys() {
    let mut commands = changes();
    for column in ["A", "B", "C"] {
        commands.push(
            json!({"command":"set","path":format!("/Sheet1/{column}2"),"props":{"font.bold":true}}),
        );
    }
    for column in ["A", "B", "C"] {
        commands.push(
            json!({"command":"set","path":format!("/Sheet1/col[{column}]"),"props":{"width":15}}),
        );
    }
    commands.push(sort("/Sheet1/A2:D7", "D asc"));
    run(commands, 2, "rptqsu");
}

#[test]
fn grouped_hidden_rows_and_columns_match_separate_edits() {
    let original = sheet(
        r#"<row r="1"><c r="A1"><v>1</v></c><c r="B1"><f>SUBTOTAL(109,A1:A2)</f><v>3</v></c><c r="C1"><f>SUM(A1:A2)</f><v>3</v></c></row><row r="2"><c r="A2"><v>2</v></c></row>"#,
        "",
    );
    for (targets, keep) in [(["row[2]", "row[3]"], false), (["col[A]", "col[B]"], true)] {
        let commands = targets.map(|target| {
            let path = format!("/Sheet1/{target}");
            json!({"command":"set","path":path,"props":{"hidden":true}})
        });
        let script = serde_json::to_vec(&commands).unwrap();
        let items = batch::from_bytes(&script, &Default::default()).unwrap();
        let mut separate = original.clone();
        for item in &items {
            separate = separate.apply(item.clone()).unwrap().file().clone();
        }
        assert_eq!(read(&separate, "/Sheet1/B1", "cachedValue").is_some(), keep);
        assert!(read(&separate, "/Sheet1/C1", "cachedValue").is_some());
        for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
            let commit = original.batch(items.clone(), mode).unwrap();
            assert_eq!(
                commit.file().to_bytes().unwrap(),
                separate.to_bytes().unwrap()
            );
            let restored = commit.patch().inverse().apply(commit.file()).unwrap();
            assert_eq!(restored.to_bytes().unwrap(), original.to_bytes().unwrap());
        }
    }
}
