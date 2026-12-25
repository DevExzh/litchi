//! A batch gives the result of its commands one by one, in any order.
//!
//! Consecutive commands of one kind share a native edit. A command of another
//! kind must publish that edit first and be planned on its result.
#![cfg(all(
    feature = "docx",
    feature = "ods",
    feature = "rtf",
    feature = "xlsb",
    feature = "xlsx"
))]

use litchi_core::FileFormat;
use litchi_ops::batch::{SourceLimits, from_bytes};
use litchi_ops::{BatchItem, BatchMode, File, create, open_bytes};

const PNG: &str = "data:image/png;base64,iVBORw0KGgoAAAANSUhEUgAAAAQAAAACCAYAAAB/qH1jAAAAEklEQVR4nGP4z8DwHxkzoAsAAA8hD/EEN8afAAAAAElFTkSuQmCC";

fn items(json: &str) -> Vec<BatchItem<'static>> {
    let json = json.replace("PNG", PNG);
    let items = from_bytes(json.as_bytes(), &SourceLimits::default()).unwrap();
    items.into_iter().map(BatchItem::into_owned).collect()
}

fn reopen(file: &File) -> File {
    open_bytes(file.to_bytes().unwrap()).unwrap()
}

/// What a reader sees: every element with its properties, and the dump.
fn content(file: &File) -> String {
    let mut text = serde_json::to_string(file.dump().unwrap().items()).unwrap();
    for kind in [
        "sheet", "chart", "series", "shape", "picture", "comment", "p",
    ] {
        // Not every format has every kind.
        let Ok(nodes) = file.query(kind) else {
            continue;
        };
        for node in nodes {
            let node = node.unwrap();
            let format: Vec<_> = node.view().format().unwrap().collect();
            text.push_str(&format!(
                "\n{} {:?} {format:?}",
                node.path(),
                node.view().text()
            ));
        }
    }
    text
}

/// Run every pair of commands, and every pair followed by its first command.
fn check(seed: File, commands: &str) {
    let commands = items(commands);
    let one = |file: &File, item: &BatchItem<'static>| {
        let done = file.batch([item.clone()], BatchMode::Atomic).ok()?;
        Some(reopen(&done.into_file()))
    };
    let mut compared = 0;
    for first in &commands {
        let Some(after_first) = one(&seed, first) else {
            continue;
        };
        for second in &commands {
            let Some(two) = one(&after_first, second) else {
                continue;
            };
            let mut orders = vec![(vec![first.clone(), second.clone()], two)];
            if let Some(three) = one(&orders[0].1, first) {
                orders.push((vec![first.clone(), second.clone(), first.clone()], three));
            }
            for (order, expected) in orders {
                for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
                    let done = seed.batch(order.clone(), mode).unwrap();
                    let actual = reopen(&done.into_file());
                    assert_eq!(content(&actual), content(&expected), "{mode:?} {order:?}");
                    compared += 1;
                }
            }
        }
    }
    assert!(compared > commands.len() * commands.len(), "{compared}");
}

fn seeded(format: FileFormat, commands: &str) -> File {
    let done = create(format)
        .unwrap()
        .batch(items(commands), BatchMode::Atomic)
        .unwrap();
    reopen(&done.into_file())
}

fn workbook(format: FileFormat) {
    let seed = seeded(
        format,
        r#"[
        {"command":"add","parent":"/","type":"sheet","props":{"name":"Two"}},
        {"command":"set","path":"/Sheet1/A1","props":{"value":"1"}},
        {"command":"set","path":"/Sheet1/A2","props":{"value":"2"}}]"#,
    );
    check(
        seed,
        r#"[
        {"command":"add","parent":"/Sheet1","type":"chart","props":{"data":"S:1,2"}},
        {"command":"add","parent":"/Two","type":"chart","props":{"data":"T:3,4"}},
        {"command":"set","path":"/Sheet1/B2","props":{"value":"7"}},
        {"command":"set","path":"/Two/B2","props":{"formula":"=1+1"}},
        {"command":"remove","path":"/Sheet1/A1"},
        {"command":"set","path":"/Two","props":{"hidden":"true"}},
        {"command":"set","path":"/Two","props":{"name":"Three"}},
        {"command":"set","path":"/Sheet1/chart[1]","props":{"title":"T"}},
        {"command":"remove","path":"/Sheet1/chart[1]"},
        {"command":"add","parent":"/Sheet1","type":"shape","props":{"text":"s"}},
        {"command":"set","path":"/Sheet1/col[A]","props":{"width":"20"}}]"#,
    );
}

#[test]
fn xlsb_commands_do_not_drop_the_ones_before() {
    workbook(FileFormat::Xlsb);
}

#[test]
fn xlsx_commands_do_not_drop_the_ones_before() {
    workbook(FileFormat::Xlsx);
}

#[test]
fn ods_commands_do_not_drop_the_ones_before() {
    workbook(FileFormat::Ods);
}

const TEXT: &str = r#"[
    {"command":"add","parent":"/body","type":"p","props":{"text":"a"}},
    {"command":"add","parent":"/body","type":"p","props":{"text":"b"}},
    {"command":"add","parent":"/body","type":"p","props":{"text":"c"}},
    {"command":"add","parent":"/body/p[3]","type":"picture","props":{"src":"PNG","width":"1cm"}}]"#;

const TEXT_COMMANDS: &str = r#"[
    {"command":"add","parent":"/body","type":"p","props":{"text":"new"}},
    {"command":"add","parent":"/body/p[1]","type":"picture","props":{"src":"PNG","width":"2cm"}},
    {"command":"remove","path":"/body/p[3]/picture[1]"},
    {"command":"set","path":"/body/p[2]","props":{"align":"center"}},
    {"command":"set","path":"/body/p[2]","props":{"text":"other"}},
    {"command":"remove","path":"/body/p[2]"},
    {"command":"move","path":"/body/p[1]","index":2},
    {"command":"add","parent":"/body","type":"table","props":{"rows":"1","cols":"1"}}]"#;

#[test]
fn rtf_commands_do_not_drop_the_ones_before() {
    check(seeded(FileFormat::Rtf, TEXT), TEXT_COMMANDS);
}

#[test]
fn docx_commands_do_not_drop_the_ones_before() {
    check(seeded(FileFormat::Docx, TEXT), TEXT_COMMANDS);
}

/// The 65th removal starts a new native edit. It counts the pictures that
/// are left, not the ones of the document the first edit started from.
#[test]
fn rtf_picture_removals_go_on_after_a_full_edit() {
    let pictures: String = (0..70)
        .map(|n| {
            format!(
                r"{{\pict\pngblip\picwgoal{}\pichgoal1440 00}}",
                100 + 20 * n
            )
        })
        .collect();
    let input = format!(r"{{\rtf1\ansi\pard A{pictures}\par}}");
    let file = open_bytes(input.into_bytes()).unwrap();
    let removal = r#"[{"command":"remove","path":"/body/p[1]/picture[1]"}]"#;
    let removals: Vec<_> = (0..67).flat_map(|_| items(removal)).collect();
    let done = file.batch(removals, BatchMode::Atomic).unwrap();
    let widths = |file: &File| -> Vec<String> {
        let pictures = file.query("picture").unwrap();
        let width = |node: litchi_ops::node::Node<'_>| {
            let mut format = node.view().format().unwrap();
            let width = format.find(|prop| prop.key() == "width").unwrap();
            width.value().to_string()
        };
        pictures.map(|node| width(node.unwrap())).collect()
    };
    let left = widths(&done.into_file());
    assert_eq!(left.len(), 3);
    assert_eq!(left, widths(&file)[67..]);
}
