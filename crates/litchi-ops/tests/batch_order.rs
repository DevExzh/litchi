//! A batch gives the result of its commands one by one, in any order.
//!
//! Consecutive commands of one kind share a native edit. A command of another
//! kind must publish that edit first and be planned on its result.
#![cfg(all(
    feature = "doc",
    feature = "docx",
    feature = "ods",
    feature = "ppt",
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
        "sheet",
        "chart",
        "series",
        "shape",
        "connector",
        "picture",
        "comment",
        "p",
        "r",
        "header",
        "footer",
        "footnote",
        "endnote",
        "field",
        "hyperlink",
        "toc",
        "break",
        "bookmark",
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

#[test]
fn doc_commands_do_not_drop_the_ones_before() {
    let seed = seeded(
        FileFormat::Doc,
        r#"[
        {"command":"add","parent":"/styles","type":"style","props":{"id":"Heading1","name":"heading 1","type":"paragraph"}},
        {"command":"add","parent":"/body","type":"p","props":{"text":"a","style":"Heading1"}},
        {"command":"add","parent":"/body","type":"p","props":{"text":"b"}},
        {"command":"add","parent":"/body","type":"p","props":{"text":"c"}},
        {"command":"add","parent":"/","type":"header","props":{"text":"head"}},
        {"command":"add","parent":"/body/p[3]","type":"footnote","props":{"text":"note"}},
        {"command":"add","parent":"/body/p[4]","type":"field","props":{"fieldType":"page"}},
        {"command":"add","parent":"/body/p[2]","type":"break","props":{}}]"#,
    );
    check(
        seed,
        r##"[
        {"command":"set","path":"/body/p[2]/break[1]","props":{"breakType":"line"}},
        {"command":"add","parent":"/","type":"footer","props":{"text":"foot","field":"page"}},
        {"command":"set","path":"/header[1]","props":{"text":"other","align":"center"}},
        {"command":"remove","path":"/header[1]"},
        {"command":"add","parent":"/header[1]","type":"p","props":{"text":"more"}},
        {"command":"add","parent":"/body/p[2]","type":"field","props":{"fieldType":"numpages","text":"5"}},
        {"command":"set","path":"/field[1]","props":{"instruction":"SECTION"}},
        {"command":"remove","path":"/field[1]"},
        {"command":"add","parent":"/body/p[2]","type":"hyperlink","props":{"url":"https://example.com/","text":"link"}},
        {"command":"add","parent":"/body","type":"toc","props":{},"index":0},
        {"command":"add","parent":"/body/p[2]","type":"break","props":{}},
        {"command":"add","parent":"/body/p[2]","type":"footnote","props":{"text":"first"}},
        {"command":"set","path":"/footnote[1]","props":{"text":"changed"}},
        {"command":"remove","path":"/footnote[1]"},
        {"command":"add","parent":"/body","type":"p","props":{"text":"new"}},
        {"command":"set","path":"/body/p[2]","props":{"align":"center"}},
        {"command":"set","path":"/body/p[2]/r[1]","props":{"bold":"true"}},
        {"command":"set","path":"/body/p[1]","props":{"text":"other"}},
        {"command":"remove","path":"/body/p[1]"},
        {"command":"add","parent":"/body/p[2]","type":"bookmark","props":{"name":"mark"}},
        {"command":"set","path":"/section[1]","props":{"marginTop":"3cm"}},
        {"command":"set","path":"/styles/Normal","props":{"size":"14pt"}},
        {"command":"set","path":"/","props":{"title":"T"}},
        {"command":"set","path":"/body/p[3]","props":{"listStyle":"bullet"}}]"##,
    );
}

/// Additions of slides share a native edit, and so do additions of shapes and
/// connectors, which can join shapes of the same edit.
#[test]
fn ppt_commands_do_not_drop_the_ones_before() {
    let seed = seeded(
        FileFormat::Ppt,
        r#"[
        {"command":"add","parent":"/","type":"slide"},
        {"command":"add","parent":"/","type":"slide"},
        {"command":"add","parent":"/slide[1]","type":"shape","props":{"text":"a","width":"2cm","height":"1cm"}},
        {"command":"add","parent":"/slide[1]","type":"shape","props":{"text":"b","x":"5cm","width":"2cm","height":"1cm"}},
        {"command":"add","parent":"/slide[2]","type":"shape","props":{"text":"c","width":"2cm","height":"1cm"}},
        {"command":"add","parent":"/slide[2]","type":"shape","props":{"text":"d","y":"5cm","width":"2cm","height":"1cm"}}]"#,
    );
    check(
        seed,
        r#"[
        {"command":"add","parent":"/","type":"slide","props":{"title":"T"}},
        {"command":"add","parent":"/slide[1]","type":"shape","props":{"text":"new","x":"9cm","width":"2cm","height":"1cm"}},
        {"command":"add","parent":"/slide[1]","type":"textbox","props":{"text":"back","y":"9cm","width":"2cm","height":"1cm","zorder":"1"}},
        {"command":"add","parent":"/slide[2]","type":"shape","props":{"font":"Arial","text":"e","width":"3cm","height":"1cm"}},
        {"command":"add","parent":"/slide[1]","type":"connector","props":{"from":"/slide[1]/shape[1]","to":"/slide[1]/shape[2]"}},
        {"command":"add","parent":"/slide[1]","type":"connector","props":{"from":"/slide[1]/shape[2]","to":"/slide[1]/shape[last()]","shape":"elbow","rotation":"90"}},
        {"command":"add","parent":"/slide[2]","type":"connector","props":{"from":"/slide[2]/shape[2]","to":"/slide[2]/shape[3]","zorder":"1"}},
        {"command":"add","parent":"/slide[2]","type":"connector","props":{"from":"2","to":"1"}},
        {"command":"set","path":"/slide[1]/shape[2]","props":{"x":"7cm"}},
        {"command":"set","path":"/slide[1]/connector[1]","props":{"color":"FF0000"}},
        {"command":"remove","path":"/slide[1]/shape[1]"},
        {"command":"remove","path":"/slide[1]/connector[1]"},
        {"command":"move","path":"/slide[1]","index":1}]"#,
    );
}

/// One native edit takes 64 removals. The next one is planned on the document
/// that these leave, so that every command removes the picture it names.
#[test]
fn rtf_picture_removals_go_on_after_a_full_edit() {
    let paragraph = r"\pard x{\pict\pngblip\picwgoal1440\pichgoal1440 00}\par ";
    let input = format!(r"{{\rtf1\ansi {}}}", paragraph.repeat(150));
    let file = open_bytes(input.into_bytes()).unwrap();
    let removals: Vec<_> = (1..=140)
        .flat_map(|n| {
            items(&format!(
                r#"[{{"command":"remove","path":"/body/p[{n}]/picture[1]"}}]"#
            ))
        })
        .collect();
    let done = file.batch(removals, BatchMode::Atomic).unwrap().into_file();
    let left: Vec<_> = done
        .query("picture")
        .unwrap()
        .map(|node| node.unwrap().path().to_string())
        .collect();
    let named: Vec<_> = (141..=150)
        .map(|n| format!("/body/p[{n}]/picture[1]"))
        .collect();
    assert_eq!(left, named);
}
