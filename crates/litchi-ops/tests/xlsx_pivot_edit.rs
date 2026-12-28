//! Removing and changing worksheet pivots through the public edit and batch
//! routes.
#![cfg(feature = "xlsx")]

use litchi_core::FileFormat;
use litchi_ops::{BatchMode, Code, File, ItemResult, Key, batch, props};

#[path = "xlsx_pivot_edit/dump.rs"]
mod dump;
#[path = "xlsx_pivot_edit/layout.rs"]
mod layout;
#[path = "xlsx_pivot_edit/markup.rs"]
mod markup;
#[path = "xlsx_pivot_edit/options.rs"]
mod options;
#[path = "xlsx_pivot_edit/remove.rs"]
mod remove;
#[path = "xlsx_pivot_edit/set.rs"]
mod set;
#[path = "xlsx_pivot_edit/slicers.rs"]
mod slicers;
#[path = "xlsx_pivot_edit/values.rs"]
mod values;

const PIVOT: &str = r#"{"command":"add","parent":"/Report","type":"pivottable","props":{"source":"Sheet1!A1:E6","rows":"Region","cols":"Year","filters":"Channel","values":"Price","position":"B2"}}"#;
const PATH: &str = "/Report/pivottable[1]";

/// Set properties of the first report.
fn set(file: &File, props: &str) -> File {
    run(
        file,
        &format!(r#"[{{"command":"set","path":"{PATH}","props":{{{props}}}}}]"#),
    )
}

/// The cell references of a range, row by row.
fn area(range: &str) -> Vec<Vec<String>> {
    let (first, last) = range.split_once(':').unwrap();
    let [first, last] = [first, last].map(|at| litchi_sheet::Cell::from_a1(at).unwrap());
    (first.row().get()..=last.row().get())
        .map(|row| {
            (first.column().get()..=last.column().get())
                .map(|column| litchi_sheet::Cell::at(row, column).unwrap().to_string())
                .collect()
        })
        .collect()
}

/// The displayed cells of a range, row by row.
fn cells(file: &File, range: &str) -> Vec<Vec<String>> {
    let text = |at: &String| prop(file, &format!("/Report/{at}"), "display").unwrap_or_default();
    area(range)
        .iter()
        .map(|row| row.iter().map(text).collect())
        .collect()
}

/// Apply commands in the notation of the command line.
fn run(file: &File, commands: &str) -> File {
    let items = batch::from_bytes(commands.as_bytes(), &batch::SourceLimits::default()).unwrap();
    file.batch(&items, BatchMode::Atomic).unwrap().into_file()
}

/// Sales by region, year and channel on Sheet1, and an empty sheet Report.
fn sales() -> File {
    let mut commands =
        String::from(r#"[{"command":"add","parent":"/","type":"sheet","props":{"name":"Report"}}"#);
    for (row, cells) in [
        [
            "\"Region\"",
            "\"Year\"",
            "\"Channel\"",
            "\"Price\"",
            "\"Units\"",
        ],
        ["\"West\"", "2020", "\"Retail\"", "10", "1"],
        ["\"East\"", "2021", "\"Online\"", "40", "2"],
        ["\"West\"", "2021", "\"Online\"", "20", "4"],
        ["\"North\"", "2020", "\"Retail\"", "5", "1"],
        ["\"East\"", "2020", "\"Retail\"", "25", "3"],
    ]
    .iter()
    .enumerate()
    {
        for (column, value) in ["A", "B", "C", "D", "E"].iter().zip(cells) {
            commands.push_str(&format!(
                r#",{{"command":"set","path":"/Sheet1/{column}{}","props":{{"value":{value}}}}}"#,
                row + 1
            ));
        }
    }
    commands.push(']');
    run(&litchi_ops::create(FileFormat::Xlsx).unwrap(), &commands)
}

fn prop(file: &File, path: &str, key: &str) -> Option<String> {
    file.get(path)
        .ok()?
        .view()
        .format()
        .ok()?
        .find(|p| p.key() == key)
        .map(|p| p.value().to_string())
}

fn parts(file: &File, text: &str) -> Vec<String> {
    let bytes = file.to_bytes().unwrap();
    let package = litchi_opc::OpcPackage::from_bytes(&bytes, Default::default()).unwrap();
    let mut names: Vec<_> = package
        .iter_parts()
        .map(|part| part.partname().to_string())
        .filter(|name| name.contains(text))
        .collect();
    names.sort();
    names
}

fn part(file: &File, name: &str) -> String {
    let bytes = file.to_bytes().unwrap();
    let package = litchi_opc::OpcPackage::from_bytes(&bytes, Default::default()).unwrap();
    let name = litchi_opc::PackURI::new(name).unwrap();
    String::from_utf8(package.get_part(&name).unwrap().blob().to_vec()).unwrap()
}

fn fixture(path: &str) -> File {
    let path = format!("{}/../../test-data/{path}", env!("CARGO_MANIFEST_DIR"));
    litchi_ops::open_bytes(std::fs::read(path).unwrap()).unwrap()
}
