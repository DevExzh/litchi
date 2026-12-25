//! Removing and changing worksheet pivots through the public edit and batch
//! routes.
#![cfg(feature = "xlsx")]

use litchi_core::FileFormat;
use litchi_ops::{BatchMode, Code, File, ItemResult, Key, batch, props};

#[path = "xlsx_pivot_edit/markup.rs"]
mod markup;
#[path = "xlsx_pivot_edit/remove.rs"]
mod remove;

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
