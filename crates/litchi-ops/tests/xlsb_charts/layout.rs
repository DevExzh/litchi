//! Where charts and shapes sit: cell offsets, groups, shared parts, sheets
//! that lose their drawing, and sheet names that need quotes.

use litchi_opc::{OpcPackage, PackURI};

use super::*;

const DRAWING: &str = "/xl/drawings/drawing1.xml";

fn drawing(file: &File) -> String {
    String::from_utf8(parts(file).remove(DRAWING).unwrap()).unwrap()
}

/// The XML of the first chart part, with plain apostrophes.
fn first_chart(file: &File) -> String {
    let (_, text) = drawings(file)
        .into_iter()
        .find(|(path, _)| path.starts_with("/xl/charts/chart"))
        .unwrap();
    text.replace("&apos;", "'")
}

/// The file with its drawing part rewritten.
fn redrawn(file: &File, change: impl Fn(&str) -> String) -> File {
    let mut package =
        OpcPackage::from_bytes(&file.to_bytes().unwrap(), Default::default()).unwrap();
    let text = change(&drawing(file));
    let name = PackURI::new(DRAWING).unwrap();
    package
        .get_part_mut(&name)
        .unwrap()
        .set_blob(text.into_bytes());
    let mut bytes = Vec::new();
    package.write_to(&mut bytes).unwrap();
    open_bytes(bytes).unwrap()
}

/// The offsets of both markers of the first anchor.
fn offsets(file: &File) -> Vec<String> {
    let text = drawing(file);
    let mut found = Vec::new();
    for tag in ["<xdr:colOff>", "<xdr:rowOff>"] {
        found.extend(
            text.split(tag)
                .skip(1)
                .take(2)
                .map(|rest| rest.split('<').next().unwrap().to_owned()),
        );
    }
    found
}

#[test]
fn a_move_by_cells_keeps_the_offsets() {
    for format in [FileFormat::Xlsx, FileFormat::Xlsb] {
        for (kind, list) in [
            ("chart", &[DATA, ("x", "2"), ("y", "3")][..]),
            ("shape", &[("text", "s"), ("anchor", "C4:F9")]),
        ] {
            let plain = run(&book(format), &Add("/Sheet1", kind, list)).unwrap();
            let file = redrawn(&plain, |text| {
                let mut value = 100;
                let mut output = String::new();
                for piece in text.split_inclusive("Off>") {
                    if let Some(rest) = piece.strip_suffix("0</xdr:colOff>") {
                        output.push_str(&format!("{rest}{value}</xdr:colOff>"));
                        value += 1;
                    } else if let Some(rest) = piece.strip_suffix("0</xdr:rowOff>") {
                        output.push_str(&format!("{rest}{value}</xdr:rowOff>"));
                        value += 1;
                    } else {
                        output.push_str(piece);
                    }
                }
                output
            });
            let kept = offsets(&file);
            assert_eq!(kept, ["100", "102", "101", "103"], "{format:?} {kind}");
            let path = format!("/Sheet1/{kind}[1]");
            for key in ["x", "y", "width", "height"] {
                let node = file.get(path.as_str()).unwrap();
                let value = node
                    .view()
                    .format()
                    .unwrap()
                    .find(|prop| prop.key() == key)
                    .unwrap()
                    .value()
                    .to_string();
                let equal = run(&file, &Set(&path, &[(key, &value)])).unwrap();
                assert!(
                    equal.to_bytes().unwrap() == file.to_bytes().unwrap(),
                    "{format:?} {kind} {key}"
                );
                let next = (value.parse::<u32>().unwrap() + 1).to_string();
                let moved = run(&file, &Set(&path, &[(key, &next)])).unwrap();
                assert_ne!(drawing(&moved), drawing(&file), "{format:?} {kind} {key}");
                assert_eq!(offsets(&moved), kept, "{format:?} {kind} {key}");
            }
        }
    }
}

#[test]
fn a_chart_shown_twice_keeps_its_part_until_the_last_frame_goes() {
    for format in [FileFormat::Xlsx, FileFormat::Xlsb] {
        let one = run(&book(format), &Add("/Sheet1", "chart", &[DATA])).unwrap();
        let twice = redrawn(&one, |text| {
            let start = text.find("<xdr:twoCellAnchor").unwrap();
            let end = text.rfind("</xdr:wsDr>").unwrap();
            format!("{}{}{}", &text[..end], &text[start..end], &text[end..])
        });
        assert_eq!(twice.query("chart").unwrap().count(), 2);
        let left = run(&twice, &Remove("/Sheet1/chart[1]")).unwrap();
        assert_eq!(drawings(&left), drawings(&one), "{format:?}");
        let none = run(&left, &Remove("/Sheet1/chart[1]")).unwrap();
        assert!(!parts(&none).keys().any(|name| name.contains("/charts/")));
    }
}

/// Removing an object first leaves an empty drawing. Both paths should
/// remove the drawing and keep the same surviving sheet.
#[test]
fn sheet_removal_collects_both_populated_and_empty_drawings() {
    for (kind, list) in [("chart", &[DATA][..]), ("shape", &[("text", "s")])] {
        let mut file = run(&book(FileFormat::Xlsb), &Add("/Sheet1", kind, list)).unwrap();
        let full = file.clone();
        file = run(&file, &Remove(&format!("/Sheet1/{kind}[1]"))).unwrap();
        assert!(parts(&file).contains_key(DRAWING));
        file = run(&file, &Remove("/Sheet1")).unwrap();
        assert!(!parts(&file).contains_key(DRAWING), "{kind}");
        assert_eq!(file.query("sheet").unwrap().count(), 1);
        let direct = full.edit(|edit| edit.remove("/Sheet1")).unwrap();
        assert!(drawings(direct.file()).is_empty(), "{kind}");
        assert_eq!(direct.file().query("sheet").unwrap().count(), 1);
        let survivor = "/xl/worksheets/sheet2.bin";
        assert_eq!(parts(direct.file())[survivor], parts(&file)[survivor]);
        let undo = direct.patch().inverse().apply(direct.file()).unwrap();
        assert_eq!(undo.to_bytes().unwrap(), full.to_bytes().unwrap());
    }
}

/// `A1` and `R1C1` are plain letters and digits, but a formula reads them as
/// references unless they are quoted.
#[test]
fn ranges_quote_sheet_names_that_read_as_references() {
    for format in [FileFormat::Xlsx, FileFormat::Xlsb] {
        for name in ["A1", "R1C1", "2024", "TRUE"] {
            let named = run(&book(format), &Set("/sheet[1]", &[("name", name)])).unwrap();
            let values = format!("'{name}'!B2:B5");
            for list in [
                &[("dataRange", "A1:B5")][..],
                &[("series1.values", &values)],
                &[("dataRange", "A1:B5"), ("chartType", "funnel")],
            ] {
                let file = run(&named, &Add("/sheet[1]", "chart", list)).unwrap();
                let chart = first_chart(&file);
                let (quoted, bare) = (format!("'{name}'!$B$"), format!(">{name}!"));
                assert!(chart.contains(&quoted), "{format:?} {name} {list:?}");
                assert!(!chart.contains(&bare), "{format:?} {name} {list:?}");
            }
            // A rename quotes the ranges of the charts that are there.
            let list = [("dataRange", "A1:B5")];
            let plain = run(&book(format), &Set("/sheet[1]", &[("name", "Plain")])).unwrap();
            let file = run(&plain, &Add("/sheet[1]", "chart", &list)).unwrap();
            let file = run(&file, &Set("/sheet[1]", &[("name", name)])).unwrap();
            let chart = first_chart(&file);
            assert!(
                chart.contains(&format!("'{name}'!$B$")),
                "{format:?} {name}"
            );
        }
    }
}
