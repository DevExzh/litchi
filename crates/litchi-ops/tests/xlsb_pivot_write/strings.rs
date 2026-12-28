//! The total of the shared strings after changes to reports that Excel saved.
use super::lines::{MODES, run};
use super::*;
use litchi_xlsb::raw::{Limits, Records, kind};

const STRINGS: &str = "/xl/sharedStrings.bin";
/// "Fixture ID: …" is in row 11 of the sheet with the report.
const REMOVE_TEXT: &str = r#"{"command":"remove","path":"/sheet[1]/row[11]"}"#;
const REMOVE_COLUMN: &str = r#"{"command":"remove","path":"/sheet[1]/col[A]"}"#;
const REMOVE: &str = r#"{"command":"remove","path":"/sheet[1]/pivottable[1]"}"#;

fn excel(name: &str) -> File {
    let path = std::path::Path::new(env!("CARGO_MANIFEST_DIR"))
        .join("../../test-data")
        .join(name);
    litchi_ops::open(path).unwrap()
}

fn analytics() -> File {
    excel("microsoft-office/excel/excel-visual-analytics.xlsb")
}

/// Check the stored numbers against the table and the cells, and return the total.
fn total(file: &File) -> u32 {
    let package =
        litchi_opc::OpcPackage::from_bytes(&file.to_bytes().unwrap(), Default::default()).unwrap();
    let (mut stored, mut items, mut cells) = (Vec::new(), 0, 0);
    for part in package.iter_parts() {
        let strings = part.partname().as_str() == STRINGS;
        if !strings && part.content_type() != "application/vnd.ms-excel.worksheet" {
            continue;
        }
        let blob = package.get_part(part.partname()).unwrap().blob();
        for record in Records::new(blob, Limits::DEFAULT) {
            let record = record.unwrap();
            match record.kind() {
                kind::BEGIN_SST => stored.extend_from_slice(record.payload()),
                kind::SST_ITEM => items += 1,
                kind::CELL_ISST => cells += 1,
                _ => {},
            }
        }
    }
    let number = |at: usize| u32::from_le_bytes(stored[at..at + 4].try_into().unwrap());
    assert_eq!((number(0), number(4)), (cells, items));
    cells
}

#[test]
fn text_is_removed_with_its_lines_after_the_report_is_gone() {
    for name in [
        "microsoft-office/excel/excel-visual-analytics.xlsb",
        "libreoffice-core/sc/qa/unit/data/xlsb/pivottable_error_item_filter.xlsb",
    ] {
        let file = excel(name);
        let before = total(&file);
        for mode in MODES {
            let cleared = run(&file, &[REMOVE], mode);
            let left = total(&cleared);
            assert!(left < before, "{name}");
            let next = run(&file, &[REMOVE, REMOVE_COLUMN], mode);
            assert!(total(&next) < left, "{name}");
        }
    }
    for mode in MODES {
        let cleared = run(&analytics(), &[REMOVE], mode);
        let next = run(&analytics(), &[REMOVE, REMOVE_TEXT], mode);
        assert_eq!(total(&next) + 1, total(&cleared));
        assert_eq!(prop(&next, "/sheet[2]/F9", "display"), "Open");
    }
    // The cells of the report itself no longer hold the edit of a cell back.
    let cleared = analytics().remove("/sheet[1]/pivottable[1]").unwrap();
    total(&cleared.remove("/sheet[1]/A11").unwrap());
}

#[test]
fn text_is_removed_with_its_lines_after_a_report_shrinks_grows_or_moves() {
    let file = analytics();
    let before = total(&file);
    for change in [
        r#""cols":"""#,
        r#""position":"H20","rows":"Region,Units""#,
        r#""values":"Revenue:max""#,
        r#""position":"H20""#,
    ] {
        let set =
            format!(r#"{{"command":"set","path":"/sheet[1]/pivottable[1]","props":{{{change}}}}}"#);
        for mode in MODES {
            // The new cells carry their own text.
            assert!(total(&run(&file, &[&set], mode)) < before, "{change}");
            let next = run(&file, &[&set, REMOVE, REMOVE_TEXT, REMOVE_COLUMN], mode);
            total(&next);
        }
    }
}

#[test]
fn a_wrong_total_does_not_stop_the_removal_of_lines() {
    let file = analytics();
    let plain = excel("ooxml/xlsb/sample.xlsb");
    let wrong = |file: &File, change: i32| {
        saved::rewrite(file, STRINGS, |kind, b| {
            let mut b = b.to_vec();
            if kind == kind::BEGIN_SST {
                let total = i32::from_le_bytes(b[..4].try_into().unwrap()) + change;
                b[..4].copy_from_slice(&total.to_le_bytes());
            }
            vec![(kind, b)]
        })
    };
    for mode in MODES {
        for change in [-3, 7] {
            let file = wrong(&file, change);
            total(&run(&file, &[REMOVE], mode));
            total(&run(&file, &[REMOVE, REMOVE_TEXT], mode));
        }
        // The file has no report, and another program wrote the total.
        let next = run(&wrong(&plain, 7), &[REMOVE_COLUMN], mode);
        assert!(total(&next) < total(&plain));
    }
}
