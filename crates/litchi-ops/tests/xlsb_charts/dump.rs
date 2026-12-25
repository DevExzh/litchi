//! Dumps of charts, and charts whose ranges follow a renamed sheet.

use super::*;
use litchi_ops::batch::{Dump, Options, SourceLimits, from_bytes};

/// Replay a dump on a new workbook.
fn replay(dump: &Dump) -> File {
    let json = serde_json::to_vec(dump.items()).unwrap();
    let items = from_bytes(&json, &SourceLimits::default()).unwrap();
    let done = create(FileFormat::Xlsb)
        .unwrap()
        .batch_with(items, &Options::new())
        .unwrap();
    done.into_file()
}

#[test]
fn charts_replay_to_the_same_parts() {
    let mut file = book(FileFormat::Xlsb);
    let steps: &[Pairs<'_>] = &[
        &[("dataRange", "A1:C5"), ("title", "Sales & cost")],
        &[
            DATA,
            ("chartType", "pie"),
            ("legend", "none"),
            ("name", "Own"),
        ],
        &[("data", "A:1,2,3"), ("chartType", "funnel")],
        &[
            ("series1.values", "'My Data''s'!$A$1:$A$3"),
            ("x", "4"),
            ("y", "20"),
        ],
        &[DATA, ("chartType", "bar"), ("gapWidth", "40")],
        &[DATA, ("colors", "FF0000,00FF00"), ("axisMax", "9")],
    ];
    let mut added = 0;
    for list in steps {
        if let Ok(next) = run(&file, &Add("/Sheet1", "chart", list)) {
            file = next;
            added += 1;
        }
    }
    assert_eq!(added, 6);
    let dump = file.dump().unwrap();
    let charts = |dump: &Dump| {
        let is_chart = |item: &&litchi_ops::BatchItem<'_>| item.kind.as_deref() == Some("chart");
        dump.items().iter().filter(is_chart).count()
    };
    assert_eq!(charts(&dump), 6);
    assert!(
        !dump
            .warnings()
            .iter()
            .any(|w| w.to_string().contains("chart"))
    );
    assert_eq!(drawings(&replay(&dump)), drawings(&file));

    // A chart that a command cannot build again stays out with one warning.
    let markers = [DATA, ("chartType", "line"), ("marker", "circle")];
    file = run(&file, &Add("/Sheet1", "chart", &markers)).unwrap();
    // So does one with the result of a formula, which a replay does not have.
    file = file
        .set(
            "/Sheet1/B5",
            props! {Key::wire("formula") => "SUM(B2:B4)".to_owned()},
        )
        .unwrap();
    file = run(&file, &Add("/Sheet1", "chart", &[("dataRange", "A1:B5")])).unwrap();
    let dump = file.dump().unwrap();
    let warned = dump
        .warnings()
        .iter()
        .filter(|w| w.to_string().contains("dump skipped charts on /sheet[1]"))
        .count();
    assert_eq!(warned, 1);
    assert!(charts(&dump) < 6 + 2);
    replay(&dump);
}

#[test]
fn chart_ranges_follow_a_renamed_sheet() {
    let (mut xlsx, mut xlsb) = both();
    let steps = [
        Add("/Sheet1", "chart", &[("dataRange", "A1:C5")][..]),
        Add(
            "/sheet[2]",
            "chart",
            &[("series1.values", "Sheet1!B2:B5"), ("title", "Far")],
        ),
        Set("/Sheet1", &[("name", "It's new")]),
    ];
    for step in &steps {
        (xlsx, xlsb) = twins(xlsx, xlsb, std::slice::from_ref(step));
    }
    for file in [&xlsx, &xlsb] {
        let charts = drawings(file);
        let markup = |n: u32| &charts[&format!("/xl/charts/chart{n}.xml")];
        for n in 1..=2 {
            assert!(!markup(n).contains("Sheet1!"), "{}", markup(n));
            assert!(markup(n).contains("new"), "{}", markup(n));
        }
    }
}
