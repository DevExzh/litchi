//! Chart plot options, worksheet placement and dump coverage.
use super::{File, NewNode, column, deck, document, ok, prop, props, reopen, workbook};

#[test]
fn shared_plot_options_round_trip_on_compatible_groups() {
    use litchi_ops::Key;
    for (file, parent) in [
        (document(), "/body/p[2]"),
        (deck(), "/slide[1]"),
        (workbook(), "/Sheet1"),
    ] {
        let chart = NewNode::wire("chart")
            .prop(Key::wire("chartType"), "combo")
            .prop(Key::wire("data"), "A:1,2;B:3,4;C:5,6")
            .prop(Key::wire("comboTypes"), "column,line,area")
            .prop(Key::wire("dispBlanksAs"), "span")
            .prop(Key::wire("plotvisonly"), false)
            .prop(Key::wire("dataTable"), true)
            .prop(Key::wire("droplines"), "808080:0.5:dash")
            .prop(Key::wire("hilowlines"), "true")
            .prop(Key::wire("updownbars"), "150:00AA00:FF0000")
            .prop(Key::wire("serlines"), "true");
        let added = ok(file.add(parent, chart));
        let path = added.path.to_string();
        let read = reopen(&added.file, false);
        for (key, value) in [
            ("dispBlanksAs", "span"),
            ("plotvisonly", "false"),
            ("dataTable", "true"),
            ("droplines", "808080:0.5:dash"),
            ("hilowlines", "true"),
            ("updownbars", "150:00AA00:FF0000"),
            ("serlines", "true"),
        ] {
            assert_eq!(
                prop(&read, &path, key).as_deref(),
                Some(value),
                "{path} {key}"
            );
        }
        let changed = ok(read.set(&path,props!{Key::wire("droplines")=>"none",Key::wire("dataTable")=>false,Key::wire("updownbars")=>"false"}));
        let changed = reopen(&changed, true);
        for key in ["droplines", "dataTable", "updownbars"] {
            assert_eq!(prop(&changed, &path, key).as_deref(), Some("false"));
        }
        assert_eq!(prop(&changed, &path, "bubbleScale"), None);
        let err = changed
            .set(&path, props! {Key::wire("bubbleScale")=>40})
            .unwrap_err();
        assert_eq!(err.property_wire(), Some("bubbleScale"));
        assert!(err.to_string().contains("combo"), "{err}");
    }
}

#[test]
fn plot_options_are_family_specific() {
    use litchi_ops::Key;
    for (family, pairs) in [
        ("bar3d", &[("gapdepth", "500"), ("shape", "coneToMax")][..]),
        (
            "bubble",
            &[
                ("bubbleScale", "300"),
                ("shownegbubbles", "true"),
                ("sizerepresents", "width"),
            ],
        ),
        ("pie", &[("leaderlines", "true")]),
    ] {
        let mut chart = NewNode::wire("chart")
            .prop(Key::wire("chartType"), family)
            .prop(Key::wire("data"), "A:1,2");
        if family == "pie" {
            chart = chart.prop(Key::wire("dataLabels"), "percent");
        }
        for &(key, value) in pairs {
            chart = chart.prop(Key::wire(key), value);
        }
        let added = ok(workbook().add("/Sheet1", chart));
        let file = reopen(&added.file, true);
        let path = "/Sheet1/chart[1]";
        for &(key, value) in pairs {
            assert_eq!(
                prop(&file, path, key).as_deref(),
                Some(value),
                "{family} {key}"
            );
        }
        assert!(file.set(path, props! {Key::wire("gapdepth")=>501}).is_err());
        assert!(
            file.set(path, props! {Key::wire("bubbleScale")=>301})
                .is_err()
        );
    }
    let err = workbook()
        .add("/Sheet1", column().prop(Key::wire("shape"), "box"))
        .unwrap_err();
    assert!(err.to_string().contains("column"), "{err}");
}

#[test]
fn worksheet_chart_anchor_uses_two_cell_markers() {
    use litchi_ops::Key;
    let file = ok(workbook().add("/Sheet1", column().prop(Key::wire("anchor"), "D2:J18"))).file;
    let path = "/Sheet1/chart[1]";
    for (key, expected) in [("x", "3"), ("y", "1"), ("width", "7"), ("height", "17")] {
        assert_eq!(prop(&file, path, key).as_deref(), Some(expected));
    }
    let file = ok(file.set(
        path,
        props! {Key::wire("anchor")=>"B4:H11",Key::wire("x")=>10},
    ));
    assert_eq!(prop(&reopen(&file, true), path, "x").as_deref(), Some("1"));
    assert!(
        file.set(path, props! {Key::wire("anchor")=>"D2:B3"})
            .is_err()
    );
}

#[test]
fn visible_pie_labels_and_table_support_are_checked_before_editing() {
    use litchi_ops::Key;
    let file = litchi_ops::open(concat!(
        env!("CARGO_MANIFEST_DIR"),
        "/../../test-data/poi/test-data/spreadsheet/45540_classic_Header.xlsx"
    ))
    .unwrap();
    let path = "/sheet[3]/chart[1]";
    assert_eq!(prop(&file, path, "leaderlines").as_deref(), Some("true"));
    let changed = ok(file.set(path, props! {Key::wire("leaderlines")=>false}));
    assert_eq!(
        prop(&reopen(&changed, false), path, "leaderlines").as_deref(),
        Some("false")
    );
    let error = changed
        .set(path, props! {Key::wire("dataTable")=>true})
        .unwrap_err();
    assert_eq!(error.property_wire(), Some("dataTable"));
    for option in ["leaderlines", "dataTable"] {
        let chart = NewNode::wire("chart")
            .prop(Key::wire("chartType"), "pie")
            .prop(Key::wire("data"), "A:1,2")
            .prop(Key::wire(option), true);
        assert_eq!(
            workbook()
                .add("/Sheet1", chart)
                .unwrap_err()
                .property_wire(),
            Some(option)
        );
    }
}

#[test]
fn chart_anchor_reaches_the_last_row_and_column() {
    use litchi_ops::Key;
    let book = ok(workbook().add("/Sheet1", column().prop(Key::wire("anchor"), "XFD1048576"))).file;
    let path = "/Sheet1/chart[1]";
    for (key, value) in [
        ("x", "16383"),
        ("y", "1048575"),
        ("width", "1"),
        ("height", "1"),
    ] {
        assert_eq!(
            prop(&reopen(&book, false), path, key).as_deref(),
            Some(value)
        );
    }
    let moved = ok(book.set(path, props! {Key::wire("anchor")=>"A1:XFD1048576"}));
    assert_eq!(
        prop(&reopen(&moved, true), path, "width").as_deref(),
        Some("16384")
    );
    assert_eq!(prop(&moved, path, "height").as_deref(), Some("1048576"));
    for value in ["A1:XFE1", "A1:B1048577"] {
        let error = moved
            .set(path, props! {Key::wire("anchor")=>value})
            .unwrap_err();
        assert_eq!(error.property_wire(), Some("anchor"));
    }
}

#[test]
fn spreadsheet_dump_warns_once_per_sheet_with_charts() {
    let book = ok(workbook().add("/Sheet1", column())).file;
    let book = ok(book.add("/Sheet1", column())).file;
    let warnings = |book: &File| {
        book.dump()
            .unwrap()
            .warnings()
            .iter()
            .filter(|w| w.message().contains("skipped charts on /sheet["))
            .count()
    };
    assert_eq!(warnings(&book), 1);
    #[cfg(feature = "xlsb")]
    {
        let book = litchi_ops::open(concat!(
            env!("CARGO_MANIFEST_DIR"),
            "/../../test-data/microsoft-office/excel/excel-chart-families.xlsb"
        ))
        .unwrap();
        assert_eq!(warnings(&book), 17);
    }
}

#[test]
fn a_missing_chart_part_does_not_hide_later_chart_warnings() {
    use std::io::{Cursor, Read as _, Write as _};
    let book = ok(workbook().add("/", NewNode::wire("sheet"))).file;
    let book = ok(book.add("/sheet[1]", column())).file;
    let book = ok(book.add("/sheet[2]", column())).file;
    let mut source = zip::ZipArchive::new(Cursor::new(book.to_bytes().unwrap())).unwrap();
    let mut target = zip::ZipWriter::new(Cursor::new(Vec::new()));
    let mut dropped = 0;
    for index in 0..source.len() {
        let mut entry = source.by_index(index).unwrap();
        let name = entry.name().unwrap().into_owned();
        if name == "xl/charts/chart1.xml" {
            dropped += 1;
            continue;
        }
        let mut content = Vec::new();
        entry.read_to_end(&mut content).unwrap();
        target
            .start_file(name, zip::write::SimpleFileOptions::default())
            .unwrap();
        target.write_all(&content).unwrap();
    }
    assert_eq!(dropped, 1);
    let book = litchi_ops::open_bytes(target.finish().unwrap().into_inner()).unwrap();
    let dump = book.dump().unwrap();
    for sheet in ["/sheet[1]", "/sheet[2]"] {
        let message = format!("dump skipped charts on {sheet}");
        assert!(dump.warnings().iter().any(|w| w.message() == message));
    }
}
