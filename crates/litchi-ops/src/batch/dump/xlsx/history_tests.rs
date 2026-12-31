//! Check the cost of the scalar replay, including the best-effort grouping.
use super::{BatchItem, Key, Out, Props, SemanticLimits, history, trial};
use crate::{BatchMode, File, create, open_bytes};
use litchi_core::FileFormat;
use std::io::{Cursor, Read as _, Write as _};

fn workbook(count: usize, columns: usize, style: fn(usize, usize) -> bool, links: usize) -> File {
    workbook_with_columns(count, columns, style, links, "")
}

fn workbook_with_columns(
    count: usize,
    columns: usize,
    style: fn(usize, usize) -> bool,
    links: usize,
    cols: &str,
) -> File {
    use std::fmt::Write as _;
    let mut body = format!("{cols}<sheetData>");
    for row in 1..=count / columns {
        write!(body, r#"<row r="{row}">"#).unwrap();
        for col in 0..columns {
            let attribute = if style(row, col) { r#" s="1""# } else { "" };
            let letter = (b'A' + col as u8) as char;
            // The mixed ten-column grid alternates strings and numbers.
            if columns == 10 && col % 2 == 0 {
                write!(body, r#"<c r="{letter}{row}"{attribute} t="inlineStr"><is><t>hello world</t></is></c>"#).unwrap();
                continue;
            }
            let value = if columns == 1 { row } else { row * col };
            write!(
                body,
                r#"<c r="{letter}{row}"{attribute}><v>{value}</v></c>"#
            )
            .unwrap();
        }
        body.push_str("</row>");
    }
    body.push_str("</sheetData>");
    if links > 0 {
        body.push_str("<hyperlinks>");
        for i in 1..=links {
            write!(body, r#"<hyperlink ref="A{i}" location="Sheet1!B{i}"/>"#).unwrap();
        }
        body.push_str("</hyperlinks>");
    }
    let bytes = create(FileFormat::Xlsx).unwrap().to_bytes().unwrap();
    let mut src = zip::ZipArchive::new(Cursor::new(bytes)).unwrap();
    let mut dst = zip::ZipWriter::new(Cursor::new(Vec::new()));
    for i in 0..src.len() {
        let mut part = src.by_index(i).unwrap();
        let mut xml = String::new();
        part.read_to_string(&mut xml).unwrap();
        let name = part.name().unwrap();
        match name.as_ref() {
            "xl/styles.xml" => {
                let xf = r#"<xf numFmtId="4" fontId="0" fillId="0" borderId="0" xfId="0" applyNumberFormat="1"/>"#;
                xml = xml
                    .replace(r#"<cellXfs count="1">"#, r#"<cellXfs count="2">"#)
                    .replace("</cellXfs>", &format!("{xf}</cellXfs>"));
            },
            "xl/worksheets/sheet1.xml" => xml = xml.replace("<sheetData/>", &body),
            _ => {},
        }
        dst.start_file(name, zip::write::SimpleFileOptions::default())
            .unwrap();
        dst.write_all(xml.as_bytes()).unwrap();
    }
    open_bytes(dst.finish().unwrap().into_inner()).unwrap()
}

#[test]
fn formatted_grid_does_not_run_a_trial() {
    for (source, commands) in [
        (workbook(1600, 8, |_, _| true, 0), 1602),
        (workbook(1600, 10, |_, col| col % 3 == 0, 0), 1602),
        (workbook(1600, 10, |_, col| col % 3 == 0, 1), 1603),
        (workbook(2400, 8, |row, col| row == 1 || col == 0, 0), 2402),
    ] {
        trial::REPLAYS.set(0);
        let dump = source.dump().unwrap();
        assert_eq!(dump.items().len(), commands);
        assert_eq!(trial::REPLAYS.get(), 0);
    }
}

#[test]
fn hyperlink_grid_does_not_run_a_trial() {
    let source = workbook(4000, 1, |_, _| false, 300);
    trial::REPLAYS.set(0);
    let dump = source.dump().unwrap();
    assert_eq!(dump.items().len(), 4302);
    assert_eq!(trial::REPLAYS.get(), 0);
}

fn check_charge(items: &[BatchItem<'static>], tight: bool) {
    let bound = history::estimate(items);
    let blank = create(FileFormat::Xlsx).unwrap();
    for (mode, estimate) in [
        (BatchMode::Atomic, bound.atomic),
        (BatchMode::BestEffort, bound.best),
    ] {
        let commit = blank.batch(items, mode).unwrap();
        let actual = commit.diagnostics().snapshot_bytes();
        assert!(estimate >= actual, "{mode:?} {estimate} < {actual}");
        if tight {
            assert!(
                estimate <= 2 * actual,
                "{mode:?} {estimate} > twice {actual}"
            );
        }
    }
}

#[test]
fn history_covers_the_native_patches_and_endpoints() {
    for name in [
        "date1904-breaks",
        "interaction-print",
        "conditional-drawings",
        "formula-owners",
    ] {
        let path = format!(
            "{}/../../test-data/microsoft-office/excel/excel-{name}.xlsx",
            env!("CARGO_MANIFEST_DIR")
        );
        let file = open_bytes(std::fs::read(path).unwrap()).unwrap();
        check_charge(file.dump().unwrap().items(), false);
    }
    // Exercise each grouping boundary without making the ordinary test
    // suite replay hundreds of megabytes of history for each layout.
    for file in [
        workbook(200, 8, |_, _| true, 0),
        workbook(200, 10, |_, col| col % 3 == 0, 0),
        workbook(200, 8, |row, col| row == 1 || col == 0, 0),
        workbook(200, 1, |_, _| false, 40),
    ] {
        check_charge(file.dump().unwrap().items(), true);
    }
    for axis in ["col", "row"] {
        let mut out = Out::new(FileFormat::Xlsx);
        for n in 1..=50 {
            let key = if axis == "row" { "height" } else { "width" };
            out.set(
                &format!("/sheet[1]/{axis}[{n}]"),
                Props::new().with(Key::wire(key), 12 + n % 3),
            );
        }
        check_charge(&out.items, true);
    }
}

#[test]
fn only_modes_over_the_limit_are_tried() {
    let mut out = Out::new(FileFormat::Xlsx);
    out.set("/sheet[1]/A1", Props::new().with(Key::wire("value"), 1));
    let limit = SemanticLimits::default().max_snapshot_bytes();
    for (atomic, best, trials) in [
        (limit, limit, 0),
        (limit + 1, limit, 1),
        (limit, limit + 1, 1),
        (limit + 1, limit + 1, 2),
    ] {
        trial::REPLAYS.set(0);
        let bound = history::Bound {
            atomic,
            best,
            publication: false,
            endpoint: 0,
        };
        assert!(bound.check(&out) == Some(trial::Modes::Both));
        assert_eq!(trial::REPLAYS.get(), trials);
    }
}

#[test]
fn rows_after_their_cells_cannot_share_the_preceding_edit() {
    for gap in [1, 2, 31, 32, 33] {
        let mut out = Out::new(FileFormat::Xlsx);
        for row in 1..=8 {
            for column in 0..gap {
                let at = litchi_sheet::Column::new(column).unwrap().a1();
                out.set(
                    &format!("/sheet[1]/{at}{row}"),
                    Props::new().with(Key::wire("value"), 123),
                );
            }
            out.set(
                &format!("/sheet[1]/row[{row}]"),
                Props::new().with(Key::wire("height"), 22),
            );
        }
        check_charge(&out.items, false);
    }
}

#[test]
fn a_theme_does_not_force_a_full_scalar_grid_into_blocks() {
    let limit = SemanticLimits::default().max_operations();
    for cells in [limit - 2, limit - 1] {
        let source = workbook(cells, 1, |_, _| false, 0)
            .set(
                "/",
                Props::new().with(Key::wire("theme.color.accent1"), "#123456"),
            )
            .unwrap();
        trial::REPLAYS.set(0);
        let dump = source.dump().unwrap();
        assert_eq!(dump.items().len(), limit);
        assert_eq!(trial::REPLAYS.get(), 0);
        assert_eq!(
            dump.warnings()
                .iter()
                .any(|w| w.to_string().contains("XLSX theme")),
            cells == limit - 1
        );
    }
}

fn with_slicer(sheet: File) -> File {
    let commands = br#"[
    {"command":"add","type":"sheet","parent":"/","props":{"name":"Sales"}},
    {"command":"set","path":"/Sales/A1","props":{"value":"Region"}},
    {"command":"set","path":"/Sales/B1","props":{"value":"Total"}},
    {"command":"set","path":"/Sales/A2","props":{"value":"West"}},
    {"command":"set","path":"/Sales/B2","props":{"value":42}},
    {"command":"add","type":"pivottable","parent":"/Sales","props":{"source":"Sales!A1:B2","rows":"Region","values":"Total","position":"D2","name":"Totals"}},
    {"command":"add","type":"slicer","parent":"/Sales","props":{"field":"Region","pivotTable":"Totals"}}
    ]"#;
    let commands = crate::batch::from_bytes(commands, &Default::default()).unwrap();
    sheet
        .batch(&commands, BatchMode::Atomic)
        .unwrap()
        .into_file()
}

#[test]
fn slicer_beside_formatted_cells_never_replays_the_grid() {
    let source = with_slicer(workbook(1600, 8, |_, _| true, 0));
    trial::REPLAYS.set(0);
    let dump = source.dump().unwrap();
    assert_eq!(trial::REPLAYS.get(), 0);
    assert!(
        dump.items()
            .iter()
            .any(|i| i.kind.as_deref() == Some("slicer"))
    );
    assert_eq!(
        dump.items()
            .iter()
            .filter(|item| item
                .path
                .as_deref()
                .is_some_and(|p| p.starts_with("/sheet[1]/")))
            .count(),
        1600
    );
}

#[test]
fn slicer_omission_keeps_the_saved_grid_at_the_operation_limit() {
    let sheet = workbook(
        SemanticLimits::default().max_operations() - 2,
        1,
        |_, _| false,
        0,
    );
    let source = with_slicer(sheet);
    let dump = source.dump().unwrap();
    assert!(
        dump.warnings()
            .iter()
            .any(|e| e.message().contains("slicers"))
    );
    for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
        let replay = create(FileFormat::Xlsx)
            .unwrap()
            .batch(dump.items(), mode)
            .unwrap()
            .into_file();
        for at in ["/Sheet1/A9998", "/Sales/E3"] {
            assert_eq!(
                source.get(at).unwrap().view().text().unwrap(),
                replay.get(at).unwrap().view().text().unwrap()
            );
        }
    }
}

#[test]
fn slicer_beside_formatted_cells_with_distinct_styles_uses_imports() {
    let mut fields = Props::new();
    for n in 1..=1600 {
        fields.push(Key::wire(format!("A{n}.value")), n as f64);
        fields.push(Key::wire(format!("A{n}.fill")), format!("#{n:06X}"));
    }
    let mut block = BatchItem::new("import");
    block.kind = Some("cells".into());
    block.path = Some("/sheet[1]".into());
    block.props = Some(fields);
    let sheet = create(FileFormat::Xlsx)
        .unwrap()
        .batch(&[block], BatchMode::Atomic)
        .unwrap()
        .into_file();
    let source = with_slicer(sheet);
    trial::REPLAYS.set(0);
    let dump = source.dump().unwrap();
    assert_eq!(trial::REPLAYS.get(), 0);
    assert!(
        dump.items()
            .iter()
            .any(|i| i.kind.as_deref() == Some("slicer"))
    );
    for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
        let replay = create(FileFormat::Xlsx)
            .unwrap()
            .batch(dump.items(), mode)
            .unwrap()
            .into_file();
        assert_eq!(
            replay.get("/Sheet1/A1600").unwrap().view().text().unwrap(),
            source.get("/Sheet1/A1600").unwrap().view().text().unwrap()
        );
    }
}

#[test]
fn a_chart_on_a_formatted_grid_does_not_run_a_trial() {
    for (cells, kind) in [
        (8, "funnel"),
        (1600, "funnel"),
        (1600, "column"),
        (1600, "bar"),
    ] {
        let mut chart = crate::NewNode::wire("chart")
            .prop(Key::wire("chartType"), kind)
            .prop(Key::wire("data"), "A:3,2,1");
        if kind == "bar" {
            chart = chart.prop(Key::wire("point2.color"), "114477");
        }
        if kind == "column" {
            chart = chart.prop(Key::wire("plotLayout"), "0.1,0.1,0.8,0.8");
        }
        let file = workbook(cells, 8, |_, _| true, 0)
            .add("/Sheet1", chart)
            .unwrap()
            .file;
        trial::REPLAYS.set(0);
        let dump = file.dump().unwrap();
        assert_eq!(dump.items().len(), cells + 3);
        assert_eq!(dump.items().last().unwrap().kind.as_deref(), Some("chart"));
        assert_eq!(trial::REPLAYS.get(), 0);
    }
}

#[test]
fn chart_history_includes_companion_parts_in_later_endpoints() {
    let mut out = Out::new(FileFormat::Xlsx);
    for _ in 0..30 {
        out.add(
            "/sheet[1]",
            crate::ElementKind::Chart,
            Props::from_wire([("chartType", "funnel"), ("data", "A:3,2,1")]),
        );
    }
    check_charge(&out.items, false);
}

#[test]
fn charts_and_slicers_share_the_formatted_grid_budget() {
    let file = with_slicer(workbook(1600, 8, |_, _| true, 0))
        .add(
            "/Sheet1",
            crate::NewNode::wire("chart")
                .prop(Key::wire("chartType"), "funnel")
                .prop(Key::wire("data"), "A:3,2,1"),
        )
        .unwrap()
        .file;
    trial::REPLAYS.set(0);
    let dump = file.dump().unwrap();
    assert_eq!(trial::REPLAYS.get(), 0);
    assert!(
        dump.items()
            .iter()
            .any(|i| i.kind.as_deref() == Some("slicer"))
    );
    assert_eq!(dump.items().last().unwrap().kind.as_deref(), Some("chart"));
    for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
        let replay = create(FileFormat::Xlsx)
            .unwrap()
            .batch(dump.items(), mode)
            .unwrap();
        assert_eq!(replay.file().query("slicer").unwrap().count(), 1);
        assert_eq!(replay.file().query("chart").unwrap().count(), 1);
    }
}

#[test]
fn oversized_formatted_grids_go_straight_to_imports() {
    for name in [
        "poi/test-data/spreadsheet/49609",
        "poi/test-data/spreadsheet/Excel_file_with_trash_item",
        "ooxml/xlsx/Tables",
    ] {
        let path = format!("{}/../../test-data/{name}.xlsx", env!("CARGO_MANIFEST_DIR"));
        let source = open_bytes(std::fs::read(path).unwrap()).unwrap();
        trial::REPLAYS.set(0);
        let dump = source.dump().unwrap();
        assert!(
            dump.items()
                .iter()
                .any(|item| item.kind.as_deref() == Some("cells"))
        );
        // Two trials settle the grid. Optional document properties near the
        // limit may take one more in each mode.
        let properties = dump
            .items()
            .iter()
            .any(|item| item.path.as_deref() == Some("/metadata"));
        let allowed = if properties { 4 } else { 2 };
        assert!(
            trial::REPLAYS.get() <= allowed,
            "{name} used {} trials",
            trial::REPLAYS.get()
        );
    }
}

#[test]
fn typed_dates_in_a_pivot_source_fit_beside_the_amounts() {
    let mut out = Out::new(FileFormat::Xlsx);
    for row in 1..=300 {
        for (col, props) in [
            ("A", Props::new().with(Key::wire("value"), "South")),
            ("B", Props::new().with(Key::wire("value"), "G")),
            (
                "C",
                Props::from_wire([
                    ("numberformat", "yyyy-mm-dd"),
                    ("type", "date"),
                    ("value", "2024-01-02"),
                ]),
            ),
            ("D", Props::new().with(Key::wire("value"), 2)),
            (
                "E",
                Props::new()
                    .with(Key::wire("numberformat"), "0.00")
                    .with(Key::wire("value"), 10),
            ),
        ] {
            out.set(&format!("/sheet[1]/{col}{row}"), props);
        }
    }
    check_charge(&out.items[..100], false);
    assert!(history::estimate(&out.items).fits());
}

#[test]
fn two_slicers_beside_a_validated_date_grid_need_no_trial() {
    let mut cells = Props::new();
    for (col, label) in [
        ("A", "Region"),
        ("B", "Kind"),
        ("C", "Date"),
        ("D", "Units"),
        ("E", "Amount"),
    ] {
        cells.push(Key::wire(format!("{col}1.value")), label);
    }
    for row in 2..=421 {
        let field = |col, key| Key::wire(format!("{col}{row}.{key}"));
        cells.push(field("A", "value"), "X");
        cells.push(field("B", "value"), format!("G{}", row % 9));
        cells.push(field("C", "numberformat"), "yyyy-mm-dd");
        cells.push(field("C", "type"), "date");
        cells.push(field("C", "value"), "2024-01-02");
        cells.push(field("D", "value"), 1);
        cells.push(field("E", "value"), f64::from(row) * 1.5);
    }
    let mut block = BatchItem::new("import");
    block.kind = Some("cells".into());
    block.path = Some("/sheet[1]".into());
    block.props = Some(cells);
    let reports = br#"[
        {"command":"add","parent":"/sheet[1]","type":"dataValidation","props":{"ref":"A2","type":"whole","operator":"between","formula1":"1","formula2":"9"}},
        {"command":"add","parent":"/sheet[1]","type":"dataValidation","props":{"ref":"A3","type":"whole","operator":"between","formula1":"1","formula2":"9"}},
        {"command":"add","parent":"/sheet[1]","type":"dataValidation","props":{"ref":"A4","type":"whole","operator":"between","formula1":"1","formula2":"9"}},
        {"command":"add","parent":"/","type":"sheet","props":{"name":"Sales"}},
        {"command":"add","parent":"/sheet[2]","type":"pivottable","props":{"source":"Sheet1!A1:E421","rows":"Region","columns":"Kind","values":"Amount:sum","position":"A3","name":"PT"}},
        {"command":"add","parent":"/sheet[2]","type":"slicer","props":{"field":"Region","pivotTable":"PT"}},
        {"command":"add","parent":"/sheet[2]","type":"slicer","props":{"field":"Kind","pivotTable":"PT"}}
    ]"#;
    let mut commands = crate::batch::from_bytes(reports, &Default::default()).unwrap();
    commands.insert(0, block);
    let file = create(FileFormat::Xlsx)
        .unwrap()
        .batch(&commands, BatchMode::Atomic)
        .unwrap()
        .into_file();
    trial::REPLAYS.set(0);
    let dump = file.dump().unwrap();
    assert_eq!(trial::REPLAYS.get(), 0);
    let count = |kind: &str| {
        dump.items()
            .iter()
            .filter(|i| i.kind.as_deref() == Some(kind))
            .count()
    };
    assert_eq!(
        (count("slicer"), count("dataValidation"), count("cells")),
        (2, 3, 0)
    );
    check_charge(dump.items(), false);
}

#[test]
fn multiple_series_and_their_drawing_fit_the_chart_estimate() {
    let mut out = Out::new(FileFormat::Xlsx);
    for n in 0..12 {
        let mut props = Props::from_wire([("chartType", "boxWhisker")]);
        for i in 1..=20 {
            props.push(Key::wire(format!("series{i}.name")), format!("Series {i}"));
            props.push(Key::wire(format!("series{i}.values")), "1,2,3");
        }
        props.push(Key::wire("name"), format!("Box {n}"));
        out.add("/sheet[1]", crate::ElementKind::Chart, props);
    }
    check_charge(&out.items, false);
    check_charge(&out.items[..6], false);
}

#[test]
fn attachment_beside_formatted_cells_needs_no_trial() {
    let sheet = workbook(1600, 8, |_, _| true, 0);
    let added = sheet
        .add(
            "/Sheet1",
            crate::NewNode::wire("ole").prop(Key::wire("src"), "data:text/plain;base64,SGVsbG8="),
        )
        .unwrap();
    trial::REPLAYS.set(0);
    let dump = added.file.dump().unwrap();
    assert_eq!(trial::REPLAYS.get(), 0);
    assert!(
        dump.items()
            .iter()
            .any(|i| i.kind.as_deref() == Some("ole"))
    );
    check_charge(dump.items(), false);
}

#[test]
fn attachment_cannot_displace_large_import_formats() {
    let mut out = Out::new(FileFormat::Xlsx);
    let mut fields = Props::new();
    for row in 1..=160 {
        fields.push(Key::wire(format!("A{row}.value")), "t".repeat(32_000));
        fields.push(Key::wire(format!("A{row}.numberformat")), "0.00");
    }
    let mut block = BatchItem::new("import");
    block.kind = Some("cells".into());
    block.path = Some("/sheet[1]".into());
    block.props = Some(fields);
    out.items.push(super::super::meta());
    out.items.push(block);
    let before = out.items.clone();
    out.xlsx_drawings.attachments.push((
        1,
        Props::new().with(Key::wire("src"), "data:text/plain;base64,SGVsbG8="),
    ));
    super::Drawings::emit_attachments(&mut out);
    assert!(out.items.starts_with(&before));
    assert!(
        out.items.len() > before.len()
            || out
                .warnings
                .iter()
                .any(|w| w.message().contains("embedded objects"))
    );
}

#[test]
fn only_a_fully_packed_grid_shares_the_two_history_checks() {
    let mut out = Out::new(FileFormat::Xlsx);
    out.set("/sheet[1]/A1", Props::from_wire([("value", "one")]));
    super::blocks::pack(&mut out);
    out.set("/sheet[1]/col[B]", Props::from_wire([("width", "13")]));
    for trials in [1, 2] {
        trial::REPLAYS.set(0);
        assert!(trial::Modes::of(out.format, &out.items) == Some(trial::Modes::Both));
        assert_eq!(trial::REPLAYS.get(), trials);
        check_charge(&out.items, false);
        out.set("/sheet[1]/B1", Props::from_wire([("value", "two")]));
    }
}

#[test]
fn a_column_number_format_beside_formatted_cells_needs_no_trial() {
    let file = workbook(1600, 8, |_, _| true, 0)
        .set(
            "/Sheet1/B:D",
            crate::props! { Key::wire("width") => 15, Key::wire("numberformat") => "0.00%" },
        )
        .unwrap();
    trial::REPLAYS.set(0);
    let dump = file.dump().unwrap();
    assert_eq!(trial::REPLAYS.get(), 0);
    assert!(dump.items().iter().any(|i| {
        i.path.as_deref() == Some("/sheet[1]/B:D")
            && i.props
                .as_ref()
                .and_then(|p| p.get(Key::wire("numberformat")))
                .is_some()
    }));
}

#[test]
fn a_standard_width_format_is_optional_beside_a_formatted_grid() {
    let cols = r#"<cols><col min="2" max="4" width="9.140625" style="1"/></cols>"#;
    let file = workbook_with_columns(1600, 8, |_, _| true, 0, cols);
    trial::REPLAYS.set(0);
    let dump = file.dump().unwrap();
    assert_eq!(trial::REPLAYS.get(), 0);
    assert!(dump.items().iter().any(|item| {
        item.path.as_deref() == Some("/sheet[1]/B:D")
            && item
                .props
                .as_ref()
                .is_some_and(|props| props.get(Key::wire("numberformat")).is_some())
    }));
    check_charge(dump.items(), false);
}
