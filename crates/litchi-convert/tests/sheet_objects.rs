//! SpreadsheetML object parts and relationships converted from BIFF.
#![cfg(feature = "sheet")]

use litchi_convert::{Category, FileFormat, Options, Reason, convert};
use litchi_opc::{OpcPackage, PackURI};
use std::{
    io::Cursor,
    path::{Path, PathBuf},
};

fn fixture(name: &str) -> PathBuf {
    Path::new(env!("CARGO_MANIFEST_DIR"))
        .join("../../test-data")
        .join(name)
}

fn part<'a>(package: &'a OpcPackage, name: &str) -> &'a [u8] {
    package
        .get_part(&PackURI::new(name).unwrap())
        .unwrap()
        .blob()
}

fn xml<'a>(package: &'a OpcPackage, name: &str) -> &'a str {
    std::str::from_utf8(part(package, name)).unwrap()
}

fn open(bytes: &[u8]) -> OpcPackage {
    litchi_xlsx::Package::from_bytes(bytes)
        .unwrap()
        .into_plain_opc()
}

#[test]
fn xlsm_paths_and_bytes_keep_the_vba_streams() {
    let path = fixture("microsoft-office/excel/excel-recorded-macro.xls");
    let input = std::fs::read(&path).unwrap();
    let plain = convert(&input, FileFormat::Xlsx, &Options::new()).unwrap();
    assert!(
        plain
            .report
            .findings()
            .iter()
            .any(|f| f.category == Category::Macros
                && matches!(f.reason, Reason::RequiresXlsm { extension: ".xlsm" }))
    );
    assert!(
        open(&plain.output)
            .get_part(&PackURI::new("/xl/vbaProject.bin").unwrap())
            .is_err()
    );
    let target = tempfile::tempdir().unwrap();
    let xlsx = target.path().join("macros.XLSX");
    let result = litchi_convert::convert_file(&path, &xlsx, &Options::new().xlsm(true)).unwrap();
    assert_eq!(std::fs::read(&xlsx).unwrap(), plain.output);
    assert_eq!(result.report.findings(), plain.report.findings());
    let xlsm = target.path().join("macros.XLSM");
    litchi_convert::convert_file(&path, &xlsm, &Options::new()).unwrap();
    let file_bytes = std::fs::read(xlsm).unwrap();
    let converted = convert(&input, FileFormat::Xlsx, &Options::new().xlsm(true)).unwrap();
    assert_eq!(file_bytes, converted.output);
    let output = open(&converted.output);
    let workbook = output
        .get_part(&PackURI::new("/xl/workbook.xml").unwrap())
        .unwrap();
    assert_eq!(
        workbook.content_type(),
        litchi_opc::constants::content_type::SML_SHEET_MACRO_MAIN
    );
    assert!(
        workbook
            .rels()
            .iter()
            .any(|rel| rel.reltype() == litchi_opc::constants::relationship_type::VBA_PROJECT)
    );
    let mut source = litchi_cfb::OleFile::open(Cursor::new(&input), Default::default()).unwrap();
    let mut project = litchi_cfb::OleFile::open(
        Cursor::new(part(&output, "/xl/vbaProject.bin")),
        Default::default(),
    )
    .unwrap();
    let paths = project.list_streams();
    assert!(paths.iter().any(|p| p == &["VBA", "dir"]));
    for path in paths {
        let relative: Vec<_> = path.iter().map(String::as_str).collect();
        let mut original = vec!["_VBA_PROJECT_CUR"];
        original.extend_from_slice(&relative);
        assert_eq!(
            project.open_stream(&relative).unwrap(),
            source.open_stream(&original).unwrap()
        );
    }
}

#[test]
fn visual_formats_keep_ranges_thresholds_and_colors() {
    let input = std::fs::read(fixture(
        "microsoft-office/excel/excel-conditional-drawings.xls",
    ))
    .unwrap();
    let converted = convert(&input, FileFormat::Xlsx, &Options::new()).unwrap();
    let output = open(&converted.output);
    let sheet = xml(&output, "/xl/worksheets/sheet1.xml");
    for kind in ["dataBar", "iconSet", "colorScale"] {
        assert!(sheet.contains(&format!("type=\"{kind}\"")), "{kind}");
    }
    assert!(sheet.contains("<x14:conditionalFormattings"));
    let formats =
        litchi_xlsx::conditional_formatting::parse_conditional_formattings(sheet.as_bytes(), 4096)
            .unwrap();
    assert!(!formats.is_empty());
}

#[test]
fn a_chart_sheet_keeps_its_part_series_and_caches() {
    let bytes = std::fs::read(fixture(
        "microsoft-office/excel/excel-values-formulas-chart.xls",
    ))
    .unwrap();
    let result = convert(&bytes, FileFormat::Xlsx, &Options::new()).unwrap();
    let p = open(&result.output);
    assert!(
        !result
            .report
            .findings()
            .iter()
            .any(|f| f.category == Category::SheetKinds),
        "{:?}",
        result.report.findings()
    );
    assert!(xml(&p, "/xl/chartsheets/sheet1.xml").contains("<drawing r:id="));
    assert!(xml(&p, "/xl/drawings/drawing1.xml").contains("absoluteAnchor"));
    let c = xml(&p, "/xl/charts/chart1.xml");
    assert!(c.contains("<c:barDir val=\"col\""));
    assert_eq!(c.matches("<c:ser>").count(), 3);
    assert!(c.contains("$B$2:$B$5"), "{c}");
    assert!(c.contains("<c:numCache>") && c.contains("<c:v>1.25</c:v>"));
    assert!(c.contains("<c:catAx>") && c.contains("<c:valAx>"));
}

#[test]
fn embedded_charts_have_distinct_parts_and_cell_anchors() {
    let bytes = std::fs::read(fixture("ole/xls/WithThreeCharts.xls")).unwrap();
    let result = convert(&bytes, FileFormat::Xlsx, &Options::new()).unwrap();
    let p = open(&result.output);
    assert_eq!(
        result.report.converted(Category::Charts),
        3,
        "{:?}",
        result.report.findings()
    );
    for n in 1..=3 {
        assert!(xml(&p, &format!("/xl/charts/chart{n}.xml")).contains("<c:ser>"));
    }
}

#[test]
fn a_freeform_keeps_its_cubic_path_text_and_picture() {
    let path = fixture("spreadsheet-drawings/freeform.xls");
    let bytes = std::fs::read(path).unwrap();
    let result = convert(&bytes, FileFormat::Xlsx, &Options::new()).unwrap();
    let package = open(&result.output);
    let drawing = xml(&package, "/xl/drawings/drawing1.xml");
    assert!(drawing.contains("<a:path w=\"100\" h=\"100\""));
    assert!(drawing.contains("<a:cubicBezTo><a:pt x=\"60\" y=\"20\"/><a:pt x=\"90\" y=\"30\"/><a:pt x=\"100\" y=\"100\"/>"));
    assert!(drawing.contains("<a:t>Quarterly forecast</a:t>"));
    assert!(drawing.contains("<xdr:pic>") && drawing.contains("<xdr:twoCellAnchor"));
    assert!(part(&package, "/xl/media/image1.png").starts_with(b"\x89PNG"));
    assert_eq!(result.report.converted(Category::Shapes), 1);
    assert!(
        !result
            .report
            .findings()
            .iter()
            .any(|f| f.category == Category::Shapes)
    );
}

#[test]
fn an_embedded_column_chart_carries_its_host_data() {
    let bytes = std::fs::read(fixture(
        "libreoffice-core/sc/qa/unit/data/xls/embedded-chart.xls",
    ))
    .unwrap();
    let result = convert(&bytes, FileFormat::Xlsx, &Options::new()).unwrap();
    let p = open(&result.output);
    let chart = xml(&p, "/xl/charts/chart1.xml");
    assert!(chart.contains("<c:barDir val=\"col\""));
    assert!(chart.contains("<c:f>") && chart.contains("<c:numCache>"));
    assert!(xml(&p, "/xl/drawings/drawing2.xml").contains("<xdr:twoCellAnchor"));
}

#[test]
fn omitted_scenarios_and_sparklines_have_findings() {
    let mut writer = litchi_xls::Builder::new();
    let sheet = writer.add_worksheet("Budget").unwrap();
    writer
        .set_scenario_manager(
            sheet,
            litchi_xls::ScenarioManager::new(vec![litchi_xls::Scenario::new(
                "Forecast",
                vec![litchi_xls::ScenarioCell::new(0, 0, "42")],
            )]),
        )
        .unwrap();
    let book = writer.build().unwrap();
    let result = litchi_convert::sheet::xls_to_xlsx(&book, &Options::new()).unwrap();
    assert!(
        result
            .report
            .findings()
            .iter()
            .any(|f| f.category == Category::Scenarios)
    );
    let bytes = std::fs::read(fixture("ooxml/xlsx/Sparklines.xlsx")).unwrap();
    let result = convert(&bytes, FileFormat::Xls, &Options::new()).unwrap();
    assert!(
        result
            .report
            .findings()
            .iter()
            .any(|f| f.category == Category::Sparklines)
    );
}

#[test]
fn threaded_conversations_have_a_loss_even_with_a_legacy_note() {
    let source = std::fs::read(fixture("poi/test-data/spreadsheet/right-to-left.xlsx")).unwrap();
    let converted = convert(&source, FileFormat::Xls, &Options::new()).unwrap();
    assert!(
        converted
            .report
            .findings()
            .iter()
            .any(|f| f.category == Category::Comments && f.reason == Reason::ThreadedConversation)
    );
}

#[test]
fn data_bar_value_visibility_matches_excel_twins() {
    use litchi_xlsx::conditional_formatting::{
        Direction, Payload, Source, parse_conditional_formattings,
    };
    use std::collections::BTreeMap;
    for (stem, xls_sheet, xlsx_sheet, count) in [
        ("microsoft-office/excel/excel-conditional-drawings", 1, 1, 1),
        (
            "poi/test-data/spreadsheet/ConditionalFormattingSamples",
            11,
            13,
            5,
        ),
    ] {
        let bars = |package: &OpcPackage, sheet: usize| {
            let mut values = BTreeMap::new();
            let name = format!("/xl/worksheets/sheet{sheet}.xml");
            for group in parse_conditional_formattings(part(package, &name), 4096).unwrap() {
                for rule in group.rules {
                    if let Some(Payload::DataBar(bar)) = rule.payload {
                        for range in &group.ranges {
                            let entry = values
                                .entry(range.as_str().to_owned())
                                .or_insert((true, false));
                            if rule.source == Source::Core {
                                entry.0 = bar.show_value;
                            }
                            if bar.direction == Direction::RightToLeft {
                                entry.1 = true;
                            }
                        }
                    }
                }
            }
            values
        };
        let source = std::fs::read(fixture(&format!("{stem}.xls"))).unwrap();
        let twin = open(&std::fs::read(fixture(&format!("{stem}.xlsx"))).unwrap());
        let result = convert(&source, FileFormat::Xlsx, &Options::new()).unwrap();
        let expected = bars(&twin, xlsx_sheet);
        assert_eq!(expected.len(), count);
        assert_eq!(bars(&open(&result.output), xls_sheet), expected);
    }
}

#[test]
fn an_unreadable_project_does_not_hide_the_worksheet() {
    let source = std::fs::read(fixture("microsoft-office/excel/excel-recorded-macro.xls")).unwrap();
    let mut original = litchi_cfb::OleFile::open(Cursor::new(source), Default::default()).unwrap();
    let mut writer = litchi_cfb::writer::OleWriter::new();
    writer
        .create_stream_owned(&["Workbook"], original.open_stream(&["Workbook"]).unwrap())
        .unwrap();
    writer
        .create_stream(&["_VBA_PROJECT_CUR"], b"not a storage")
        .unwrap();
    let mut input = Cursor::new(Vec::new());
    writer.write_to(&mut input).unwrap();
    let result = convert(
        input.get_ref(),
        FileFormat::Xlsx,
        &Options::new().xlsm(true),
    )
    .unwrap();
    assert!(
        result
            .report
            .findings()
            .iter()
            .any(|f| f.category == Category::Macros
                && f.severity == litchi_convert::Severity::Dropped
                && f.reason == Reason::UnreadableSource)
    );
    let output = open(&result.output);
    assert!(xml(&output, "/xl/worksheets/sheet1.xml").contains("<sheetData>"));
    assert!(
        output
            .get_part(&PackURI::new("/xl/vbaProject.bin").unwrap())
            .is_err()
    );
}

/// Edit equal-length BIFF record payloads, retaining the worksheet offsets.
fn edited_records(source: &[u8], mut edit: impl FnMut(u16, &mut [u8])) -> Vec<u8> {
    let mut original = litchi_cfb::OleFile::open(Cursor::new(source), Default::default()).unwrap();
    let mut stream = original.open_stream(&["Workbook"]).unwrap();
    let mut remaining = stream.as_mut_slice();
    while remaining.len() >= 4 {
        let kind = u16::from_le_bytes([remaining[0], remaining[1]]);
        let len = usize::from(u16::from_le_bytes([remaining[2], remaining[3]]));
        let (body, tail) = remaining[4..].split_at_mut(len);
        edit(kind, body);
        remaining = tail;
    }
    let mut writer = litchi_cfb::writer::OleWriter::new();
    writer.create_stream_owned(&["Workbook"], stream).unwrap();
    let mut out = Cursor::new(Vec::new());
    writer.write_to(&mut out).unwrap();
    out.into_inner()
}

#[test]
fn crossings_use_the_other_axis_and_log_coordinates_are_linearized() {
    let input = std::fs::read(fixture(
        "microsoft-office/excel/excel-values-formulas-chart.xls",
    ))
    .unwrap();
    for maximum in [false, true] {
        let bytes = edited_records(&input, |k, b| match k {
            0x101f => {
                for (slot, value) in [-1.0_f64, 3.0, 1.0, 0.1, 2.0].iter().enumerate() {
                    b[slot * 8..slot * 8 + 8].copy_from_slice(&value.to_le_bytes());
                }
                b[40..42]
                    .copy_from_slice(&(0x20u16 | if maximum { 0x80 } else { 0 }).to_le_bytes());
            },
            0x1020 => b.copy_from_slice(&[3, 0, 2, 0, 3, 0, 4, 0]),
            _ => {},
        });
        let result = convert(&bytes, FileFormat::Xlsx, &Options::new()).unwrap();
        let p = open(&result.output);
        let chart = xml(&p, "/xl/charts/chart1.xml");
        let axis = |tag: &str| {
            chart
                .split_once(&format!("<c:{tag}>"))
                .unwrap()
                .1
                .split_once(&format!("</c:{tag}>"))
                .unwrap()
                .0
        };
        let cat = axis("catAx");
        let val = axis("valAx");
        assert!(cat.contains(if maximum {
            "<c:crosses val=\"max\""
        } else {
            "<c:crossesAt val=\"100\""
        }));
        assert!(cat.contains("<c:orientation val=\"maxMin\""));
        assert!(
            val.contains("<c:crossesAt val=\"3\"")
                && val.contains("<c:crossBetween val=\"midCat\"")
        );
        assert!(val.contains("<c:min val=\"0.1\"") && val.contains("<c:max val=\"1000\""));
    }
}

#[test]
fn non_solid_officeart_paint_is_reported_only_on_the_affected_shape() {
    let input = std::fs::read(fixture(
        "microsoft-office/excel/excel-conditional-drawings.xls",
    ))
    .unwrap();
    for (property, value, replacement) in [
        (0x0181_u16, 0x826015_u32, 0x0180_u16),
        (0x01c0, 0x332404, 0x01ce),
    ] {
        let mut patched = false;
        let bytes = edited_records(&input, |k, b| {
            if k != 0x00ec {
                return;
            }
            let old = [property.to_le_bytes().as_slice(), &value.to_le_bytes()].concat();
            if let Some(at) = b.windows(6).position(|w| w == old) {
                b[at..at + 2].copy_from_slice(&replacement.to_le_bytes());
                b[at + 2..at + 6].copy_from_slice(&1_u32.to_le_bytes());
                patched = true;
            }
        });
        assert!(patched);
        let result = convert(&bytes, FileFormat::Xlsx, &Options::new()).unwrap();
        assert_eq!(
            result
                .report
                .findings()
                .iter()
                .filter(|f| f.category == Category::Shapes && f.reason == Reason::Approximated)
                .count(),
            1
        );
    }
}

#[test]
fn automatic_and_ninched_bar_colors_have_distinct_outcomes() {
    let input = std::fs::read(fixture(
        "microsoft-office/excel/excel-conditional-drawings.xls",
    ))
    .unwrap();
    for kind in [0_u32, 4] {
        let bytes = edited_records(&input, |k, b| {
            if k == 0x087a && b[12] == 4 {
                let offset = b.len() - 22;
                assert_eq!(&b[offset..offset + 4], &2_u32.to_le_bytes());
                b[offset..offset + 4].copy_from_slice(&kind.to_le_bytes());
            }
        });
        let result = convert(&bytes, FileFormat::Xlsx, &Options::new()).unwrap();
        let p = open(&result.output);
        let s = xml(&p, "/xl/worksheets/sheet1.xml");
        if kind == 0 {
            assert!(s.contains("<color auto=\"1\"/>") && s.contains("<x14:fillColor auto=\"1\"/>"));
        } else {
            assert!(!s.contains("type=\"dataBar\""));
            assert!(
                result
                    .report
                    .findings()
                    .iter()
                    .any(|f| f.category == Category::ConditionalFormatting
                        && f.reason == Reason::NotRepresentable)
            );
        }
    }
}

#[test]
fn the_biff_target_reports_each_unwritten_visual_rule_at_its_range() {
    let input = std::fs::read(fixture(
        "microsoft-office/excel/excel-conditional-drawings.xlsx",
    ))
    .unwrap();
    let result = convert(&input, FileFormat::Xls, &Options::new()).unwrap();
    let bars = result
        .report
        .findings()
        .iter()
        .filter(|f| {
            f.category == Category::ConditionalFormatting
                && matches!(
                    f.location,
                    litchi_convert::Location::Range {
                        sheet: 0,
                        first_row: 2,
                        last_row: 7,
                        first_column: 1,
                        last_column: 1
                    }
                )
        })
        .collect::<Vec<_>>();
    assert_eq!(bars.len(), 1);
    assert_eq!(bars[0].severity, litchi_convert::Severity::Dropped);
    assert_eq!(bars[0].reason, Reason::NotYetSupported);
}

#[test]
fn xlsb_embedded_charts_keep_their_data_with_findings_for_each_object() {
    let input = std::fs::read(fixture("ole/xls/WithThreeCharts.xls")).unwrap();
    let result = convert(&input, FileFormat::Xlsb, &Options::new()).unwrap();
    let charts: Vec<_> = result
        .report
        .findings()
        .iter()
        .filter(|f| f.category == Category::Charts)
        .collect();
    assert_eq!(result.report.converted(Category::Charts), 3);
    assert!(
        charts
            .iter()
            .all(|f| f.severity == litchi_convert::Severity::Degraded)
    );
    let binary = litchi_xlsb::Package::from_bytes(&result.output).unwrap();
    let book = binary.workbook().unwrap();
    let xlsx = open(
        &convert(&input, FileFormat::Xlsx, &Options::new())
            .unwrap()
            .output,
    );
    let published = (0..3)
        .flat_map(|i| book.drawing_charts(i).unwrap())
        .collect::<Vec<_>>();
    assert_eq!(published.len(), 3);
    for (i, chart) in published.iter().enumerate() {
        assert_eq!(
            chart.xml,
            part(&xlsx, &format!("/xl/charts/chart{}.xml", i + 1))
        );
    }
    let locations: std::collections::BTreeSet<_> = charts.iter().map(|f| f.location).collect();
    assert_eq!(locations.len(), 3);
    assert!(
        locations
            .iter()
            .all(|l| matches!(l, litchi_convert::Location::SheetObject { .. }))
    );
}

#[test]
fn deep_bar_charts_keep_negative_elevation_and_the_series_axis() {
    let input = std::fs::read(fixture("microsoft-office/excel/excel-chart-families.xls")).unwrap();
    let bytes = edited_records(&input, |kind, data| {
        if kind == 0x103a {
            data[2..4].copy_from_slice(&(-30_i16).to_le_bytes());
            data[12] &= !2;
        }
    });
    let out = convert(&bytes, FileFormat::Xlsx, &Options::new()).unwrap();
    let opc = open(&out.output);
    let bar = opc
        .iter_parts()
        .filter(|p| p.content_type().ends_with(".chart+xml"))
        .map(|p| opc.get_part(p.partname()).unwrap())
        .find(|p| {
            std::str::from_utf8(p.blob())
                .unwrap()
                .contains("<c:bar3DChart>")
        })
        .unwrap();
    let xml = std::str::from_utf8(bar.blob()).unwrap();
    let group = xml
        .split_once("<c:bar3DChart>")
        .unwrap()
        .1
        .split_once("</c:bar3DChart>")
        .unwrap()
        .0;
    assert!(group.contains("<c:grouping val=\"standard\""));
    assert_eq!(group.matches("<c:axId").count(), 3);
    assert!(xml.contains("<c:serAx>") && xml.contains("<c:rotX val=\"-30\""));
    use litchi_xlsx::authoring::chart::{Limits, reader};
    assert_eq!(
        reader::read(bar.blob(), &Limits::DEFAULT)
            .unwrap()
            .view_3d
            .unwrap()
            .elevation(),
        Some(-30)
    );
}

#[test]
fn cfvo_formulas_accept_absolute_axes_and_refuse_relative_or_cross_sheet_operands() {
    use litchi_xls::sheet_features::{
        Area,
        edit::{Format, FormatRule, Threshold},
    };
    let input = std::fs::read(fixture(
        "microsoft-office/excel/excel-values-formulas-chart.xls",
    ))
    .unwrap();
    let source = litchi_xls::Package::from_bytes(&input).unwrap();
    let mut edit = source.edit_sheet_features().unwrap();
    let formula = |tokens: Vec<u8>| Threshold {
        kind: 7,
        formula: Some(tokens),
        number: None,
    };
    let bar = |minimum, maximum| Format {
        ranges: vec![Area::new(4, 4, 5, 4)],
        rule: FormatRule::DataBar {
            min: formula(minimum),
            max: formula(maximum),
            color: 0x559944,
            min_length: 0,
            max_length: 100,
            show_value: true,
        },
        style: Default::default(),
        stop_if_true: false,
    };
    let absolute = vec![0x44, 3, 0, 3, 0];
    for invalid in [
        vec![0x2c, 0xff, 0xff, 0xff, 0xc0],
        vec![0x44, 0, 0, 0, 0x80],
        vec![0x3a, 0, 0, 1, 0, 1, 0],
        vec![0x45, 0, 0, 1, 0, 0, 0, 1, 0],
    ] {
        assert!(edit.add_format(1, &bar(invalid, absolute.clone())).is_err());
    }
    edit.add_format(1, &bar(absolute, vec![0x4c, 1, 0, 1, 0]))
        .unwrap();
    let book = edit.commit().unwrap().into_package();
    let out = litchi_convert::sheet::xls_to_xlsx(&book, &Options::new()).unwrap();
    let opc = out.output.into_plain_opc();
    let xml = xml(&opc, "/xl/worksheets/sheet2.xml");
    for value in ["$D$4", "$B$2"] {
        assert!(
            xml.contains(&format!("<cfvo type=\"formula\" val=\"{value}\"/>")),
            "{value}"
        );
        assert!(xml.contains(&format!("<xm:f>{value}</xm:f>")));
    }
}

#[test]
fn equal_marker_coordinates_survive_in_two_cell_anchors() {
    let source = std::fs::read(fixture(
        "microsoft-office/excel/excel-conditional-drawings.xls",
    ))
    .unwrap();
    for vertical in [false, true] {
        let mut count = 0;
        let bytes = edited_records(&source, |kind, body| {
            if kind != 0xec {
                return;
            }
            let header = [0, 0, 0x10, 0xf0, 18, 0, 0, 0];
            let positions: Vec<_> = body
                .windows(header.len())
                .enumerate()
                .filter(|(_, w)| *w == header)
                .map(|(i, _)| i + 8)
                .collect();
            for at in positions {
                let start = at + if vertical { 2 } else { 6 };
                body.copy_within(start..start + 4, start + 8);
                count += 1;
            }
        });
        assert_eq!(count, 2);
        let result = convert(&bytes, FileFormat::Xlsx, &Options::new()).unwrap();
        assert_eq!(
            (
                result.report.converted(Category::Shapes),
                result.report.converted(Category::Images)
            ),
            (1, 1)
        );
        let opc = open(&result.output);
        for anchor in xml(&opc, "/xl/drawings/drawing1.xml")
            .split("<xdr:twoCellAnchor")
            .skip(1)
        {
            let fields = |marker: &str| {
                let s = anchor.split_once(&format!("<xdr:{marker}>")).unwrap().1;
                let tag = if vertical { "col" } else { "row" };
                let coord = s
                    .split_once(&format!("<xdr:{tag}>"))
                    .unwrap()
                    .1
                    .split('<')
                    .next()
                    .unwrap();
                let offset = s
                    .split_once(&format!("<xdr:{tag}Off>"))
                    .unwrap()
                    .1
                    .split('<')
                    .next()
                    .unwrap();
                (coord, offset)
            };
            assert_eq!(fields("from"), fields("to"));
        }
    }
}

#[test]
fn chart_sheet_properties_without_the_reserved_tail_retain_the_chart() {
    let bytes = std::fs::read(fixture(
        "microsoft-office/excel/excel-values-formulas-chart.xls",
    ))
    .unwrap();
    let mut ole = litchi_cfb::OleFile::open(Cursor::new(bytes), Default::default()).unwrap();
    let stream = ole.open_stream(&["Workbook"]).unwrap();
    let mut bounds = Vec::new();
    let mut props = None;
    let mut at = 0;
    while at + 4 <= stream.len() {
        let kind = u16::from_le_bytes([stream[at], stream[at + 1]]);
        let len = u16::from_le_bytes([stream[at + 2], stream[at + 3]]);
        if kind == 0x0085 {
            bounds.push(at + 4);
        }
        if kind == 0x1044 {
            assert_eq!(len, 4);
            props = Some(at);
        }
        at += 4 + usize::from(len);
    }
    let pos = props.unwrap();
    for len in [3u16, 2] {
        let n = 4 - usize::from(len);
        let mut data = stream.clone();
        for &i in &bounds {
            let start = u32::from_le_bytes(data[i..i + 4].try_into().unwrap());
            if start as usize > pos {
                data[i..i + 4].copy_from_slice(&(start - n as u32).to_le_bytes());
            }
        }
        data[pos + 2..pos + 4].copy_from_slice(&len.to_le_bytes());
        data.drain(pos + 8 - n..pos + 8);
        let mut writer = litchi_cfb::writer::OleWriter::new();
        writer.create_stream_owned(&["Workbook"], data).unwrap();
        let mut input = Cursor::new(Vec::new());
        writer.write_to(&mut input).unwrap();
        let book = litchi_xls::Package::from_bytes(input.get_ref()).unwrap();
        if len == 2 {
            assert!(book.sheet_charts(0).is_err());
            continue;
        }
        let defect = litchi_xls::WorkbookDefect::ChartPropertiesPadding;
        assert_eq!(book.workbook().tolerance_report().unwrap().count(defect), 0);
        assert_eq!(book.sheet_charts(0).unwrap().len(), 1);
        let result = litchi_convert::sheet::xls_to_xlsx(&book, &Options::new()).unwrap();
        assert_eq!(result.report.converted(Category::Charts), 1);
        assert!(
            result
                .report
                .findings()
                .iter()
                .all(|f| f.category != Category::SheetKinds)
        );
        assert_eq!(book.workbook().tolerance_report().unwrap().count(defect), 1);
        assert_eq!(book.to_bytes().unwrap(), *input.get_ref());
    }
}

#[test]
fn builtins_keep_their_formula_spelling_through_xlsb() {
    let source = std::fs::read(fixture("biff8/workbook-builtins.xlsx")).unwrap();
    let strict = Options::new().on_loss(litchi_convert::OnLoss::Fail);
    let binary = convert(&source, FileFormat::Xlsb, &strict).unwrap();
    let native = litchi_xlsb::workbook::Workbook::new(Cursor::new(&binary.output)).unwrap();
    let entries = native.defined_name_entries().unwrap();
    assert_eq!(entries.len(), 14);
    for (name, entry) in native.defined_names().iter().zip(&entries) {
        assert!(entry.built_in);
        assert_eq!(*name, entry.name);
        assert!(!name.starts_with("_xlnm."));
    }
    let restored = convert(&binary.output, FileFormat::Xlsx, &strict).unwrap();
    let package = open(&restored.output);
    let sheet = xml(&package, "/xl/worksheets/sheet1.xml");
    for name in [
        "Consolidate_Area",
        "Auto_Open",
        "Auto_Close",
        "Extract",
        "Database",
        "Criteria",
        "Print_Area",
        "Print_Titles",
        "Recorder",
        "Data_Form",
        "Auto_Activate",
        "Auto_Deactivate",
        "Sheet_Title",
        "_FilterDatabase",
    ] {
        assert!(
            sheet.contains(&format!("ROWS(_xlnm.{name})")),
            "{name}: {sheet}"
        );
    }
}

#[test]
fn indexed_workbook_and_builtin_names_keep_their_bindings_in_xlsx() {
    let strict = Options::new().on_loss(litchi_convert::OnLoss::Fail);
    let result = convert(
        &std::fs::read(fixture("biff8/shadowed-workbook-name.xls")).unwrap(),
        FileFormat::Xlsx,
        &strict,
    )
    .unwrap();
    let package = open(&result.output);
    let book = xml(&package, "/xl/workbook.xml");
    let sheet = xml(&package, "/xl/worksheets/sheet1.xml");
    assert!(book.contains("name=\"SalesProjectionX\" localSheetId=\"0\">6"));
    assert!(book.contains("name=\"SalesProjectionX\">13"));
    assert!(book.contains(
        "name=\"_Workbook_Name1\" localSheetId=\"1\" hidden=\"1\">SalesProjectionX</definedName>"
    ));
    for expr in [
        "Other!_Workbook_Name1+1</f>",
        "&gt;Other!_Workbook_Name1</formula>",
        ">Other!_Workbook_Name1</formula1>",
    ] {
        assert!(sheet.contains(expr), "{sheet}");
    }
    // A live alias needs a sheet on which the global spelling is visible.
    let source = std::fs::read(fixture("biff8/shadowed-workbook-name.xls")).unwrap();
    let package = litchi_xls::Package::from_bytes(&source).unwrap();
    let mut edit = package.edit_sheet_features().unwrap();
    edit.add_defined_name("SalesProjectionX", "25", Some(1))
        .unwrap();
    let all_shadowed = edit.commit().unwrap().into_package().to_bytes().unwrap();
    let renamed = convert(&all_shadowed, FileFormat::Xlsx, &Options::new()).unwrap();
    assert!(
        renamed
            .report
            .findings()
            .iter()
            .any(|f| f.category == Category::DefinedNames && f.reason == Reason::Approximated)
    );
    let package = open(&renamed.output);
    assert!(
        xml(&package, "/xl/workbook.xml").contains("name=\"_Workbook_Name1\">13</definedName>")
    );
    assert!(xml(&package, "/xl/worksheets/sheet1.xml").contains("<f>_Workbook_Name1+1</f>"));
    assert!(matches!(convert(&all_shadowed, FileFormat::Xlsx, &strict),
        Err(litchi_convert::Error::LossRefused { finding }) if finding.category == Category::DefinedNames));

    let source = std::fs::read(fixture("biff8/builtin-and-user-name.xls")).unwrap();
    // Excel cannot open the two declarations under the same spelling.
    // Strict export must disclose the rename before publishing anything.
    assert!(matches!(convert(&source, FileFormat::Xlsx, &strict),
        Err(litchi_convert::Error::LossRefused { finding })
            if finding.category == Category::DefinedNames && finding.reason == Reason::Approximated));
    let result = convert(&source, FileFormat::Xlsx, &Options::new()).unwrap();
    let package = open(&result.output);
    let sheet = xml(&package, "/xl/worksheets/sheet1.xml");
    assert!(sheet.contains("_xlnm.Criteria+1</f>"), "{sheet}");
}

#[test]
fn disjoint_ranges_use_the_same_origin_for_rule_data_and_formulas() {
    let result = convert(
        &std::fs::read(fixture("biff8/unordered-rule-ranges.xls")).unwrap(),
        FileFormat::Xlsx,
        &Options::new().on_loss(litchi_convert::OnLoss::Fail),
    )
    .unwrap();
    let package = open(&result.output);
    let sheet = xml(&package, "/xl/worksheets/sheet1.xml");
    for item in [
        "sqref=\"B3:B4 D6:E8\"",
        "<formula>A2&gt;Rate",
        "<formula>$B3&lt;19",
        "<formula1>A2+Rate",
        "<formula2>$B3+25",
    ] {
        assert!(sheet.contains(item), "{item} in {sheet}");
    }
}

#[test]
fn crossed_rule_ranges_keep_their_biff_grid_reference() {
    let input = std::fs::read(fixture("biff8/crossed-rule-ranges.xls")).unwrap();
    let result = convert(
        &input,
        FileFormat::Xlsx,
        &Options::new().on_loss(litchi_convert::OnLoss::Fail),
    )
    .unwrap();
    let package = open(&result.output);
    let sheet = xml(&package, "/xl/worksheets/sheet1.xml");
    for item in [
        "sqref=\"A6:B8 D3:D4\"",
        // The conditional format counts from A3, the corner around both
        // ranges; the validation counts from its first range.
        "<formula>IV2&gt;Rate",
        "<formula>$B3&lt;19",
        "<formula1>IV5+Rate",
        "<formula2>$B6+25",
    ] {
        assert!(sheet.contains(item), "{item} in {sheet}");
    }
}

#[test]
fn a_comma_inside_an_explicit_list_item_is_a_validation_loss() {
    let input = std::fs::read(fixture("biff8/comma-list-item.xls")).unwrap();
    let result = convert(&input, FileFormat::Xlsx, &Options::new()).unwrap();
    assert!(
        result
            .report
            .findings()
            .iter()
            .any(|f| f.category == Category::DataValidation)
    );
    let package = open(&result.output);
    assert!(!xml(&package, "/xl/worksheets/sheet1.xml").contains("<dataValidation "));
    assert!(
        matches!(convert(&input, FileFormat::Xlsx, &Options::new().on_loss(litchi_convert::OnLoss::Fail)),
                     Err(litchi_convert::Error::LossRefused { finding }) if finding.category == Category::DataValidation)
    );
}

#[test]
fn rules_on_one_range_share_one_conditional_formatting_element() {
    let result = convert(
        &std::fs::read(fixture("biff8/shared-conditional-range.xls")).unwrap(),
        FileFormat::Xlsx,
        &Options::new().on_loss(litchi_convert::OnLoss::Fail),
    )
    .unwrap();
    let package = open(&result.output);
    let sheet = xml(&package, "/xl/worksheets/sheet1.xml");
    assert_eq!(
        sheet
            .matches("<conditionalFormatting sqref=\"D6:E8\">")
            .count(),
        1
    );
    let (_, group) = sheet.split_once("<conditionalFormatting ").unwrap();
    let (rules, _) = group.split_once("</conditionalFormatting>").unwrap();
    assert!(rules.contains("priority=\"1\"") && rules.contains("priority=\"2\""));
    assert!(rules.contains("C5&gt;4") && rules.contains("$B6&lt;19"));
}

#[test]
fn formula_xml_preserves_carriage_returns_inside_validation_items() {
    let input = std::fs::read(fixture("biff8/comma-list-item.xls")).unwrap();
    let input = edited_records(&input, |kind, body| {
        if kind == 0x1be {
            let start = body.windows(12).position(|w| w == b"New York, NY").unwrap();
            body[start + 8] = b'\r';
        }
    });
    let result = convert(
        &input,
        FileFormat::Xlsx,
        &Options::new().on_loss(litchi_convert::OnLoss::Fail),
    )
    .unwrap();
    let package = open(&result.output);
    assert!(xml(&package, "/xl/worksheets/sheet1.xml").contains("New York&#13; NY,Boston"));
    let reopened = litchi_xlsx::Package::from_bytes(&result.output).unwrap();
    let workbook = reopened.workbook_ref();
    let sheet = workbook.sheets().next().unwrap();
    sheet.protection().unwrap();
    let rules = sheet.data_validations().unwrap();
    assert!(matches!(
        rules[0].validations()[0].formula1().unwrap(),
        litchi_xlsx::data_validation::ListSource::Formula(formula) if formula.as_str() == "\"New York\r NY,Boston\""
    ));
}

#[test]
fn disjoint_validation_and_conditional_formulas_use_individual_wrap_origins() {
    let input = std::fs::read(fixture("biff8/unordered-rule-ranges.xls")).unwrap();
    for (ranges, box_range, operand, first, cf, dv) in [
        (
            [65534, 65534, 2, 2, 5, 5, 5, 5],
            [5, 65534, 2, 5],
            [2, 0, 1, 128],
            "C65535",
            "$B8",
            "$B8",
        ),
        (
            [2, 2, 254, 254, 5, 5, 5, 5],
            [2, 5, 5, 254],
            [1, 0, 2, 64],
            "IU3",
            "H$2",
            "H$2",
        ),
    ] {
        let input = edited_records(&input, |kind, body| {
            if !matches!(kind, 0x1b0 | 0x1b1 | 0x1be) {
                return;
            }
            let words = |values: &[u16]| {
                values
                    .iter()
                    .flat_map(|v| v.to_le_bytes())
                    .collect::<Vec<_>>()
            };
            let mut replace = |old: &[u8], new: &[u8]| {
                while let Some(i) = body.windows(old.len()).position(|v| v == old) {
                    body[i..i + old.len()].copy_from_slice(new);
                }
            };
            replace(&words(&[5, 7, 3, 4, 2, 3, 1, 1]), &words(&ranges));
            if kind == 0x1b0 {
                replace(&words(&[2, 7, 1, 4]), &words(&box_range));
            }
            replace(&[255, 255, 255, 192], &operand);
        });
        let out = convert(
            &input,
            FileFormat::Xlsx,
            &Options::new().on_loss(litchi_convert::OnLoss::Fail),
        )
        .unwrap();
        let pkg = open(&out.output);
        let sheet = xml(&pkg, "/xl/worksheets/sheet1.xml");
        for expected in [
            format!("sqref=\"{first}\""),
            "sqref=\"F6\"".into(),
            format!("<formula>{cf}&gt;Rate"),
            format!("<formula1>{dv}+Rate"),
        ] {
            assert!(sheet.contains(&expected), "{expected} in {sheet}");
        }
    }
}

#[test]
fn chart_namex_preserves_a_live_workbook_series_under_a_local_shadow() {
    let source = std::fs::read(fixture("ole/xls/SimpleChart.xls")).unwrap();
    let package = litchi_xls::Package::from_bytes(&source).unwrap();
    let ordinal = package.reader_ref().unwrap().defined_name_records().len() as u32 + 1;
    let mut edit = package.edit_sheet_features().unwrap();
    edit.add_defined_name("GrowthRate", "Sheet1!$B$1:$B$25", None)
        .unwrap();
    edit.add_defined_name("GrowthRate", "Sheet1!$A$1:$A$25", Some(0))
        .unwrap();
    let bytes = edit.commit().unwrap().into_package().to_bytes().unwrap();
    let input = edited_records(&bytes, |kind, body| {
        if kind == 0x1051 && body[0] == 1 {
            assert_eq!(body.len(), 19);
            body[8] = 0x39; // Internal PtgNameX using the existing XTI.
            body[11..15].copy_from_slice(&ordinal.to_le_bytes());
            body[15..19].copy_from_slice(&[0x19, 0x40, 0, 0]); // PtgAttrSpace
        }
    });
    let out = convert(&input, FileFormat::Xlsx, &Options::new()).unwrap();
    let package = open(&out.output);
    assert!(xml(&package, "/xl/charts/chart1.xml").contains("<c:f>GrowthRate</c:f>"));
}

#[test]
fn xlsb_indexed_builtin_uses_its_declared_scope_on_export() {
    use litchi_core::sheet::CellValue;
    use litchi_xlsb::{
        builder::{Builder, Worksheet},
        formula::ParsedFormula,
        named_ranges::Definition,
    };
    let mut book = Builder::new();
    for (scope, value) in [(None, 13), (Some(0), 6)] {
        book.add_builtin_named_range(
            Definition::new("Criteria".into(), scope).with_formula(vec![0x1e, value, 0]),
        );
    }
    let mut sheet = Worksheet::new("First".to_owned());
    sheet.set_cell_formula_binary(
        0,
        0,
        CellValue::Float(13.),
        ParsedFormula {
            rgce: vec![0x43, 1, 0, 0, 0],
            rgcb: vec![],
        },
        false,
        0,
    );
    book.add_worksheet(sheet);
    book.add_worksheet(Worksheet::new("Other".to_owned()));
    let input = book.build().unwrap().to_bytes().unwrap();
    let out = convert(
        &input,
        FileFormat::Xlsx,
        &Options::new().on_loss(litchi_convert::OnLoss::Fail),
    )
    .unwrap();
    let package = open(&out.output);
    assert!(xml(&package, "/xl/worksheets/sheet1.xml").contains("<f>Other!_Workbook_Name1</f>"));
    assert!(
        xml(&package, "/xl/workbook.xml").contains("hidden=\"1\">_xlnm.Criteria</definedName>")
    );
}

#[test]
fn xlsb_inline_choices_reach_the_classic_validation_operand() {
    use litchi_xlsx::authoring as x;
    let mut sheet = x::Sheet::new("Choices");
    let choices = ["Yes,No", "001", "ab\rcd,xx"];
    for (row, list) in choices.iter().enumerate() {
        sheet.validations.push(x::Validation {
            ranges: vec![x::Range::new(row as u32, 0, row as u32, 0)],
            kind: x::DvKind::List,
            formula1: Some(litchi_sheet::formula::Expr::Text((*list).into())),
            ..Default::default()
        });
    }
    let mut book = x::Workbook::default();
    book.sheets.push(sheet);
    let input = x::write(&book, &x::Options::default()).unwrap();
    let strict = Options::new().on_loss(litchi_convert::OnLoss::Fail);
    let binary = convert(&input, FileFormat::Xlsb, &strict).unwrap();
    let package = litchi_xlsb::Package::from_bytes(&binary.output).unwrap();
    let workbook = package.workbook().unwrap();
    let sheet = workbook.worksheet(0).unwrap();
    assert_eq!(sheet.data_validations().len(), choices.len());
    for (validation, list) in sheet.data_validations().iter().zip(choices) {
        let operand = &validation.formula1_binary.as_ref().unwrap().rgce;
        assert_eq!(operand[0], 0x17);
        assert_eq!(
            operand[3..],
            list.encode_utf16()
                .flat_map(u16::to_le_bytes)
                .collect::<Vec<_>>()
        );
    }
    let roundtrip = convert(&binary.output, FileFormat::Xlsx, &strict).unwrap();
    let out = open(&roundtrip.output);
    let worksheet = xml(&out, "/xl/worksheets/sheet1.xml");
    for list in ["Yes,No", "001", "ab&#13;cd,xx"] {
        assert!(worksheet.contains(list), "{worksheet}");
    }
}

#[test]
fn edited_xls_chart_titles_reach_xlsx_and_xlsb() {
    use litchi_convert::{Error, OnLoss};
    let bytes = std::fs::read(fixture("poi/test-data/spreadsheet/50939.xls")).unwrap();
    let source = litchi_xls::Package::from_bytes(&bytes).unwrap();
    let mut edit = source.edit_sheet_features().unwrap();
    let location = &source.sheet_charts(1).unwrap()[0].location;
    edit.set_chart_title(location, "Weekly totals").unwrap();
    let commit = edit.commit().unwrap();
    let input = commit.patch().after();
    let xlsx = convert(input, FileFormat::Xlsx, &Options::new()).unwrap();
    let package = open(&xlsx.output);
    assert!(xml(&package, "/xl/charts/chart1.xml").contains("<a:t>Weekly totals</a:t>"));
    let xlsb = convert(input, FileFormat::Xlsb, &Options::new()).unwrap();
    assert!(
        xlsb.report
            .findings()
            .iter()
            .any(|f| f.category == Category::Charts)
    );
    let binary = litchi_xlsb::Package::from_bytes(&xlsb.output).unwrap();
    let out = binary.workbook().unwrap();
    assert_eq!(
        out.drawing_charts(1).unwrap()[0].xml,
        part(&package, "/xl/charts/chart1.xml")
    );
    assert!(matches!(
        convert(
            input,
            FileFormat::Xlsb,
            &Options::new().on_loss(OnLoss::Fail)
        ),
        Err(Error::LossRefused { .. })
    ));
}

#[test]
fn edited_xls_picture_anchor_preserves_markers_in_xlsx_and_reports_xlsb_loss() {
    use litchi_convert::{Error, OnLoss};
    use litchi_xls::{AnchorBehavior, Package, sheet_features::FeatureSet};
    let input = std::fs::read(fixture("ole/xls/SimpleWithImages.xls")).unwrap();
    let source = Package::from_bytes(&input).unwrap();
    let pictures = source
        .sheet_features(0, FeatureSet::DRAWINGS)
        .unwrap()
        .drawings;
    let mut edit = source.edit_sheet_features().unwrap();
    assert!(
        edit.set_picture_anchor_behavior(
            0,
            pictures[0].shape_id,
            pictures[1].object_id,
            AnchorBehavior::Absolute
        )
        .is_err()
    );
    edit.set_picture_anchor_behavior(
        0,
        pictures[1].shape_id,
        pictures[1].object_id,
        AnchorBehavior::Absolute,
    )
    .unwrap();
    let commit = edit.commit().unwrap();
    assert_eq!(commit.diagnostics().operation_count(), 1);
    let after = commit.patch().after();
    let drawing = |bytes: &[u8]| {
        let result = convert(
            bytes,
            FileFormat::Xlsx,
            &Options::new().on_loss(OnLoss::Fail),
        )
        .unwrap();
        xml(&open(&result.output), "/xl/drawings/drawing1.xml").to_owned()
    };
    let edited = drawing(after);
    assert_eq!(edited.matches("editAs=\"absolute\"").count(), 1);
    assert_eq!(
        edited.replace("editAs=\"absolute\"", "editAs=\"oneCell\""),
        drawing(&input)
    );
    let xlsb = convert(after, FileFormat::Xlsb, &Options::new()).unwrap();
    assert_eq!(xlsb.report.converted(Category::Images), 4);
    let binary = litchi_xlsb::Package::from_bytes(&xlsb.output).unwrap();
    assert_eq!(
        binary
            .workbook()
            .unwrap()
            .drawing_elements(0)
            .unwrap()
            .len(),
        4
    );
    let opc = binary.into_opc();
    assert_eq!(xml(&opc, "/xl/drawings/drawing1.xml"), edited);
    assert!(
        matches!(convert(after, FileFormat::Xlsb, &Options::new().on_loss(OnLoss::Fail)),
        Err(Error::LossRefused { finding }) if finding.category == Category::Images)
    );
}

#[test]
fn moved_xls_notes_keep_their_text_and_address_in_both_exports() {
    use litchi_xls::{Package, sheet_features::FeatureSet};
    let input = std::fs::read(fixture("ole/xls/SimpleWithComments.xls")).unwrap();
    let source = Package::from_bytes(&input).unwrap();
    let comments = source.sheet_features(0, FeatureSet::NOTES).unwrap().notes;
    let old = comments
        .iter()
        .find(|note| (note.row, note.column) == (1, 1))
        .unwrap();
    let mut edit = source.edit_sheet_features().unwrap();
    assert!(
        edit.set_note_anchor(0, old.object_id, (0, 1), (7, 2))
            .is_err()
    );
    edit.set_note_anchor(0, old.object_id, (1, 1), (7, 2))
        .unwrap();
    let commit = edit.commit().unwrap();
    assert_eq!(commit.diagnostics().operation_count(), 1);
    let source = commit.patch().after();
    let xlsx = convert(source, FileFormat::Xlsx, &Options::new()).unwrap();
    let package = open(&xlsx.output);
    let comments = xml(&package, "/xl/comments1.xml");
    assert!(
        comments
            .split_once("ref=\"C8\"")
            .unwrap()
            .1
            .split_once("</comment>")
            .unwrap()
            .0
            .contains("second cell")
    );
    let xlsb = convert(source, FileFormat::Xlsb, &Options::new()).unwrap();
    let book = litchi_xlsb::workbook::Workbook::new(Cursor::new(xlsb.output)).unwrap();
    let grid = book.grid(0).unwrap().unwrap();
    let note = grid
        .worksheet()
        .comments()
        .iter()
        .find(|note| (note.row, note.col) == (7, 2))
        .unwrap();
    assert_eq!(note.text, old.text);
    assert_eq!(Some(&note.author), old.author.as_ref());
}

#[test]
fn xls_document_links_keep_their_sheet_location_without_an_external_relationship() {
    use litchi_xls::cell_values::Reference;
    let mut builder = litchi_xls::Builder::new();
    let index = builder.add_worksheet("Main").unwrap();
    builder.write_string(index, 0, 0, "Jump").unwrap();
    let other = builder.add_worksheet("Q4 Data").unwrap();
    builder.write_number(other, 1, 1, 42.0).unwrap();
    let book = builder.build().unwrap();
    let mut edit = book.edit_sheet_features().unwrap();
    edit.set_cell_link(
        0,
        Reference::new(0, 0).unwrap(),
        Some("#'Q4 Data'!B2"),
        Some("Open result"),
    )
    .unwrap();
    let commit = edit.commit().unwrap();
    let xls = commit.patch().after();
    for target in [FileFormat::Xlsx, FileFormat::Xlsb] {
        let result = convert(xls, target, &Options::new()).unwrap();
        assert!(
            !result
                .report
                .findings()
                .iter()
                .any(|f| f.category == Category::Hyperlinks)
        );
        let (package, worksheet) = if target == FileFormat::Xlsx {
            let package = open(&result.output);
            let sheet = xml(&package, "/xl/worksheets/sheet1.xml");
            let link = sheet
                .split_once("<hyperlink ")
                .unwrap()
                .1
                .split_once("/>")
                .unwrap()
                .0;
            assert!(
                link.contains("location=") && link.contains("Q4 Data") && link.contains("!B2"),
                "{link}"
            );
            assert!(link.contains("Open result") && !link.contains("r:id="));
            (package, "/xl/worksheets/sheet1.xml")
        } else {
            let package = litchi_xlsb::Package::from_bytes(&result.output).unwrap();
            let grid = package.workbook().unwrap().grid(0).unwrap().unwrap();
            let link = &grid.worksheet().hyperlinks()[0];
            assert!(link.r_id.is_empty());
            assert_eq!(link.location.as_deref(), Some("'Q4 Data'!B2"));
            assert_eq!(link.tooltip.as_deref(), Some("Open result"));
            (package.into_opc(), "/xl/worksheets/sheet1.bin")
        };
        assert!(
            !package
                .get_part(&PackURI::new(worksheet).unwrap())
                .unwrap()
                .rels()
                .iter()
                .any(|r| r.reltype().ends_with("/hyperlink"))
        );
    }
}

#[test]
fn xlsb_keeps_the_xls_picture_store_and_freeform_geometry_together() {
    let input = std::fs::read(fixture("spreadsheet-drawings/freeform.xls")).unwrap();
    let original = open(
        &convert(&input, FileFormat::Xlsx, &Options::new())
            .unwrap()
            .output,
    );
    let result = convert(&input, FileFormat::Xlsb, &Options::new()).unwrap();
    assert_eq!(result.report.converted(Category::Shapes), 1);
    assert_eq!(result.report.converted(Category::Images), 1);
    let target = litchi_xlsb::Package::from_bytes(&result.output).unwrap();
    let drawing = target.workbook().unwrap().drawing_elements(0).unwrap();
    assert_eq!(drawing.len(), 2);
    let opc = target.into_opc();
    for name in ["/xl/drawings/drawing1.xml", "/xl/media/image1.png"] {
        assert_eq!(part(&original, name), part(&opc, name));
    }
}

#[test]
fn ordinary_drawing_and_legacy_notes_keep_independent_sheet_relationships() {
    let bytes = std::fs::read(fixture("ole/xls/SimpleWithImages.xls")).unwrap();
    let source = litchi_xls::Package::from_bytes(&bytes).unwrap();
    let mut edit = source.edit_sheet_features().unwrap();
    edit.add_note(0, 0, 0, "Pat", "Caption").unwrap();
    let commit = edit.commit().unwrap();
    let result = convert(commit.patch().after(), FileFormat::Xlsb, &Options::new()).unwrap();
    let target = litchi_xlsb::Package::from_bytes(&result.output).unwrap();
    let book = target.workbook().unwrap();
    assert_eq!(book.drawing_elements(0).unwrap().len(), 4);
    let grid = book.grid(0).unwrap().unwrap();
    assert_eq!(grid.worksheet().comments()[0].text, "Caption");
}

#[test]
fn an_xls_first_page_number_keeps_binary_drawings_and_notes() {
    let bytes = std::fs::read(fixture("ole/xls/SimpleWithImages.xls")).unwrap();
    let source = litchi_xls::Package::from_bytes(&bytes).unwrap();
    let mut edit = source.edit_sheet_features().unwrap();
    edit.add_note(0, 0, 0, "Pat", "Caption").unwrap();
    let commit = edit.commit().unwrap();
    // SETUP stores the starting page at offset 4 and enables it with fUsePage.
    let mut setups = 0;
    let numbered = edited_records(commit.patch().after(), |kind, data| {
        if kind == 0x00A1 && data.len() >= 12 {
            data[4..6].copy_from_slice(&3_u16.to_le_bytes());
            data[10] |= 0x80;
            setups += 1;
        }
    });
    assert!(setups > 0);
    let reopened = litchi_xls::Package::from_bytes(&numbered).unwrap();
    let setup = reopened
        .reader_ref()
        .unwrap()
        .xls_worksheet(0)
        .unwrap()
        .page_setup()
        .unwrap()
        .print_setup()
        .starting_page_number();
    assert_eq!(setup, Some(3));
    let result = convert(&numbered, FileFormat::Xlsb, &Options::new()).unwrap();
    let target = litchi_xlsb::Package::from_bytes(&result.output).unwrap();
    let book = target.workbook().unwrap();
    assert_eq!(book.drawing_elements(0).unwrap().len(), 4);
    let grid = book.grid(0).unwrap().unwrap();
    assert_eq!(grid.worksheet().comments()[0].text, "Caption");
}

#[test]
fn logarithmic_xls_scales_keep_their_bounds() {
    use litchi_xls::chart::{AxisChange, PlotChange, ValueAxisChange};
    let name = "microsoft-office/excel/excel-values-formulas-chart.xls";
    let source = litchi_xls::Package::from_bytes(&std::fs::read(fixture(name)).unwrap()).unwrap();
    let location = source.sheet_charts(0).unwrap().remove(0).location;
    let mut edit = source.edit_sheet_features().unwrap();
    let scale = ValueAxisChange {
        minimum: Some(2.0),
        maximum: Some(500.0),
        ..Default::default()
    };
    let log = PlotChange::Axis(1, AxisChange::Logarithmic(true));
    edit.set_chart_plot(&location, log).unwrap();
    edit.set_chart_value_axis(&location, scale).unwrap();
    let commit = edit.commit().unwrap();
    let result = convert(commit.patch().after(), FileFormat::Xlsx, &Options::new()).unwrap();
    let package = open(&result.output);
    let chart = xml(&package, "/xl/charts/chart1.xml");
    for (tag, value) in [("logBase", "10"), ("min", "2"), ("max", "500")] {
        assert!(
            chart.contains(&format!("<c:{tag} val=\"{value}\"")),
            "{tag}"
        );
    }
}

#[test]
fn xls_value_scales_reach_binary_and_xml_drawings() {
    for (name, index) in [
        ("poi/test-data/spreadsheet/50939.xls", 1),
        ("microsoft-office/excel/excel-values-formulas-chart.xls", 0),
    ] {
        let source =
            litchi_xls::Package::from_bytes(&std::fs::read(fixture(name)).unwrap()).unwrap();
        let location = source.sheet_charts(index).unwrap().remove(0).location;
        let mut edit = source.edit_sheet_features().unwrap();
        edit.set_chart_value_axis(
            &location,
            litchi_xls::chart::ValueAxisChange {
                minimum: Some(-20.0),
                maximum: Some(140.0),
                major_unit: Some(20.0),
                minor_unit: Some(5.0),
            },
        )
        .unwrap();
        let commit = edit.commit().unwrap();
        let input = commit.patch().after();
        let xlsx = open(
            &convert(input, FileFormat::Xlsx, &Options::new())
                .unwrap()
                .output,
        );
        let result = convert(input, FileFormat::Xlsb, &Options::new()).unwrap();
        let binary = litchi_xlsb::Package::from_bytes(&result.output).unwrap();
        let charts = binary.workbook().unwrap().drawing_charts(index).unwrap();
        assert_eq!(charts.len(), 1);
        assert_eq!(charts[0].xml, part(&xlsx, "/xl/charts/chart1.xml"));
        let xml = std::str::from_utf8(&charts[0].xml).unwrap();
        for (attr, value) in [
            ("min", "-20"),
            ("max", "140"),
            ("majorUnit", "20"),
            ("minorUnit", "5"),
        ] {
            assert!(
                xml.contains(&format!("<c:{attr} val=\"{value}\"")),
                "{attr}"
            );
        }
        if index == 0 {
            assert!(
                result
                    .report
                    .findings()
                    .iter()
                    .any(|f| f.category == Category::SheetKinds)
            );
        }
    }
}

#[test]
fn binary_rule_styles_follow_priorities_when_ranges_coalesce() {
    use litchi_convert::{Error, OnLoss, Severity};
    use litchi_xls::sheet_features::{
        Area,
        edit::{Format, FormatRule, Style, compile_formula},
    };
    for future in [false, true] {
        let source = litchi_xls::Package::new().unwrap();
        let mut edit = source.edit_sheet_features().unwrap();
        for (i, fill) in [10u8, 13, 11].into_iter().enumerate() {
            edit.add_format(
                0,
                &Format {
                    ranges: vec![Area::new(0, 0, 2, 0)],
                    rule: FormatRule::CellIs {
                        operator: 5,
                        formulas: [compile_formula(&i.to_string()).unwrap(), vec![]],
                    },
                    style: Style {
                        fill: Some(fill),
                        ..Default::default()
                    },
                    stop_if_true: future,
                },
            )
            .unwrap();
        }
        if future {
            assert!(edit.set_format_priority(0, 3, 1).is_err());
        } else {
            edit.set_format_priority(0, 3, 1).unwrap();
        }
        let commit = edit.commit().unwrap();
        let bytes = commit.patch().after();
        let result = convert(bytes, FileFormat::Xlsb, &Options::new()).unwrap();
        let package = litchi_xlsb::Package::from_bytes(&result.output).unwrap();
        let held = package.edit_conditional_formats().unwrap();
        let styles = held.differential_formats().unwrap();
        let groups = held.formats(0).unwrap();
        assert_eq!(groups.len(), 1);
        let ordered = if future {
            [(0, 0xff0000), (1, 0xffff00), (2, 0x00ff00)]
        } else {
            [(2, 0x00ff00), (0, 0xff0000), (1, 0xffff00)]
        };
        assert_eq!(groups[0].rules.len(), 3);
        for (i, (rule, (expr, fill))) in groups[0].rules.iter().zip(ordered).enumerate() {
            assert_eq!(rule.priority as usize, i + 1);
            assert_eq!(rule.stop_if_true, future);
            assert_eq!(rule.formula_texts, [expr.to_string()]);
            assert_eq!(styles[rule.dxf_id.unwrap() as usize].fill, Some(fill));
        }
        assert!(
            result
                .report
                .findings()
                .iter()
                .all(|f| f.category != Category::ConditionalFormatting
                    || f.severity == Severity::Degraded)
        );
        assert!(
            matches!(convert(bytes,FileFormat::Xlsb,&Options::new().on_loss(OnLoss::Fail)), Err(Error::LossRefused{finding}) if finding.category==Category::ConditionalFormatting)
        );
    }
}

#[test]
fn edited_inline_lists_reach_xml_and_binary_validations() {
    use litchi_xls::sheet_features::FeatureSet;
    let input = std::fs::read(fixture("biff8/comma-list-item.xls")).unwrap();
    let source = litchi_xls::Package::from_bytes(&input).unwrap();
    let rules = source.sheet_features(0, FeatureSet::VALIDATIONS).unwrap();
    let ranges = &rules.validations[0].ranges;
    let strict = Options::new().on_loss(litchi_convert::OnLoss::Fail);
    let mut edit = source.edit_sheet_features().unwrap();
    edit.set_validation_choices(0, ranges, &["Todos".into(), "青".into(), "A1".into()])
        .unwrap();
    let result = edit.commit().unwrap();
    for format in [FileFormat::Xlsx, FileFormat::Xlsb] {
        assert!(
            matches!(convert(&input,format,&strict),Err(litchi_convert::Error::LossRefused{finding}) if finding.category==Category::DataValidation)
        );
        let converted = convert(result.patch().after(), format, &strict).unwrap();
        let xml_bytes = if format == FileFormat::Xlsb {
            convert(&converted.output, FileFormat::Xlsx, &strict)
                .unwrap()
                .output
        } else {
            converted.output
        };
        let package = open(&xml_bytes);
        let sheet = xml(&package, "/xl/worksheets/sheet1.xml");
        assert!(sheet.contains("Todos,青,A1"), "{sheet}");
    }
}

#[test]
fn replacing_a_shared_xls_picture_retargets_only_the_addressed_shape() {
    use litchi_xls::Package;
    let input = std::fs::read(fixture("ole/xls/SimpleWithImages.xls")).unwrap();
    let png = std::fs::read(fixture("iwork/keynote/media-replacement-assets/poster.png")).unwrap();
    let source = Package::from_bytes(&input).unwrap();
    let reader = source.sheet_feature_reader().unwrap();
    let drawings = reader.worksheet(0).unwrap().drawing_content().drawings;
    let pictures = reader.pictures().unwrap().unwrap();
    let original = pictures
        .get(drawings[1].picture_id.unwrap())
        .unwrap()
        .unwrap();
    let old = original.data().unwrap();
    let a = &drawings[0].drawing;
    let b = &drawings[1].drawing;
    let mut edit = source.edit_sheet_features().unwrap();
    assert!(
        edit.set_picture_source(0, a.shape_id, b.object_id, &png)
            .is_err()
    );
    let mut corrupt = png.clone();
    corrupt[40] ^= 1;
    assert!(
        edit.set_picture_source(0, b.shape_id, b.object_id, &corrupt)
            .is_err()
    );
    edit.set_picture_source(0, a.shape_id, a.object_id, old)
        .unwrap();
    edit.set_picture_source(0, b.shape_id, b.object_id, &png)
        .unwrap();
    let commit = edit.commit().unwrap();
    assert_eq!(commit.diagnostics().operation_count(), 2);
    let bytes = commit.patch().after();
    for format in [FileFormat::Xlsx, FileFormat::Xlsb] {
        let result = convert(bytes, format, &Options::new()).unwrap();
        let package = if format == FileFormat::Xlsx {
            open(&result.output)
        } else {
            litchi_xlsb::Package::from_bytes(&result.output)
                .unwrap()
                .into_opc()
        };
        assert_eq!(part(&package, "/xl/media/image1.png"), old);
        assert_eq!(part(&package, "/xl/media/image2.png"), png);
    }
}

#[test]
fn shown_xls_note_keeps_its_visible_vml_host_in_both_targets() {
    use litchi_xls::sheet_features::FeatureSet;
    let input = std::fs::read(fixture("ole/xls/SimpleWithComments.xls")).unwrap();
    let source = litchi_xls::Package::from_bytes(&input).unwrap();
    let comments = source.sheet_features(0, FeatureSet::NOTES).unwrap().notes;
    let old = comments
        .iter()
        .find(|n| n.row == 1 && n.column == 1)
        .unwrap();
    let mut edit = source.edit_sheet_features().unwrap();
    assert!(
        edit.set_note_visible(0, old.object_id, (0, 1), true)
            .is_err()
    );
    edit.set_note_visible(0, old.object_id, (1, 1), true)
        .unwrap();
    let commit = edit.commit().unwrap();
    assert_eq!(commit.diagnostics().operation_count(), 1);
    let bytes = commit.patch().after();
    for format in [FileFormat::Xlsx, FileFormat::Xlsb] {
        let result = convert(bytes, format, &Options::new()).unwrap();
        let package = if format == FileFormat::Xlsx {
            open(&result.output)
        } else {
            assert!(
                result
                    .report
                    .findings()
                    .iter()
                    .any(|f| f.category == Category::Comments)
            );
            assert!(matches!(
                convert(
                    bytes,
                    format,
                    &Options::new().on_loss(litchi_convert::OnLoss::Fail)
                ),
                Err(litchi_convert::Error::LossRefused { .. })
            ));
            let target = litchi_xlsb::Package::from_bytes(&result.output).unwrap();
            let grid = target.workbook().unwrap().grid(0).unwrap().unwrap();
            assert_eq!(grid.worksheet().comments()[1].text, old.text);
            target.into_opc()
        };
        let vml = xml(&package, "/xl/drawings/vmlDrawing1.vml");
        assert_eq!(vml.matches("<x:Visible/>").count(), 2);
        assert!(
            vml.split_once("<x:Row>1</x:Row>")
                .unwrap()
                .1
                .split_once("</v:shape>")
                .unwrap()
                .0
                .contains("<x:Visible/>")
        );
    }
}

#[test]
fn preview_images_do_not_hide_the_loss_of_embedded_xls_objects() {
    let data = std::fs::read(fixture("ole/xls/WithEmbeddedObjects.xls")).unwrap();
    for format in [FileFormat::Xlsx, FileFormat::Xlsb] {
        let result = convert(&data, format, &Options::new()).unwrap();
        assert_eq!(
            result
                .report
                .findings()
                .iter()
                .filter(|f| f.category == Category::EmbeddedObjects)
                .count(),
            2
        );
        assert!(matches!(
            convert(
                &data,
                format,
                &Options::new().on_loss(litchi_convert::OnLoss::Fail)
            ),
            Err(litchi_convert::Error::LossRefused { .. })
        ));
        let package = if format == FileFormat::Xlsx {
            open(&result.output)
        } else {
            litchi_xlsb::Package::from_bytes(&result.output)
                .unwrap()
                .into_opc()
        };
        let part = xml(&package, "/xl/drawings/drawing1.xml");
        assert_eq!(part.matches("<xdr:pic>").count(), 2);
    }
}

#[test]
fn worksheet_extension_findings_have_a_stable_order() {
    use litchi_xlsx::authoring::{
        self,
        model::{Sheet, Workbook},
    };
    let book = Workbook {
        sheets: vec![Sheet::new("First"), Sheet::new("Second")],
        ..Default::default()
    };
    let mut package = open(&authoring::write(&book, &authoring::Options::new()).unwrap());
    let sheets = ["A1", "A0"].into_iter().enumerate().map(|(i, cell)| {
        let name = PackURI::new(format!("/xl/worksheets/sheet{}.xml", i + 1)).unwrap();
        let xml = format!(r#"<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><sheetData/><scenarios><scenario name="Budget"><inputCells r="{cell}" val="1"/></scenario></scenarios></worksheet>"#);
        (name, xml.into_bytes())
    }).collect();
    package.replace_part_payloads(sheets).unwrap();
    let mut input = Vec::new();
    package.write_to(&mut input).unwrap();
    for _ in 0..20 {
        let converted = convert(&input, FileFormat::Xls, &Options::new()).unwrap();
        let reasons: Vec<_> = converted
            .report
            .findings()
            .iter()
            .filter(|finding| finding.category == Category::Scenarios)
            .map(|finding| &finding.reason)
            .collect();
        assert_eq!(
            reasons,
            [&Reason::NotYetSupported, &Reason::UnreadableSource]
        );
    }
}

#[test]
fn biff_print_flags_survive_and_unmapped_options_identify_the_sheet() {
    use litchi_convert::{Error, Location, OnLoss, convert_file};
    let path = fixture("microsoft-office/excel/excel-interaction-print.xls");
    let input = std::fs::read(&path).unwrap();
    let source = litchi_xls::Package::from_bytes(&input).unwrap();
    let setup = source
        .reader_ref()
        .unwrap()
        .xls_worksheet(0)
        .unwrap()
        .page_setup()
        .unwrap();
    assert!(setup.print_headers() && setup.print_gridlines());
    assert_eq!(setup.print_setup().starting_page_number(), Some(3));
    let result = convert(&input, FileFormat::Xlsx, &Options::new()).unwrap();
    let output = open(&result.output);
    let sheet = xml(&output, "/xl/worksheets/sheet1.xml");
    assert!(sheet.contains("headings=\"1\""));
    assert!(sheet.contains("gridLines=\"1\""));
    assert!(sheet.contains("firstPageNumber=\"3\""), "{sheet}");
    for name in ["Setup.pageOrder", "Setup.cellComments"] {
        assert!(result.report.findings_in(Category::PrintSettings).any(|finding| {
            finding.location == Location::Sheet { sheet: 0 }
                && matches!(&finding.reason, Reason::UnmappedSourceItem { name: actual } if actual == name)
        }), "{name}: {:?}",result.report.findings());
    }

    let dir = tempfile::tempdir().unwrap();
    let destination = dir.path().join("sheet.xlsx");
    std::fs::write(&destination, b"original").unwrap();
    let strict = Options::new().on_loss(OnLoss::Fail);
    assert!(matches!(
        convert_file(path, &destination, &strict),
        Err(Error::LossRefused { .. })
    ));
    assert_eq!(std::fs::read(destination).unwrap(), b"original");
}

#[test]
fn fine_gray_fill_keeps_its_density() {
    use litchi_xls::writer::book::{self, Book, Cell, Fill, Pattern, Sheet, Value, Xf};
    let mut source = Book::default();
    source.styles.fills.push(Fill {
        pattern: Pattern::Gray0625,
        ..Fill::default()
    });
    source.styles.cell_xfs.push(Xf {
        fill: 1,
        ..Xf::default()
    });
    let mut sheet = Sheet::new("Patterns");
    sheet.cells.push(Cell {
        row: 0,
        column: 0,
        xf: 1,
        value: Value::Number(10.0),
        formula: None,
    });
    source.sheets.push(sheet);
    let input = book::write(&source).unwrap().package.to_bytes().unwrap();
    let result = convert(&input, FileFormat::Xlsx, &Options::new()).unwrap();
    let output = open(&result.output);
    assert!(xml(&output, "/xl/styles.xml").contains("patternType=\"gray0625\""));
    let back = convert(&result.output, FileFormat::Xls, &Options::new()).unwrap();
    let package = litchi_xls::Package::from_bytes(&back.output).unwrap();
    assert!(
        package
            .reader_ref()
            .unwrap()
            .extended_formats()
            .iter()
            .any(|xf| xf.is_cell_format()
                && xf.fill().pattern() == litchi_xls::FillPattern::Gray0625)
    );
}

#[test]
fn alternate_footers_and_printer_options_are_not_silently_discarded() {
    use litchi_convert::{Error, Location, OnLoss};
    use litchi_xls::writer::{Builder, PageSetupOptions};
    let mut book = Builder::new();
    let sheet = book.add_worksheet("Print").unwrap();
    book.write_string(sheet, 0, 0, "Content").unwrap();
    let mut extra = litchi_xls::HeaderFooter::default();
    extra.set_even(String::new(), "&CEven".to_owned()).unwrap();
    extra
        .set_first(String::new(), "&CFirst".to_owned())
        .unwrap();
    book.set_page_setup(
        sheet,
        PageSetupOptions {
            footer: "&COdd".to_owned(),
            header_footer: Some(extra),
            black_and_white: true,
            draft_quality: true,
            errors: litchi_xls::PrintErrors::Dashes,
            printer_driver_data: Some(vec![0x5a; 32]),
            horizontal_resolution_dpi: 300,
            vertical_resolution_dpi: 600,
            copies: 3,
            ..PageSetupOptions::default()
        },
    )
    .unwrap();
    let input = book.build().unwrap().to_bytes().unwrap();
    let converted = convert(&input, FileFormat::Xlsx, &Options::new()).unwrap();
    let pkg = litchi_xlsx::Package::from_bytes(&converted.output).unwrap();
    let sheet = pkg.workbook_ref().sheet(0usize).unwrap().unwrap();
    assert_eq!(
        sheet.print_settings().unwrap().footer.as_deref(),
        Some("&COdd")
    );
    for (category, fields) in [
        (
            Category::HeadersFooters,
            &["HeaderFooter.evenFooter", "HeaderFooter.firstFooter"][..],
        ),
        (
            Category::PrintSettings,
            &[
                "Setup.blackAndWhite",
                "Setup.draft",
                "Setup.errors",
                "Setup.horizontalDpi",
                "Setup.verticalDpi",
                "Setup.copies",
                "PLS.printerDriverData",
            ][..],
        ),
    ] {
        for &field in fields {
            assert!(
                converted
                    .report
                    .findings_in(category)
                    .any(|f| f.location == Location::Sheet { sheet: 0 }
                        && matches!(&f.reason, Reason::UnmappedSourceItem {name} if name == field)),
                "{field}"
            );
        }
    }
    assert!(
        matches!(convert(&input, FileFormat::Xlsx, &Options::new().on_loss(OnLoss::Fail)),
        Err(Error::LossRefused{finding}) if finding.category == Category::HeadersFooters)
    );
}

#[test]
fn blank_alternates_suppress_ordinary_print_text_and_block_strict_export() {
    use litchi_convert::{Error, Location, OnLoss, convert_file};
    use litchi_xls::writer::{Builder, PageSetupOptions};

    let dir = tempfile::tempdir().unwrap();
    let input = dir.path().join("print.xls");
    let output = dir.path().join("print.xlsx");
    for (first, name) in [
        (true, "HeaderFooter.differentFirst"),
        (false, "HeaderFooter.differentOddEven"),
    ] {
        let mut book = Builder::new();
        let sheet = book.add_worksheet("Print").unwrap();
        let mut alternate = litchi_xls::HeaderFooter::default();
        if first {
            alternate.set_first(String::new(), String::new()).unwrap();
        } else {
            alternate.set_even(String::new(), String::new()).unwrap();
        }
        book.set_page_setup(
            sheet,
            PageSetupOptions {
                header: "&LSection".into(),
                footer: "&CPrint".into(),
                header_footer: Some(alternate),
                ..Default::default()
            },
        )
        .unwrap();
        let bytes = book.build().unwrap().to_bytes().unwrap();
        std::fs::write(&input, &bytes).unwrap();
        let result = convert(&bytes, FileFormat::Xlsx, &Options::new()).unwrap();
        let sheet_xml = open(&result.output);
        let text = xml(&sheet_xml, "/xl/worksheets/sheet1.xml");
        assert!(text.contains("&amp;CPrint") && text.contains("&amp;LSection"));
        let finding = result
            .report
            .findings_in(Category::HeadersFooters)
            .next()
            .unwrap();
        assert_eq!(finding.location, Location::Sheet { sheet: 0 });
        assert!(matches!(&finding.reason, Reason::UnmappedSourceItem{name: n} if n == name));
        std::fs::write(&output, b"unchanged").unwrap();
        assert!(
            matches!(convert_file(&input,&output,&Options::new().on_loss(OnLoss::Fail)),
            Err(Error::LossRefused{finding: refused}) if refused.as_ref() == finding)
        );
        assert_eq!(std::fs::read(&output).unwrap(), b"unchanged");
    }
}

#[test]
fn nondefault_header_layout_switches_are_reported_independently() {
    use litchi_convert::{Error, Location, OnLoss};
    use litchi_xls::writer::{Builder, PageSetupOptions};

    for scale in [false, true] {
        for align in [false, true] {
            let mut book = Builder::new();
            let sheet = book.add_worksheet("Print").unwrap();
            let mut flags = litchi_xls::HeaderFooter::default();
            flags.set_scale_with_doc(scale);
            flags.set_align_margins(align);
            book.set_page_setup(
                sheet,
                PageSetupOptions {
                    footer: "&LPrint".into(),
                    left_margin_inches: 2.0,
                    header_footer: Some(flags),
                    ..Default::default()
                },
            )
            .unwrap();
            let bytes = book.build().unwrap().to_bytes().unwrap();
            let result = convert(&bytes, FileFormat::Xlsx, &Options::new()).unwrap();
            let output = open(&result.output);
            assert!(xml(&output, "/xl/worksheets/sheet1.xml").contains("&amp;LPrint"));
            for (name, retained) in [
                ("HeaderFooter.scaleWithDoc", scale),
                ("HeaderFooter.alignWithMargins", align),
            ] {
                let count = result.report.findings_in(Category::HeadersFooters).filter(|f|
                    f.location == Location::Sheet{sheet:0} && matches!(&f.reason,Reason::UnmappedSourceItem{name:field} if field==name)).count();
                assert_eq!(count, usize::from(!retained), "{name}");
            }
            let strict = convert(
                &bytes,
                FileFormat::Xlsx,
                &Options::new().on_loss(OnLoss::Fail),
            );
            if scale && align {
                assert!(strict.is_ok(), "{strict:?}");
            } else {
                assert!(
                    matches!(strict, Err(Error::LossRefused{finding}) if finding.category==Category::HeadersFooters)
                );
            }
        }
    }
}
