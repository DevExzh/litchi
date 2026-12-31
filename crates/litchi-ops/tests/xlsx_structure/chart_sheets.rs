//! Chart tabs share the workbook catalog but have no cell grid.

use super::*;
use litchi_opc::{OpcPackage, PackURI};
use litchi_ops::batch::{Options, Unsupported};
use litchi_xlsx::chart_sheet::{Conformance, package::load_chartsheet};

const ACTIVE: &[u8] =
    include_bytes!("../../../../test-data/poi/test-data/spreadsheet/chart_sheet.xlsx");
const FIRST: &[u8] =
    include_bytes!("../../../../test-data/microsoft-office/excel/excel-values-formulas-chart.xlsx");

fn uri(path: &str) -> PackURI {
    PackURI::new(path).unwrap()
}

fn fresh() -> Vec<u8> {
    let donor = OpcPackage::from_bytes(ACTIVE, Default::default()).unwrap();
    let mut chart = load_chartsheet(&donor, &uri("/xl/workbook.xml"), "rId3").unwrap();
    chart.chartsheet.views[0].tab_selected = None;
    let book = litchi_xlsx::Package::new().unwrap();
    let mut edit = book.edit_chart_sheets().unwrap();
    edit.add(&chart, Conformance::Transitional).unwrap();
    edit.commit().unwrap().package().to_bytes().unwrap()
}

fn xml<'a>(package: &'a OpcPackage, path: &str) -> &'a str {
    std::str::from_utf8(package.get_part(&uri(path)).unwrap().blob()).unwrap()
}

#[test]
fn remove_chart_and_undo_in_both_batch_modes() {
    for (bytes, path, active) in [
        (fresh().as_slice(), SHEET2, "Sheet1"),
        (ACTIVE, SHEET3, "Sheet3"),
        (FIRST, SHEET1, "Sheet2"),
    ] {
        for eager in [false, true] {
            let file = open_owner(bytes, eager);
            let result = file.remove(path).unwrap();
            let saved = result.to_bytes().unwrap();
            let book = litchi_xlsx::Package::from_bytes(&saved).unwrap();
            assert_eq!(book.workbook_ref().active_sheet().unwrap().name(), active);
            let parts = OpcPackage::from_bytes(&saved, Default::default()).unwrap();
            for part in [
                "chartsheets/sheet1",
                "drawings/drawing1",
                "charts/chart1",
                "charts/style1",
                "charts/colors1",
            ] {
                let name = format!("/xl/{part}.xml");
                assert!(parts.part_metadata(&uri(&name)).is_none(), "{name}");
            }
            if path != SHEET2 {
                let app = xml(&parts, "/docProps/app.xml");
                let count = book.workbook_ref().len();
                assert!(app.contains(&format!("<vt:i4>{count}</vt:i4>")));
                let titles = app.split_once("<TitlesOfParts>").unwrap().1;
                assert!(titles.contains(&format!(r#"size="{count}""#)));
                assert!(titles.contains("<vt:lpstr>Sheet1</vt:lpstr><vt:lpstr>Sheet2</vt:lpstr>"));
                assert!(
                    !app.contains("Charts")
                        && !app.contains("Chart1")
                        && !app.contains("Sales chart"),
                    "{app}"
                );
                assert!(
                    app.split_once("</HeadingPairs>")
                        .unwrap()
                        .0
                        .contains(r#"size="2""#)
                );
            }
            if path == SHEET3 {
                assert!(xml(&parts, "/xl/worksheets/sheet3.xml").contains(r#"tabSelected="1""#));
            }
            let item = batch_remove(path);
            let single = file.apply(&item).unwrap();
            let undo = single.patch().inverse().apply(single.file()).unwrap();
            assert_eq!(undo.to_bytes().unwrap(), bytes);
            for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
                let options = Options::new().mode(mode).unsupported(Unsupported::Warn);
                let batch = file.batch_with([&item], &options).unwrap();
                assert!(matches!(&batch.value()[0], ItemResult::Applied(r) if r.changed));
                assert_eq!(batch.file().to_bytes().unwrap(), saved);
                let undo = batch.patch().inverse().apply(batch.file()).unwrap();
                assert_eq!(undo.to_bytes().unwrap(), bytes);
            }
        }
    }
}

#[test]
fn removing_a_chart_updates_local_name_scopes_and_keeps_the_other_sheet() {
    let mut source = OpcPackage::from_bytes(ACTIVE, Default::default()).unwrap();
    let name = "/xl/workbook.xml";
    let xml_with_names = xml(&source, name).replace("</sheets>", concat!(
        r#"</sheets><definedNames><definedName name="LocalFirst" localSheetId="0">Sheet1!$A$2</definedName>"#,
        r#"<definedName name="LocalLast" localSheetId="3">Sheet1!$B$1</definedName></definedNames>"#,
    ));
    source
        .get_part_mut(&uri(name))
        .unwrap()
        .set_blob(xml_with_names.into_bytes());
    let file = litchi_xlsx::Package::from_opc(source).unwrap();
    let mut edit = file.edit().unwrap();
    edit.remove("Chart1").unwrap().unwrap();
    let commit = edit.commit().unwrap();
    let saved = commit.package().to_bytes().unwrap();
    let parts = OpcPackage::from_bytes(&saved, Default::default()).unwrap();
    assert!(xml(&parts, name).contains(r#"name="LocalFirst" localSheetId="0">Sheet1!$A$2"#));
    assert!(xml(&parts, name).contains(r#"name="LocalLast" localSheetId="2">Sheet1!$B$1"#));
    let undo = commit.package().apply(&commit.patch().inverse()).unwrap();
    assert_eq!(undo.package().to_bytes().unwrap(), file.to_bytes().unwrap());
}

#[test]
fn mixed_removal_preserves_the_chart_source_and_remaps_both_title_groups() {
    let file = open_owner(ACTIVE, false);
    let result = file
        .remove(scoped_sheet_query("sheet[name!=Sheet1]"))
        .unwrap();
    let bytes = result.to_bytes().unwrap();
    let parts = OpcPackage::from_bytes(&bytes, Default::default()).unwrap();
    let before = OpcPackage::from_bytes(ACTIVE, Default::default()).unwrap();
    let sheet = "/xl/worksheets/sheet1.xml";
    let app = xml(&parts, "/docProps/app.xml");
    assert!(app.contains("<vt:i4>1</vt:i4>"));
    assert!(app.contains("<vt:lpstr>Sheet1</vt:lpstr>"));
    assert!(!app.contains("Charts") && !app.contains("Sheet2"));
    // The newly active tab gains a selection, but its cells stay byte-exact.
    let cells = |pkg| {
        xml(pkg, sheet)
            .split_once("<sheetData>")
            .unwrap()
            .1
            .split_once("</sheetData>")
            .unwrap()
            .0
            .to_owned()
    };
    assert_eq!(cells(&parts), cells(&before));
    for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
        let dump = result.dump().unwrap();
        let replay = litchi_ops::create(litchi_core::FileFormat::Xlsx)
            .unwrap()
            .batch(dump.items(), mode)
            .unwrap();
        assert!(
            replay
                .value()
                .iter()
                .all(|r| matches!(r, ItemResult::Applied(_)))
        );
        assert_eq!(replay.file().text().unwrap(), result.text().unwrap());
    }
}

#[test]
fn unrelated_drawings_and_pivots_keep_their_bytes() {
    let scatter = include_bytes!("../../../../test-data/ooxml/xlsx/SimpleScatterChart.xlsx");
    let pivot =
        include_bytes!("../../../../test-data/microsoft-office/excel/excel-pivot-controls.xlsx");
    for (bytes, path, removed, retained) in [
        (
            scatter.as_slice(),
            SHEET2,
            "/xl/charts/chart2.xml",
            ["/xl/drawings/drawing1.xml", "/xl/charts/chart1.xml"],
        ),
        (
            pivot.as_slice(),
            SHEET1,
            "/xl/charts/chart1.xml",
            [
                "/xl/drawings/drawing2.xml",
                "/xl/pivotTables/pivotTable1.xml",
            ],
        ),
    ] {
        let saved = open_owner(bytes, false)
            .remove(path)
            .unwrap()
            .to_bytes()
            .unwrap();
        let parts = OpcPackage::from_bytes(&saved, Default::default()).unwrap();
        let original = OpcPackage::from_bytes(bytes, Default::default()).unwrap();
        assert!(parts.part_metadata(&uri(removed)).is_none());
        for name in retained {
            assert_eq!(xml(&parts, name), xml(&original, name));
        }
    }
}

#[test]
fn retain_annotations_on_an_empty_chart_group() {
    let mut source = OpcPackage::from_bytes(ACTIVE, Default::default()).unwrap();
    let app = "/docProps/app.xml";
    let annotated = xml(&source, app)
        .replace("Worksheets", "Sheet")
        .replace(">Charts</", " data-keep=\"yes\">Charts</")
        .replace("<vt:i4>1", "<!--keep--><vt:i4>1");
    source
        .get_part_mut(&uri(app))
        .unwrap()
        .set_blob(annotated.into_bytes());
    let file = litchi_xlsx::Package::from_opc(source).unwrap();
    let mut edit = file.edit().unwrap();
    edit.remove("Chart1").unwrap().unwrap();
    let saved = edit.commit().unwrap().package().to_bytes().unwrap();
    let parts = OpcPackage::from_bytes(&saved, Default::default()).unwrap();
    let props = xml(&parts, app);
    assert!(props.contains(r#"data-keep="yes">Charts</"#));
    assert!(props.contains("<!--keep--><vt:i4>0</vt:i4>"));
    assert!(!props.contains(">Chart1<"));
}
