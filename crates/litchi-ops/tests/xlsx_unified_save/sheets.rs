use super::*;
use litchi_ops::{BatchMode, Key};

const SHEET: &str = "/sheet[1]";

#[test]
fn dump_replays_column_bands_and_sheet_settings_in_both_owners() {
    let xml = format!(
        r#"<worksheet xmlns="{MAIN}">
        <sheetPr><tabColor rgb="FF112233"/></sheetPr>
        <sheetViews><sheetView workbookViewId="0" showGridLines="0" showRowColHeaders="0" rightToLeft="1" zoomScale="125">
            <pane xSplit="1" ySplit="2" state="frozen" topLeftCell="B3" activePane="bottomRight"/>
        </sheetView></sheetViews>
        <cols><col min="2" max="12" width="17.25" customWidth="1" hidden="1" outlineLevel="2"/><col min="13" max="13" collapsed="1"/></cols>
        <sheetData><row r="2" ht="18" customHeight="1" outlineLevel="1" hidden="1"><c r="C2"><v>12</v></c></row></sheetData>
        <mergeCells count="2"><mergeCell ref="A4:C4"/><mergeCell ref="C2:D2"/></mergeCells>
        <pageMargins left="0.4" right="0.8" top="0.5" bottom="1" header="0.2" footer="0.3"/>
        <pageSetup orientation="landscape"/>
        <headerFooter><oddHeader>&amp;LTitle</oddHeader><oddFooter>&amp;P</oddFooter></headerFooter>
        <rowBreaks count="1" manualBreakCount="1"><brk id="9" max="16383" man="1"/></rowBreaks>
    </worksheet>"#
    );
    for eager in [false, true] {
        let file = open_bytes_owner(package_with(false, &xml), eager);
        let dump = file.dump().unwrap();
        let blank = create(FileFormat::Xlsx).unwrap();
        let replay = blank.batch(dump.items(), BatchMode::Atomic).unwrap();
        let bytes = replay.file().to_bytes().unwrap();
        let sheet = String::from_utf8(member(&bytes, "xl/worksheets/sheet1.xml")).unwrap();
        for s in [
            "B3",
            "125",
            "rightToLeft=\"1\"",
            "showGridLines=\"0\"",
            "showRowColHeaders=\"0\"",
            "17.25",
            "18",
            "A4:C4",
            "C2:D2",
            "left=\"0.4\"",
            "landscape",
            "&amp;LTitle",
            "&amp;P",
            "id=\"9\"",
        ] {
            assert!(sheet.contains(s), "{s} missing in {sheet}");
        }
        assert!(dump.items().len() < 14);
        let again = open_bytes_owner(bytes, eager);
        assert_eq!(again.dump().unwrap().items(), dump.items());
        assert_eq!(
            replay
                .patch()
                .inverse()
                .apply(replay.file())
                .unwrap()
                .to_bytes()
                .unwrap(),
            blank.to_bytes().unwrap()
        );
    }
}

#[test]
fn column_range_checks_all_targets_and_never_spills() {
    let blank = create(FileFormat::Xlsx).unwrap();
    let one = blank
        .set("/sheet[1]/col[B]", props! {Key::wire("width")=>12})
        .unwrap();
    let all = one
        .set(
            "/sheet[1]/B:D",
            props! {Key::wire("width")=>12,Key::wire("hidden")=>true},
        )
        .unwrap();
    let bytes = all.to_bytes().unwrap();
    assert_eq!(
        all.set(
            "/sheet[1]/B:D",
            props! {Key::wire("hidden")=>true,Key::wire("width")=>12}
        )
        .unwrap()
        .to_bytes()
        .unwrap(),
        bytes
    );
    for c in ["A", "B", "C", "D", "E"] {
        let path = format!("{SHEET}/col[{c}]");
        let node = all.get(path.as_str()).unwrap();
        let active = matches!(c, "B" | "C" | "D");
        for key in ["width", "hidden"] {
            assert_eq!(
                node.view().format().unwrap().any(|p| p.key() == key),
                active
            );
        }
    }
}
