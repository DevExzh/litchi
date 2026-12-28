use super::{Change, Shift, apply, xml};
use litchi_sheet::Rect;

fn cut(addr: &str, up: bool) -> Shift<'static> {
    let area = Rect::from_a1(addr).unwrap();
    let (at, count) = if up {
        (area.start().row().get(), area.rows())
    } else {
        (area.start().column().get(), area.columns())
    };
    Shift {
        context: None,
        band: Some(area),
        rows: up,
        at,
        count,
        first_cut: at,
        insert: false,
        cuts: &[],
        live: &[],
    }
}

fn edit(body: &str, addr: &str, up: bool) -> crate::Result<String> {
    let shift = cut(addr, up);
    apply(
        &format!("<sheetData/>{body}"),
        shift,
        Change::Cells {
            area: shift.band.unwrap(),
            up,
        },
    )
}

#[test]
fn partial_filters_and_links_keep_their_rectangle() {
    let filter = r#"<autoFilter ref="A2:C7"><filterColumn colId="1"/></autoFilter>"#;
    let link = r#"<hyperlinks><hyperlink ref="B4:D6" location="Other!A9"/></hyperlinks>"#;
    for up in [true, false] {
        for body in [filter, link] {
            assert!(edit(body, "C4", up).unwrap().contains(body));
        }
    }
    assert!(edit(filter, "B1", true).is_err());
    assert!(edit(link, "C1:D1", true).unwrap().contains(link));
    assert!(edit(filter, "A4:C4", true).unwrap().contains("A2:C6"));
    assert!(edit(link, "C4:C6", false).unwrap().contains("B4:C6"));
}

#[test]
fn deleting_the_entire_filter_drops_its_hidden_name() {
    assert!(
        !edit(r#"<autoFilter ref="A2:C7"/>"#, "A2:D9", false)
            .unwrap()
            .contains("autoFilter")
    );
    let src=br#"<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><definedNames><definedName name="_xlnm._FilterDatabase" localSheetId="0" hidden="1">Data!$A$2:$C$7</definedName><definedName name="Kept">Data!$H$14</definedName></definedNames></workbook>"#;
    let result = xml::rewrite(src, cut("A2:D9", false), None, "Data", 0, true)
        .unwrap()
        .unwrap();
    let result = std::str::from_utf8(&result).unwrap();
    assert!(!result.contains("_FilterDatabase") && result.contains("Kept"));
}

#[test]
fn protected_ranges_follow_only_the_shifted_strip() {
    let body = r#"<protectedRanges><protectedRange name="p" sqref="B4:D6"/></protectedRanges>"#;
    for (cut, expected) in [
        ("C4", "B4:B6 D4:D6 C4:C5"),
        ("C1", "B4:B6 D4:D6 C3:C5"),
        ("B1:D1", "B3:D5"),
    ] {
        assert!(edit(body, cut, true).unwrap().contains(expected));
    }
    assert!(edit(body, "C4", false).unwrap().contains("B5:D6 B4:C4"));
    assert!(
        !edit(body, "B4:D6", true)
            .unwrap()
            .contains("protectedRange")
    );
}

#[test]
fn ignored_errors_follow_each_surviving_strip() {
    let body = r#"<ignoredErrors><ignoredError sqref="A3:C6 D9" numberStoredAsText="1"/><ignoredError sqref="B3" evalError="1"/></ignoredErrors>"#;
    let after = edit(body, "B3", true).unwrap();
    assert!(
        after.contains(r#"sqref="A3:A6 C3:C6 B3:B5 D9" numberStoredAsText="1""#),
        "{after}"
    );
    assert!(!after.contains("evalError"));
    assert!(!edit(body, "A1:D9", false).unwrap().contains("ignoredError"));
}

#[test]
fn unrelated_views_and_watch_coordinates_do_not_block_cell_shifts() {
    let shift = cut("B3", true);
    let ws=br#"<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><sheetData><row r="2"><c r="B2"><f>Data!B4</f></c></row></sheetData><scenarios><scenario><inputCells r="B3"/></scenario></scenarios><customSheetViews><customSheetView/></customSheetViews><cellWatches><cellWatch r="B4"/></cellWatches></worksheet>"#;
    let after = xml::rewrite(ws, shift, None, "Data", 0, false)
        .unwrap()
        .unwrap();
    assert_eq!(
        after,
        std::str::from_utf8(ws)
            .unwrap()
            .replace("Data!B4", "Data!B3")
            .as_bytes()
    );
    assert!(
        edit(
            r#"<cellWatches><cellWatch r="A3"/></cellWatches>"#,
            "B3",
            true
        )
        .is_ok()
    );
    assert!(
        edit(
            r#"<cellWatches><cellWatch r="B4"/></cellWatches>"#,
            "B3",
            true
        )
        .is_err()
    );
    let workbook=br#"<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><calcPr refMode="R1C1"/><oleSize ref="B5"/></workbook>"#;
    assert!(
        xml::rewrite(workbook, shift, None, "Data", 0, true)
            .unwrap()
            .is_none()
    );
}
