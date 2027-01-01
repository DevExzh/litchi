use super::{Change, Shift, apply, xml};
use litchi_sheet::Rect;

pub(super) fn cut(addr: &str, up: bool) -> Shift<'static> {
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
    for cell in ["A1", "B1"] {
        let error = edit(filter, cell, true).unwrap_err();
        assert!(error.to_string().contains("filter header"), "{error}");
    }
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

#[test]
fn check_only_the_source_and_display_cells_of_sparklines() {
    let group = r#"<extLst><ext uri="{05C60535-1F16-4fd2-B633-F4F36F0B64E0}"><x14:sparklineGroups><x14:sparklineGroup><x14:sparklines><x14:sparkline><xm:f>Other!B4:B6</xm:f><xm:sqref>D4</xm:sqref></x14:sparkline></x14:sparklines></x14:sparklineGroup></x14:sparklineGroups></ext></extLst>"#;
    assert!(edit(group, "B3", true).unwrap().contains(group));
    assert!(edit(group, "D3", true).is_err());
    assert!(edit(&group.replace("Other!", "Sheet1!"), "B3", true).is_err());
    assert!(edit(&group.replace("Other!B4:B6", "SUM("), "B3", true).is_err());
    let sheet = format!(
        r#"<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><sheetData/>{group}</worksheet>"#
    );
    assert!(
        xml::rewrite(sheet.as_bytes(), cut("D3", true), None, "Data", 0, false)
            .unwrap()
            .is_none()
    );
    assert!(xml::rewrite(sheet.as_bytes(), cut("B3", true), None, "Other", 0, false).is_err());
}

#[test]
fn drawing_and_control_dependencies_are_sheet_and_band_specific() {
    let shift = cut("B3", true);
    for xml in [
        r#"<shape textlink="Other!B4"/>"#,
        r#"<formControlPr fmlaLink="Other!B4"/>"#,
        r#"<xml><FmlaRange>Other!B4</FmlaRange></xml>"#,
        r#"<cx:chart><cx:f>Other!B4</cx:f></cx:chart>"#,
    ] {
        let check = |s: &str| shift.links(s.as_bytes(), "Data", Some(false));
        assert!(check(xml).is_ok());
        assert!(check(&xml.replace("Other!B4", "Data!B4")).is_err());
        assert!(check(&xml.replace("Other!B4", "SUM(")).is_err());
        assert!(check(&xml.replace("Other!B4", "Data!A4")).is_ok());
        let local = xml.replace("Other!", "");
        assert!(check(&local).is_ok());
        assert!(shift.links(local.as_bytes(), "Data", Some(true)).is_err());
    }
}

#[test]
fn consolidation_blocks_only_affected_sources() {
    let body = r#"<dataConsolidate><dataRefs><dataRef sheet="Sheet1" ref="A1:B3"/></dataRefs></dataConsolidate>"#;
    assert!(edit(body, "ZZ900", true).is_ok());
    assert!(edit(body, "B2", true).is_err());
    assert!(edit(&body.replace("Sheet1", "Other"), "B2", true).is_ok());
    assert!(edit(&body.replace("A1:B3", "?"), "B2", true).is_err());
}

#[test]
fn left_shift_through_a_rules_right_edge_keeps_its_straddling_area() {
    for (area, formula, range, expected) in [
        ("A3:H7 E2", "$D1&gt;$C4", "G1:H3", "A3:H7 E2"),
        (
            "B4:F5 A8:D9 G5:H8",
            "SUM($B4:$E9)&gt;5",
            "F5:H7",
            "B4:F5 A8:D9 G8:H8",
        ),
    ] {
        let body = format!(
            r#"<conditionalFormatting sqref="{area}"><cfRule><formula>{formula}</formula></cfRule></conditionalFormatting><dataValidations><dataValidation sqref="{area}"><formula1>{formula}</formula1></dataValidation></dataValidations>"#
        );
        let result = edit(&body, range, false).unwrap();
        assert_eq!(
            result.matches(&format!(r#"sqref="{expected}""#)).count(),
            2,
            "{result}"
        );
    }
}

#[test]
fn alternate_control_anchors_must_stay_in_place() {
    let body = r#"<mc:AlternateContent xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006"><mc:Choice Requires="x14"><controls><control><controlPr><anchor><from><col>1</col><row>5</row></from><to><col>2</col><row>6</row></to></anchor></controlPr></control></controls></mc:Choice></mc:AlternateContent>"#;
    assert!(edit(body, "ZZ900", true).is_ok());
    assert!(edit(body, "B5", true).is_err());
    assert!(edit(&body.replace("<col>1</col>", ""), "ZZ900", true).is_err());
}

#[test]
fn unreadable_link_containers_do_not_count_as_independent() {
    for broken in [
        "not XML",
        r#"<drawing><shape textlink="Other!B2"/>"#,
        "<chart/><chart/>",
    ] {
        assert!(
            cut("B3", true)
                .links(broken.as_bytes(), "Data", Some(false))
                .is_err()
        );
    }
}

pub(super) fn remote(body: &str, addr: &str, up: bool) -> crate::Result<String> {
    let source = format!(
        r#"<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:x14="http://schemas.microsoft.com/office/spreadsheetml/2009/9/main" xmlns:xm="http://schemas.microsoft.com/office/excel/2006/main"><sheetData/>{body}</worksheet>"#
    );
    let result = xml::rewrite(source.as_bytes(), cut(addr, up), None, "Data", 0, false)?;
    Ok(String::from_utf8(result.unwrap_or_else(|| source.into_bytes())).unwrap())
}

#[test]
fn remote_rules_check_every_relative_target_without_moving_the_rule() {
    for (rule, kind) in [
        (
            r#"<conditionalFormatting sqref="A1:C5"><cfRule><formula>Data!A6&gt;A1</formula></cfRule></conditionalFormatting>"#,
            "conditional format",
        ),
        (
            r#"<dataValidations><dataValidation sqref="A1:C5"><formula1>Data!A6:A7</formula1></dataValidation></dataValidations>"#,
            "data validation",
        ),
        (
            r#"<extLst><ext uri="{78C0D931-6437-407d-A8EE-F0AAD7539E65}"><x14:conditionalFormattings><x14:conditionalFormatting><x14:cfRule><xm:f>Data!A6&gt;A1</xm:f></x14:cfRule><xm:sqref>A1:C5</xm:sqref></x14:conditionalFormatting></x14:conditionalFormattings></ext></extLst>"#,
            "conditional format",
        ),
        (
            r#"<extLst><ext uri="{CCE6A557-97BC-4b89-ADB6-D9C93CAAB3DF}"><x14:dataValidations><x14:dataValidation><x14:formula1><xm:f>Data!A6:A7</xm:f></x14:formula1><xm:sqref>A1:C5</xm:sqref></x14:dataValidation></x14:dataValidations></ext></extLst>"#,
            "data validation",
        ),
    ] {
        let error = remote(rule, "A3", true).unwrap_err();
        assert!(error.to_string().contains(kind), "{error}");
        let one = rule
            .replace("A1:C5", "A1:A3")
            .replace("Data!A6", "Data!B6")
            .replace(":A7", ":B7");
        let shifted = remote(&one, "B2", true).unwrap();
        assert!(
            shifted.contains("A1:A3") && shifted.contains("Data!B5"),
            "{shifted}"
        );
        let crossing = one.replace("A1:A3", "A1:A5").replace("B6", "B2");
        assert!(remote(&crossing, "B3", true).is_err());
        assert!(remote(&one.replace("B6", "B2"), "B3", false).is_err());
        assert!(remote(&one, "A2", true).unwrap().contains(&one));
    }
}

#[test]
fn sheet_span_only_blocks_a_cut_that_would_move_its_target() {
    let package = crate::Package::from_bytes(include_bytes!(
        "../../../../../../../test-data/ooxml/defined-names/chart-usershape.xlsx"
    ))
    .unwrap();
    let ctx = super::super::markup::Context {
        order: None,
        book: package.workbook_ref(),
        index: 0,
        catalog: vec!["Data", "Other"],
    };
    let shift = Shift {
        context: Some(&ctx),
        ..cut("B3", true)
    };
    let check = |input| Shift::formula(input, "Data", Some(false), &[(shift, Default::default())]);
    for formula in ["SUM(Data:Other!A9)", "SUM(Other:Data!B1:B2)"] {
        assert_eq!(check(formula).unwrap(), None);
    }
    assert!(check("SUM(Other:Data!B6)").is_err());
    assert!(check("SUM(Data:Other!B2:B4)").is_err());
}

#[test]
fn whole_lines_drop_only_exhausted_protected_ranges() {
    let body = r#"<sheetData/><protectedRanges><protectedRange name="p" sqref="B2"/><protectedRange name="q" sqref="B2 C3" password="1234"/></protectedRanges>"#;
    for rows in [true, false] {
        let after = super::rewrite(body, rows, false, 1);
        assert!(!after.contains("name=\"p\""));
        let kept = if rows { "C2" } else { "B3" };
        assert!(after.contains(&format!(r#"name="q" sqref="{kept}" password="1234""#)));
        let only = r#"<sheetData/><protectedRanges><protectedRange name="p" sqref="B2"/></protectedRanges>"#;
        assert!(!super::rewrite(only, rows, false, 1).contains("protectedRange"));
    }
}

#[test]
fn saved_view_keeps_its_selection_and_breaks() {
    let saved = r#"<customSheetViews><customSheetView><selection activeCell="B6" sqref="B6"/><rowBreaks><brk id="19"/></rowBreaks></customSheetView></customSheetViews>"#;
    let body = format!(r#"<sheetData/>{saved}<rowBreaks><brk id="19"/></rowBreaks>"#);
    let result = super::rewrite(&body, true, true, 0);
    assert!(result.contains(saved));
    assert!(result.contains(r#"<brk id="20"/>"#));
    assert!(edit(saved, "B1", true).unwrap().contains(saved));
}

#[test]
fn control_links_keep_escaped_names_and_surrounding_xml() {
    let body = br#"<xml><x:FmlaLink>'A&amp;B'!$B$2</x:FmlaLink><x:Val>7</x:Val></xml>"#;
    let mut edits = super::super::body::Edits::default();
    cut("B1", true)
        .control_links(body, "A&B", true, &mut edits, 0)
        .unwrap();
    let updated = super::super::splice(body, edits.0).unwrap();
    let xml = std::str::from_utf8(&updated).unwrap();
    assert_eq!(
        quick_xml::escape::unescape(xml).unwrap(),
        "<xml><x:FmlaLink>'A&B'!$B$1</x:FmlaLink><x:Val>7</x:Val></xml>"
    );
}

#[test]
fn moving_only_a_control_on_a_utf16_worksheet_uses_decoded_spans() {
    let bytes = include_bytes!(
        "../../../../../../../test-data/libreoffice-core/sc/qa/unit/data/xlsx/activex_checkbox.xlsx"
    );
    let mut opc = crate::Package::from_bytes(bytes).unwrap().into_plain_opc();
    let uri = litchi_opc::PackURI::new("/xl/worksheets/sheet1.xml").unwrap();
    let part = opc.get_part_mut(&uri).unwrap();
    let xml = std::str::from_utf8(part.blob())
        .unwrap()
        .replace("UTF-8", "UTF-16BE");
    part.set_blob(xml.encode_utf16().flat_map(u16::to_be_bytes).collect());
    let book = crate::Package::from_opc(opc).unwrap();
    let change = Change::Cells {
        area: Rect::from_a1("B1").unwrap(),
        up: true,
    };
    let (after, _) = book
        .edit_grid(0, change, crate::EditOptions::default())
        .unwrap()
        .into_parts();
    let xml = std::str::from_utf8(after.opc().get_part(&uri).unwrap().blob()).unwrap();
    assert!(xml.contains("<xdr:row>2</xdr:row>"));
}

#[test]
fn inserted_lines_inherit_coverage_but_not_neighbouring_references() {
    let body = r#"<sheetData><row r="1"><c r="A1"><f>SUM(B3:B6)</f></c></row></sheetData>
      <protectedRanges><protectedRange name="Limited" sqref="B3:B6 G2:G3"/></protectedRanges>
      <conditionalFormatting sqref="B3:B6 G2:G3"><cfRule type="expression" priority="1"><formula>B3&gt;1</formula></cfRule></conditionalFormatting>
      <dataValidations><dataValidation type="whole" sqref="B3:B6 G2:G3"><formula1>1</formula1></dataValidation></dataValidations>
      <hyperlinks><hyperlink ref="B3:B6" location="Sheet1!A1"/></hyperlinks>"#;
    for (rows, at, expected) in [(true, 6, "B3:B7"), (false, 2, "B3:C6"), (true, 7, "B3:B6")] {
        let xml = super::rewrite(body, rows, true, at);
        let other = if rows { "G2:G3" } else { "H2:H3" };
        assert_eq!(
            xml.matches(&format!("sqref=\"{expected} {other}\""))
                .count(),
            3,
            "{xml}"
        );
        assert!(xml.contains("SUM(B3:B6)") && xml.contains(r#"hyperlink ref="B3:B6""#));
    }
}
