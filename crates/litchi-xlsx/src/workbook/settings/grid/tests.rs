mod dependencies;
mod metadata;
use super::{Change, NewRow, Shift, xml};
use crate::raw::namespace::SPREADSHEETML_NAMESPACE;

fn rewrite(body: &str, rows: bool, insert: bool, start: u32) -> String {
    let shift = Shift {
        context: None,
        cuts: &[],
        band: None,
        rows,
        at: start,
        count: 1,
        insert,
        live: &[],
        first_cut: 0,
    };
    let row = [NewRow::default()];
    let change = match (insert, rows) {
        (false, _) => Change::Delete {
            rows,
            start,
            count: 1,
        },
        (true, true) => Change::Rows(start, &row),
        (true, false) => Change::Column(start, None, false),
    };
    apply(body, shift, change).unwrap()
}

fn apply(body: &str, shift: Shift<'_>, change: Change<'_>) -> crate::Result<String> {
    let ns = std::str::from_utf8(SPREADSHEETML_NAMESPACE).unwrap();
    let source = format!(
        r#"<worksheet xmlns="{ns}" xmlns:x14="http://schemas.microsoft.com/office/spreadsheetml/2009/9/main" xmlns:xm="http://schemas.microsoft.com/office/excel/2006/main">{body}</worksheet>"#
    );
    Ok(String::from_utf8(
        xml::rewrite(
            source.as_bytes(),
            shift,
            Some((change, false)),
            "Sheet1",
            0,
            false,
        )?
        .unwrap_or_else(|| source.into_bytes()),
    )
    .unwrap())
}

#[test]
fn rule_formulas_rebase_before_the_first_area_moves() {
    for (rows, area, expr, new, expected) in [
        (true, "A2:D6", "$B2&gt;5", "A2:D5", "$B2&gt;5"),
        (
            true,
            "A2:D6",
            "$B$2+Other!B2+B2",
            "A2:D5",
            "#REF!+Other!B3+B2",
        ),
        (false, "B2:D6", "B$2+$B2+B2", "B2:C6", "B$2+#REF!+B2"),
        (true, "A2 C4:D5", "A2+$B2+A$2", "C3:D4", "C3+$B3+#REF!"),
        (
            true,
            "A2:A6 B2:B5",
            "COUNTIF($A$1:$A$6,A2)=1",
            "A2:A5 B2:B4",
            "COUNTIF($A$1:$A$5,A2)=1",
        ),
    ] {
        let body = format!(
            r#"<sheetData/><conditionalFormatting sqref="{area}"><cfRule><formula>{expr}</formula><formula>{expr}</formula></cfRule></conditionalFormatting><dataValidations count="1"><dataValidation sqref="{area}"><formula1>{expr}</formula1><formula2>{expr}</formula2></dataValidation></dataValidations>"#
        );
        let after = rewrite(&body, rows, false, 1);
        assert_eq!(
            after.matches(&format!("sqref=\"{new}\"")).count(),
            2,
            "{after}"
        );
        assert_eq!(
            after.matches(&format!(">{expected}<")).count(),
            4,
            "{after}"
        );
    }
}

#[test]
fn extension_rules_use_the_trailing_range_and_keep_both_formulas() {
    let body = r#"<sheetData/><extLst><ext uri="{CCE6A557-97BC-4b89-ADB6-D9C93CAAB3DF}"><x14:dataValidations count="1"><x14:dataValidation><x14:formula1><xm:f>$B2</xm:f></x14:formula1><x14:formula2><xm:f>$B$2</xm:f></x14:formula2><xm:sqref>A2:D6</xm:sqref></x14:dataValidation></x14:dataValidations></ext><ext uri="{78C0D931-6437-407d-A8EE-F0AAD7539E65}"><x14:conditionalFormattings><x14:conditionalFormatting><x14:cfRule><xm:f>$B2</xm:f></x14:cfRule><xm:sqref>A2:D6</xm:sqref></x14:conditionalFormatting></x14:conditionalFormattings></ext></extLst>"#;
    let after = rewrite(body, true, false, 1);
    assert_eq!(after.matches("<xm:f>$B2</xm:f>").count(), 2, "{after}");
    assert!(after.contains("<xm:f>#REF!</xm:f>"));
    assert_eq!(after.matches("<xm:sqref>A2:D5</xm:sqref>").count(), 2);
}

#[test]
fn moving_an_existing_rule_keeps_its_reference_operators() {
    let test = "SUM((A5,B5))";
    for rule in [
        format!(
            r#"<conditionalFormatting sqref="C1"><cfRule><formula>{test}</formula></cfRule></conditionalFormatting>"#
        ),
        format!(
            r#"<dataValidations count="1"><dataValidation sqref="C1"><formula1>{test}</formula1></dataValidation></dataValidations>"#
        ),
        format!(
            r#"<conditionalFormatting sqref="C1"><cfRule><iconSet><cfvo type="formula" val="{test}"/></iconSet></cfRule></conditionalFormatting>"#
        ),
        format!(
            r#"<extLst><ext uri="{{78C0D931-6437-407d-A8EE-F0AAD7539E65}}"><x14:conditionalFormattings><x14:conditionalFormatting><x14:cfRule><xm:f>{test}</xm:f></x14:cfRule><xm:sqref>C1</xm:sqref></x14:conditionalFormatting></x14:conditionalFormattings></ext></extLst>"#
        ),
        format!(
            r#"<extLst><ext uri="{{CCE6A557-97BC-4b89-ADB6-D9C93CAAB3DF}}"><x14:dataValidations><x14:dataValidation><x14:formula1><xm:f>{test}</xm:f></x14:formula1><xm:sqref>C1</xm:sqref></x14:dataValidation></x14:dataValidations></ext></extLst>"#
        ),
    ] {
        let body = format!("<sheetData/>{rule}");
        assert!(delete_group(&body, true, &[7]).unwrap().contains(test));
        assert!(
            delete_group(&body, true, &[2])
                .unwrap()
                .contains("SUM((A4,B4))")
        );
        let range = body.replace(test, "SUM(A1:INDEX(A1:A5,2))");
        assert!(
            delete_group(&range, true, &[2])
                .unwrap()
                .contains("SUM(A1:INDEX(A1:A4,2))")
        );
    }
}

#[test]
fn removed_rules_and_links_leave_no_empty_collections() {
    let after = rewrite(
        r#"<sheetData/><conditionalFormatting sqref="A2"><cfRule><formula>1</formula></cfRule></conditionalFormatting><dataValidations count="2"><dataValidation sqref="A2"/><dataValidation sqref="A3"/></dataValidations><hyperlinks><hyperlink ref="B2" location="Sheet1!C2"/></hyperlinks>"#,
        true,
        false,
        1,
    );
    assert!(
        !after.contains("conditionalFormatting") && !after.contains("hyperlink"),
        "{after}"
    );
    assert!(
        after.contains(r#"<dataValidations count="1"><dataValidation sqref="A2"/>"#),
        "{after}"
    );
}

#[test]
fn all_threshold_kinds_and_cell_like_function_names() {
    let after = rewrite(
        r#"<sheetData><row r="1"><c r="A1"><f>LOG10 (A5)+LOG10!A5+TRUE+R1C1+Nm+_xlfn.SINGLE(B5)</f></c></row></sheetData><conditionalFormatting sqref="A1:A6"><cfRule><colorScale><cfvo type="num" val="$B$2"/></colorScale><iconSet><cfvo type="formula" val="$B$2"/></iconSet><dataBar><cfvo type="num" val="0"/><cfvo type="num" val="$B$2"/></dataBar></cfRule></conditionalFormatting>"#,
        true,
        true,
        0,
    );
    assert_eq!(after.matches(r#"val="$B$3""#).count(), 3, "{after}");
    assert!(
        after.contains("LOG10(A6)") && after.contains("!A5+TRUE+R1C1+Nm+_xlfn.SINGLE(B6)"),
        "{after}"
    );
}

#[test]
fn column_split_preserves_both_sides_and_drops_row_spans() {
    let after = rewrite(
        r#"<cols><col max="9" min="1" width="20" hidden="1"/></cols><sheetData><row r="1" spans = '1:4'><c r="D1"/></row></sheetData>"#,
        false,
        true,
        2,
    );
    assert!(after.contains(r#"<col max="2" min="1" width="20" hidden="1"/><col min="3" max="3" width="9.140625"/><col max="10" min="4" width="20" hidden="1"/>"#),"{after}");
    assert!(!after.contains("spans") && after.contains("E1"));
    let wide = rewrite(
        r#"<cols><col min="1" max="16384" width="14"/></cols><sheetData/>"#,
        false,
        true,
        0,
    );
    assert!(wide.contains(r#"min="2" max="16384""#));
}

#[test]
fn insertion_below_a_frozen_header_keeps_the_new_row_in_view() {
    let after = rewrite(
        r#"<sheetViews><sheetView><pane ySplit="1" topLeftCell="A2" state="frozen"/></sheetView></sheetViews><sheetData/>"#,
        true,
        true,
        1,
    );
    assert!(after.contains(r#"ySplit="1" topLeftCell="A2""#), "{after}");
}

#[test]
fn earlier_deletions_can_destroy_a_relative_operand_before_its_anchor_moves() {
    let cuts = [2, 1];
    let live = super::deletions::plan(&cuts, litchi_sheet::ROWS, None).unwrap();
    let shift = Shift {
        context: None,
        cuts: &[],
        band: None,
        rows: true,
        at: 1,
        count: 2,
        insert: false,
        live: &live,
        first_cut: cuts[0],
    };
    let xml=br#"<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><sheetData/><conditionalFormatting sqref="A2:A10"><cfRule><formula>A3</formula></cfRule></conditionalFormatting></worksheet>"#;
    let after = xml::rewrite(
        xml,
        shift,
        Some((
            Change::DeleteLines {
                rows: true,
                positions: &cuts,
            },
            false,
        )),
        "Sheet1",
        0,
        false,
    )
    .unwrap()
    .unwrap();
    assert!(
        std::str::from_utf8(&after)
            .unwrap()
            .contains("<formula>#REF!</formula>")
    );
}

#[test]
fn formula_dependencies_outside_the_selected_sheet_are_checked() {
    use litchi_opc::{BlobPart, OpcPackage, PackURI, constants::content_type as ct};
    for (ty, xml) in [
        (ct::OFC_DRAWING, r#"<sp textlink="Sheet1!A1"/>"#),
        (ct::OFC_VML_DRAWING, "<FmlaLink>Sheet1!A1</FmlaLink>"),
        (ct::OFC_VML_DRAWING, "<FmlaRange>Sheet1!A1:A8</FmlaRange>"),
        (ct::OFC_VML_DRAWING, "<FmlaMacro>Sheet1!M</FmlaMacro>"),
        (
            crate::form_control::CONTROL_PROPERTIES_CONTENT_TYPE,
            r#"<formControlPr fmlaLink="Sheet1!A1"/>"#,
        ),
        (
            ct::SML_PIVOT_CACHE_DEFINITION,
            r#"<worksheetSource sheet="Sheet1" ref="A1"/>"#,
        ),
        (ct::DML_CHART, "<f>Sheet1!A1</f>"),
        (crate::QUERY_TABLE_CONTENT_TYPE, "<queryTable/>"),
    ] {
        let mut pkg = OpcPackage::new();
        pkg.add_part(Box::new(BlobPart::new(
            PackURI::new("/xl/other.xml").unwrap(),
            ty.to_owned(),
            xml.as_bytes().to_vec(),
        )));
        assert!(
            super::markup::check_parts(&pkg, &[], 0, ROW_BEFORE_2, &Default::default(), None, None)
                .is_err(),
            "{xml}"
        );
    }
}

/// One new row before the second one.
const ROW_BEFORE_2: Shift<'static> = Shift {
    context: None,
    cuts: &[],
    band: None,
    live: &[],
    at: 1,
    count: 1,
    first_cut: 1,
    rows: true,
    insert: true,
};

#[test]
fn shape_links_are_refused_only_if_their_cells_move() {
    use litchi_opc::{BlobPart, OpcPackage, PackURI, constants};
    let package = crate::Package::new().unwrap();
    let sheets = &package.workbook_ref().inner.sheets;
    for (target, moved) in [
        ("#Sheet1!B2", true),
        ("#Sheet1!B1", false),
        ("#Menu!B2", false),
        ("#Spot", false),
        ("https://example.com/#Sheet1!B2", false),
        ("other.xlsx#Sheet1!B2", false),
    ] {
        let name = PackURI::new("/xl/drawings/drawing1.xml").unwrap();
        let mut pkg = OpcPackage::new();
        pkg.add_part(Box::new(BlobPart::new(
            name.clone(),
            constants::content_type::OFC_DRAWING.to_owned(),
            b"<sp/>".to_vec(),
        )));
        pkg.get_part_mut(&name)
            .unwrap()
            .rels_mut()
            .get_or_add_ext_rel(constants::relationship_type::HYPERLINK, target);
        match super::markup::check_parts(
            &pkg,
            sheets,
            0,
            ROW_BEFORE_2,
            &Default::default(),
            None,
            None,
        ) {
            Ok(_) => assert!(!moved, "{target}"),
            Err(error) => {
                let text = error.to_string();
                assert!(moved && text.contains(target) && text.contains("drawing1.xml"));
            },
        }
    }
}

#[test]
fn unmodeled_worksheet_references_and_extensions_block_edits() {
    for snippet in [
        r#"<cellWatches><cellWatch r="A5"/></cellWatches>"#,
        r#"<smartTags><cellSmartTags r="A5"/></smartTags>"#,
        r#"<webPublishItems><webPublishItem sourceRef="B2:B5"/></webPublishItems>"#,
        r#"<extLst><ext uri="urn:future"><x:thing xmlns:x="urn:future"/></ext></extLst>"#,
        r#"<scenarios><scenario><inputCells r="A1"/></scenario></scenarios>"#,
        r#"<controls><control/></controls>"#,
        r#"<oleObjects><oleObject link="Sheet1!A1"/></oleObjects>"#,
        r#"<dataConsolidate><dataRefs><dataRef sheet="Sheet1" ref="A1"/></dataRefs></dataConsolidate>"#,
    ] {
        let xml = format!(
            r#"<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><sheetData/>{snippet}</worksheet>"#
        );
        let shift = Shift {
            context: None,
            cuts: &[],
            band: None,
            rows: true,
            at: 0,
            count: 1,
            insert: true,
            live: &[],
            first_cut: 0,
        };
        assert!(
            xml::rewrite(xml.as_bytes(), shift, None, "Sheet1", 0, false).is_err(),
            "{snippet}"
        );
    }
}

#[test]
fn excel_rule_uses_the_corner_outside_both_areas() {
    let path = std::path::Path::new(env!("CARGO_MANIFEST_DIR"))
        .join("../../test-data/ooxml/xlsx/conditional_fmt_origin.xlsx");
    let book = crate::Package::from_bytes(&std::fs::read(path).unwrap()).unwrap();
    let edit = book
        .edit_grid(
            0,
            Change::Delete {
                rows: true,
                start: 2,
                count: 1,
            },
            crate::EditOptions::default(),
        )
        .unwrap();
    let (after, _) = edit.into_parts();
    let sheet = after
        .opc()
        .get_part(&after.workbook_ref().inner.sheets[0].part_uri)
        .unwrap();
    let xml = std::str::from_utf8(sheet.blob()).unwrap();
    assert!(xml.contains(r#"sqref="B3:C5 F1:G2""#));
    assert!(xml.contains(r#"SEARCH("BAC",B1)"#));
}

fn delete_group(body: &str, rows: bool, positions: &[u32]) -> crate::Result<String> {
    let live = super::deletions::plan(
        positions,
        if rows { super::ROWS } else { super::COLUMNS },
        None,
    )
    .unwrap();
    let shift = Shift {
        context: None,
        cuts: &[],
        band: None,
        rows,
        at: *positions.iter().min().unwrap(),
        count: positions.len() as u32,
        insert: false,
        live: &live,
        first_cut: positions[0],
    };
    apply(body, shift, Change::DeleteLines { rows, positions })
}

#[test]
fn multi_area_rules_follow_an_independent_cell_model() {
    // Model each covered cell separately. A relative formula that points
    // at the bounding corner must keep pointing at that corner.
    let mut seed = 13_u32;
    let mut draw = |limit| {
        seed = seed.wrapping_mul(1664525).wrapping_add(1013904223);
        (seed >> 8) % limit
    };
    let label = |r, c| litchi_sheet::Cell::at(r, c).unwrap().a1();
    let corner = |cells: &[(u32, u32)]| {
        label(
            cells.iter().map(|p| p.0).min().unwrap(),
            cells.iter().map(|p| p.1).min().unwrap(),
        )
    };
    for i in 0..300 {
        let mut cells = Vec::new();
        let mut areas = Vec::new();
        for _ in 0..2 + draw(3) {
            let (r, c) = (draw(8), draw(8));
            let (last, right) = (r + draw(3), c + draw(3));
            areas.push(format!("{}:{}", label(r, c), label(last, right)));
            for row in r..=last {
                for col in c..=right {
                    cells.push((row, col));
                }
            }
        }
        let origin = corner(&cells);
        let sqref = areas.join(" ");
        let body = format!(
            r#"<sheetData/><conditionalFormatting sqref="{sqref}"><cfRule><formula>{origin}</formula></cfRule></conditionalFormatting><extLst><ext uri="{{78C0D931-6437-407d-A8EE-F0AAD7539E65}}"><x14:conditionalFormattings><x14:conditionalFormatting><x14:cfRule><xm:f>{origin}</xm:f></x14:cfRule><xm:sqref>{sqref}</xm:sqref></x14:conditionalFormatting></x14:conditionalFormattings></ext></extLst>"#
        );
        let (rows, insert) = (i % 2 == 0, i % 3 == 0);
        let positions = [draw(9), draw(8), draw(7)];
        let ops = if i % 3 == 2 {
            &positions[..]
        } else {
            &positions[..1]
        };
        for &at in ops {
            cells.retain_mut(|(r, c)| {
                let v = if rows { r } else { c };
                if insert && *v >= at {
                    *v += 1;
                } else if !insert {
                    if *v == at {
                        return false;
                    }
                    if *v > at {
                        *v -= 1;
                    }
                }
                true
            });
        }
        let result = if ops.len() > 1 {
            delete_group(&body, rows, ops).unwrap()
        } else {
            rewrite(&body, rows, insert, ops[0])
        };
        if cells.is_empty() {
            assert!(!result.contains("cfRule"));
        } else {
            let expected = corner(&cells);
            for tag in ["formula", "xm:f"] {
                assert!(
                    result.contains(&format!("<{tag}>{expected}</{tag}>")),
                    "{sqref} {ops:?} expected {expected} in {result}"
                );
            }
        }
    }
}

#[test]
fn ambiguous_validation_rejects_only_diverging_references() {
    let body = r#"<sheetData/><dataValidations><dataValidation sqref="B3:C6 F1:G2"><formula1>$A$2</formula1><formula2>B1</formula2></dataValidation></dataValidations>"#;
    assert!(
        delete_group(body, true, &[6, 2])
            .unwrap_err()
            .to_string()
            .contains("validation")
    );
    assert!(delete_group(&body.replace("B1", "B$1"), true, &[6, 2]).is_ok());
    let ext = r#"<sheetData/><extLst><ext uri="{CCE6A557-97BC-4b89-ADB6-D9C93CAAB3DF}"><x14:dataValidations><x14:dataValidation><x14:formula1><xm:f>$B1</xm:f></x14:formula1><xm:sqref>B3:C6 F1:G2</xm:sqref></x14:dataValidation></x14:dataValidations></ext></extLst>"#;
    assert!(
        delete_group(ext, true, &[2])
            .unwrap_err()
            .to_string()
            .contains("validation")
    );
    assert!(delete_group(&body.replace("B3:C6 F1:G2", "A2 B1"), true, &[1, 0]).is_err());
}

#[test]
fn frozen_view_and_filter_keep_their_headers() {
    for (rows, split, first) in [(true, "ySplit", "A2"), (false, "xSplit", "B1")] {
        let body = format!(
            r#"<sheetViews><sheetView topLeftCell="A1"><pane {split}="1" topLeftCell="{first}" state="frozen"/></sheetView></sheetViews><sheetData/>"#
        );
        assert!(rewrite(&body, rows, true, 0).contains(r#"<sheetView topLeftCell="A1">"#));
    }
    let body = r#"<sheetData/><autoFilter ref="A5:C9"/>"#;
    assert!(
        delete_group(body, true, &[1, 3])
            .unwrap_err()
            .to_string()
            .contains("auto filter")
    );
    assert!(
        delete_group(body, true, &[1, 5])
            .unwrap()
            .contains(r#"ref="A4:C7""#)
    );
}

#[test]
fn empty_drawings_and_inert_shape_attributes_do_not_block_edits() {
    let drawing =
        |xml: &[u8], local| litchi_spreadsheet_drawing::grid::drawing(xml, local, "", &|_| true);
    assert!(drawing(br#"<xdr:wsDr xmlns:xdr="urn:drawing"/>"#, true).is_ok());
    let shape = br#"<xdr:wsDr><xdr:oneCellAnchor><xdr:sp macro='' textlink = ""/></xdr:oneCellAnchor></xdr:wsDr>"#;
    assert!(drawing(shape, false).is_ok());
    assert!(drawing(shape, true).is_err());
    assert!(drawing(br#"<sp macro="Sheet1!A1"/>"#, false).is_err());
}

#[test]
fn other_tables_only_block_actual_sheet_references_and_name_the_column() {
    use litchi_opc::{BlobPart, OpcPackage, PackURI, constants::content_type as ct};
    let package = crate::Package::new().unwrap();
    let sheets = &package.workbook_ref().inner.sheets;
    for tag in ["calculatedColumnFormula", "totalsRowFormula"] {
        for formula in [
            "SUM(Sales[Price])",
            r#"IF(A1,"Sheet1!A1",Other!A1)"#,
            "'sheet1'!$A$5",
        ] {
            let xml = format!(
                r#"<table xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" id="1" name="Sales" displayName="Sales" ref="A1:A4"><tableColumns count="1"><tableColumn id="1" name="Price"><{tag}>{formula}</{tag}></tableColumn></tableColumns></table>"#
            );
            let mut pkg = OpcPackage::new();
            pkg.add_part(Box::new(BlobPart::new(
                PackURI::new("/xl/tables/test.xml").unwrap(),
                ct::SML_TABLE.to_owned(),
                xml.into_bytes(),
            )));
            let result = super::markup::check_parts(
                &pkg,
                sheets,
                0,
                ROW_BEFORE_2,
                &Default::default(),
                None,
                None,
            );
            if formula.starts_with('\'') {
                let message = result.unwrap_err().to_string();
                assert!(
                    message.contains("Sales") && message.contains("Price"),
                    "{message}"
                );
            } else {
                result.unwrap();
            }
        }
    }
}

#[test]
fn edge_references_keep_their_last_line_and_filters_follow_the_cells() {
    for (rows, end, area, whole, earlier, later, shorter, moved) in [
        (
            true,
            1_048_575,
            "A1048574:B1048576",
            "A1:B1048576",
            "A1048573:B1048576",
            "A1048575:B1048576",
            "A1048574:B1048575",
            "A1048573:B1048575",
        ),
        (
            false,
            16_383,
            "XFB1:XFD2",
            "A1:XFD2",
            "XFA1:XFD2",
            "XFC1:XFD2",
            "XFB1:XFC2",
            "XFA1:XFC2",
        ),
    ] {
        for (at, insert, want, filter) in [
            (end - 4, false, earlier, moved),
            (end - 1, false, area, shorter),
            (end, false, area, shorter),
            (end - 4, true, later, later),
            (end - 1, true, area, area),
        ] {
            let body = format!(
                r#"<sheetData><row r="4"><c r="D4"><f>SUM({area})+SUM({whole})</f></c></row></sheetData><autoFilter ref="{area}"/><conditionalFormatting sqref="{area}"><cfRule><formula>1</formula></cfRule></conditionalFormatting><dataValidations count="2"><dataValidation sqref="{area}"/><dataValidation sqref="{whole}"/></dataValidations><hyperlinks><hyperlink ref="{area}" location="Sheet1!D4"/></hyperlinks>"#
            );
            let after = rewrite(&body, rows, insert, at);
            assert_eq!(
                after.matches(&format!("sqref=\"{want}\"")).count(),
                2,
                "{after}"
            );
            assert!(after.contains(&format!("sqref=\"{whole}\"")), "{after}");
            assert!(
                after.contains(&format!("hyperlink ref=\"{want}\"")),
                "{after}"
            );
            assert!(
                after.contains(&format!("autoFilter ref=\"{filter}\"")),
                "{after}"
            );
            assert!(
                after.contains(&format!("SUM({want})+SUM({whole})")),
                "{after}"
            );

            let merges = format!(
                r#"<sheetData/><mergeCells count="1"><mergeCell ref="{area}"/></mergeCells>"#
            );
            if insert {
                let shift = Shift {
                    context: None,
                    cuts: &[],
                    band: None,
                    rows,
                    at,
                    count: 1,
                    insert,
                    live: &[],
                    first_cut: 0,
                };
                let row = [NewRow::default()];
                let change = if rows {
                    Change::Rows(at, &row)
                } else {
                    Change::Column(at, None, false)
                };
                let error = apply(&merges, shift, change).unwrap_err();
                assert!(error.to_string().contains("merged range"), "{error}");
            } else {
                let merged = rewrite(&merges, rows, false, at);
                let expected = if at == end - 4 { moved } else { area };
                assert!(
                    merged.contains(&format!("mergeCell ref=\"{expected}\"")),
                    "{merged}"
                );
            }
        }
    }
}

#[test]
fn whole_axes_and_print_areas_survive_the_first_line() {
    for (rows, whole, finite, expected) in [
        (
            true,
            "A1:B1048576",
            "A1048574:B1048576",
            "A1048573:B1048576",
        ),
        (false, "A1:XFD2", "XFB1:XFD2", "XFA1:XFD2"),
    ] {
        for insert in [false, true] {
            let body = format!(
                r#"<sheetData/><dataValidations count="1"><dataValidation sqref="{whole}"/></dataValidations>"#
            );
            let result = rewrite(&body, rows, insert, 0);
            assert!(result.contains(&format!("sqref=\"{whole}\"")), "{result}");
        }
        let input = format!(
            r#"<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><definedNames><definedName name="_xlnm.Print_Area" localSheetId="0">Data!{finite}</definedName><definedName name="Area">Data!{whole}</definedName></definedNames></workbook>"#
        );
        let shift = Shift {
            context: None,
            cuts: &[],
            band: None,
            rows,
            at: 0,
            count: 1,
            insert: false,
            live: &[],
            first_cut: 0,
        };
        let result = xml::rewrite(input.as_bytes(), shift, None, "Data", 0, true)
            .unwrap()
            .unwrap();
        assert_eq!(
            String::from_utf8(result).unwrap(),
            input.replace(finite, expected)
        );
    }
}

#[test]
fn merged_edge_keeps_interior_cuts_until_it_moves() {
    for (rows, last, source, inside_first, before_first, pair) in [
        (
            true,
            1_048_575,
            "A1048574:B1048576",
            "A1048573:B1048575",
            "A1048573:B1048574",
            "A1048575:A1048576",
        ),
        (
            false,
            16_383,
            "XFB1:XFD2",
            "XFA1:XFC2",
            "XFA1:XFB2",
            "XFC1:XFD1",
        ),
    ] {
        let xml = |area: &str| {
            format!(r#"<sheetData/><mergeCells count="1"><mergeCell ref="{area}"/></mergeCells>"#)
        };
        for (positions, expected) in [([last - 1, 3], inside_first), ([3, last - 1], before_first)]
        {
            let output = delete_group(&xml(source), rows, &positions).unwrap();
            assert!(output.contains(expected), "{output}");
        }
        for at in [last - 1, last] {
            assert!(!rewrite(&xml(pair), rows, false, at).contains("mergeCell"));
        }
        for cuts in [[3, last - 1], [last - 1, 3]] {
            assert!(
                !delete_group(&xml(pair), rows, &cuts)
                    .unwrap()
                    .contains("mergeCell")
            );
        }
    }
}

#[test]
fn first_cut_decides_whether_a_last_line_formula_area_survives() {
    for (rows, last, original, shifted) in [
        (true, 1_048_575, "B1048576:C1048576", "B1048575:C1048576"),
        (false, 16_383, "XFD2:XFD3", "XFC2:XFD3"),
    ] {
        let body = format!(
            r#"<sheetData><row r="1"><c r="A1"><f>SUM({original})</f></c></row></sheetData>"#
        );
        for (cuts, expected) in [([3, last - 1], shifted), ([last, 3], "#REF!")] {
            let result = delete_group(&body, rows, &cuts).unwrap();
            assert!(result.contains(&format!("SUM({expected})")), "{result}");
        }
    }
}

fn delete_cells(body: &str, up: bool) -> crate::Result<String> {
    let area = crate::Rect::from_a1("B2:C3").unwrap();
    let shift = Shift {
        context: None,
        cuts: &[],
        band: Some(area),
        rows: up,
        at: 1,
        count: 2,
        insert: false,
        live: &[],
        first_cut: 1,
    };
    apply(body, shift, Change::Cells { area, up })
}

#[test]
fn shifted_cells_take_their_adjusted_formulas_with_them() {
    let body = r#"<sheetData><row r="2"><c r="B2"><v>2</v></c><c r="D2"><f>B2+C4+D2</f></c></row><row r="4"><c r="B4" s="8"><f>LOG10 (B5)+$C$2+A4</f><v>9</v></c></row></sheetData>"#;
    let up = delete_cells(body, true).unwrap();
    assert!(
        up.contains(r#"<c r="B2" s="8"><f>LOG10(B3)+#REF!+A4</f><v>9</v></c>"#),
        "{up}"
    );
    assert!(up.contains("<f>#REF!+C2+D2</f>"), "{up}");
    let left = delete_cells(body, false).unwrap();
    assert!(left.contains(r#"<c r="B2"><f>#REF!+C4+B2</f>"#), "{left}");
    assert!(left.contains("<f>LOG10(B5)+#REF!+A4</f>"), "{left}");
}

#[test]
fn shift_trims_whole_sides_and_splits_rule_ranges() {
    let body = r#"<sheetData><row r="1"><c r="A1"><f>SUM(B2:C5,A2:B4,B3:D3,B2:B3,B4:D4)</f></c></row></sheetData><mergeCells count="1"><mergeCell ref="B5:C5"/></mergeCells><conditionalFormatting sqref="A10:D15"><cfRule><formula>A10</formula></cfRule></conditionalFormatting><dataValidations count="1"><dataValidation sqref="B2:B8"><formula1>B2+$B$6+E2</formula1></dataValidation></dataValidations><hyperlinks><hyperlink ref="B5" location="Sheet1!B6"/></hyperlinks>"#;
    let up = delete_cells(body, true).unwrap();
    for part in [
        "SUM(B2:C3,A2:B4,D3:D3,#REF!,B4:D4)",
        r#"<mergeCell ref="B3:C3""#,
        r#"sqref="A10:A15 D10:D15 B8:C13"><cfRule><formula>A8</formula>"#,
        r#"sqref="B2:B6"><formula1>B2+$B$4+E4</formula1>"#,
        r#"<hyperlink ref="B3" location="Sheet1!B6""#,
    ] {
        assert!(up.contains(part), "{part} in {up}");
    }
    let left = delete_cells(body, false).unwrap();
    assert!(
        left.contains("SUM(B4:C5,A2:B4,B3:B3,#REF!,B4:D4)"),
        "{left}"
    );
    assert!(
        left.contains(r#"sqref="B4:B8"><formula1>B4+$B$6+E4</formula1>"#),
        "{left}"
    );
}

#[test]
fn intact_array_and_data_table_ranges_move_with_their_cells() {
    let body = r#"<sheetData><row r="5"><c r="B5"><f t="array" ref="B5:B6">B7:B8*2</f></c><c r="C5"><f t="dataTable" r1="B8" ref="C5:C6"/></c></row></sheetData>"#;
    let up = delete_cells(body, true).unwrap();
    assert!(
        up.contains(r#"<c r="B3"><f t="array" ref="B3:B4">B5:B6*2</f>"#),
        "{up}"
    );
    assert!(
        up.contains(r#"<c r="C3"><f t="dataTable" r1="B6" ref="C3:C4"/>"#),
        "{up}"
    );
    for bad in [body.replace("B5:B6", "B5:D6"), body.replace("B8\"", "B2\"")] {
        assert!(delete_cells(&bad, true).is_err());
    }
}

#[test]
fn other_sheets_and_names_keep_coordinates_outside_the_shift() {
    let ns = std::str::from_utf8(SPREADSHEETML_NAMESPACE).unwrap();
    let shift = Shift {
        context: None,
        cuts: &[],
        band: Some(crate::Rect::from_a1("A2").unwrap()),
        at: 1,
        count: 1,
        first_cut: 1,
        rows: true,
        insert: false,
        live: &[],
    };
    let ws = format!(
        r#"<worksheet xmlns="{ns}"><dimension ref="A4:B7"/><sheetData><row r="4"><c r="A4"><f>Sheet1!A4+Sheet1!B4+A4</f></c></row></sheetData></worksheet>"#
    );
    let book = format!(
        r#"<workbook xmlns="{ns}"><definedNames><definedName name="Target">Sheet1!$A$4+Sheet1!$B$4+Sheet1!A4+Sheet1!A$4</definedName></definedNames></workbook>"#
    );
    for (src, book, old, new) in [
        (&ws, false, "Sheet1!A4", "Sheet1!A3"),
        (&book, true, "Sheet1!$A$4", "Sheet1!$A$3"),
    ] {
        let out = xml::rewrite(src.as_bytes(), shift, None, "Sheet1", 0, book)
            .unwrap()
            .unwrap();
        assert_eq!(out, src.replace(old, new).as_bytes());
    }
}

#[test]
fn adjacent_rule_cells_that_need_different_formulas_are_refused() {
    for (tag, kind) in [
        ("dataValidation", "validation"),
        ("conditionalFormatting", "conditional format"),
    ] {
        let body =
            format!(r#"<sheetData/><{tag} sqref="B19:C23"><formula>C19+B19</formula></{tag}>"#);
        assert!(
            delete_cells(&body, true)
                .unwrap_err()
                .to_string()
                .contains(kind)
        );
    }
}
