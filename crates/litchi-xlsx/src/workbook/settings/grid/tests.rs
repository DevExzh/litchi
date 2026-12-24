use super::{Change, NewRow, Shift, xml};
use crate::raw::namespace::SPREADSHEETML_NAMESPACE;

fn rewrite(body: &str, rows: bool, insert: bool, start: u32) -> String {
    let shift = Shift {
        rows,
        at: start,
        count: 1,
        insert,
        live: &[],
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
    let ns = std::str::from_utf8(SPREADSHEETML_NAMESPACE).unwrap();
    let source = format!(
        r#"<worksheet xmlns="{ns}" xmlns:x14="http://schemas.microsoft.com/office/spreadsheetml/2009/9/main" xmlns:xm="http://schemas.microsoft.com/office/excel/2006/main">{body}</worksheet>"#
    );
    String::from_utf8(
        xml::rewrite(source.as_bytes(), shift, Some(change), "Sheet1", 0, false)
            .unwrap()
            .unwrap_or_else(|| source.into_bytes()),
    )
    .unwrap()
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
    assert!(after.contains(r#"<col max="2" min="1" width="20" hidden="1"/><col min="3" max="3"/><col max="10" min="4" width="20" hidden="1"/>"#),"{after}");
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
