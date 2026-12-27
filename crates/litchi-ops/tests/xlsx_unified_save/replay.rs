use super::*;
use litchi_ops::{BatchMode, Key};
use std::fmt::Write as _;

fn source(body: &str) -> File {
    let xml = format!(r#"<worksheet xmlns="{MAIN}">{body}</worksheet>"#);
    open_bytes_owner(package_with(false, &xml), false)
}

fn replay(file: &File) -> String {
    let dump = file.dump().unwrap();
    let result = create(FileFormat::Xlsx)
        .unwrap()
        .batch(dump.items(), BatchMode::Atomic)
        .unwrap();
    let bytes = result.file().to_bytes().unwrap();
    String::from_utf8(member(&bytes, "xl/worksheets/sheet1.xml")).unwrap()
}

fn layout(rows: &[usize], columns: usize, values: bool) -> File {
    let mut xml = String::new();
    if columns > 0 {
        xml.push_str("<cols>");
        for i in 1..=columns {
            write!(
                xml,
                r#"<col min="{i}" max="{i}" width="{}" customWidth="1"/>"#,
                10 + i % 2
            )
            .unwrap();
        }
        xml.push_str("</cols>");
    }
    xml.push_str("<sheetData>");
    let mut i = 0;
    for (band, &count) in rows.iter().enumerate() {
        for _ in 0..count {
            i += 1;
            write!(
                xml,
                r#"<row r="{i}" ht="{}" customHeight="1">"#,
                18 + band % 2
            )
            .unwrap();
            if values && i % 1000 == 0 {
                write!(xml, r#"<c r="A{i}"><v>{i}</v></c>"#).unwrap();
            }
            xml.push_str("</row>");
        }
    }
    xml.push_str("</sheetData>");
    source(&xml)
}

#[test]
fn consecutive_bands_are_split_by_expansion_and_keep_their_cells() {
    for bands in [&[10001][..], &[3500, 3500, 3500], &[65537]] {
        let book = layout(bands, 0, true);
        let dump = book.dump().unwrap();
        let heights = dump
            .items()
            .iter()
            .filter(|i| {
                i.props
                    .as_ref()
                    .is_some_and(|p| p.get(Key::wire("height")).is_some())
            })
            .count();
        assert_eq!(
            heights,
            bands.iter().map(|n| n.div_ceil(65536)).sum::<usize>()
        );
        assert!(dump.warnings().is_empty());
        let sheet = replay(&book);
        assert_eq!(sheet.matches(" ht=").count(), bands.iter().sum::<usize>());
        assert_eq!(
            sheet.matches("<v>").count(),
            bands.iter().sum::<usize>() / 1000
        );
    }
}
#[test]
fn disjoint_breaks_at_the_same_position_warn_once_per_axis() {
    let breaks = r#"<brk id="8" min="0" max="2" man="1"/><brk id="8" min="4" max="9" man="1"/><brk id="12" min="1" max="3" man="1"/>"#;
    let file = source(&format!(
        "<sheetData/><rowBreaks count=\"3\" manualBreakCount=\"3\">{breaks}</rowBreaks><colBreaks count=\"3\" manualBreakCount=\"3\">{breaks}</colBreaks>"
    ));
    let sheet = replay(&file);
    assert_eq!(sheet.matches("<brk ").count(), 4);
    let dump = file.dump().unwrap();
    for kind in ["rowbreak", "colbreak"] {
        let path = format!("/sheet[1]/{kind}[2]");
        assert_eq!(
            dump.warnings()
                .iter()
                .filter(|w| w.message().contains(&path))
                .count(),
            1
        );
    }
}
#[test]
fn columns_precede_expanding_rows_and_fit_the_history() {
    for (rows, cols) in [(9999, 220), (0, 350)] {
        let book = layout(&[rows], cols, false);
        let sheet = replay(&book);
        assert_eq!(sheet.matches(" ht=").count(), rows);
        assert_eq!(sheet.matches("<col ").count(), cols);
        assert!(book.dump().unwrap().warnings().is_empty());
    }
}

#[test]
fn row_heights_between_cells_leave_room_for_the_layout() {
    let mut xml = String::from(r#"<cols><col min="1" max="1" width="31"/></cols><sheetData>"#);
    for i in 1..=3000 {
        write!(
            xml,
            r#"<row r="{i}" ht="{}" customHeight="1"><c r="A{i}"><v>{i}</v></c></row>"#,
            17 + i % 2
        )
        .unwrap();
    }
    xml.push_str(r#"</sheetData><mergeCells count="1"><mergeCell ref="C1:D1"/></mergeCells><pageMargins left="0.55" right="0.55" top="1" bottom="1" header="0.25" footer="0.25"/>"#);
    let book = source(&xml);
    assert!(book.dump().unwrap().warnings().is_empty());
    let sheet = replay(&book);
    for kept in ["width=\"31\"", "C1:D1", "left=\"0.55\""] {
        assert!(sheet.contains(kept), "{kept}");
    }
}

#[test]
fn many_short_sheets_keep_their_layout() {
    let file = create(FileFormat::Xlsx).unwrap();
    let bytes = settings::modify(&file.to_bytes().unwrap(), |parts| {
        let sheet=parts.get("xl/worksheets/sheet1.xml").unwrap().replace("<sheetData/>",r#"<sheetViews><sheetView showGridLines="0" zoomScale="130" workbookViewId="0"/></sheetViews><cols><col min="1" max="1" width="13"/><col min="2" max="2" width="14"/><col min="3" max="3" width="15"/><col min="4" max="4" width="16"/></cols><sheetData><row r="1"><c r="A1"><v>1</v></c></row><row r="2"><c r="A2"><v>2</v></c></row></sheetData><pageMargins left="0.55" right="0.55" top="1" bottom="1" header="0.25" footer="0.25"/>"#);
        for i in 1..=100 {
            parts.insert(format!("xl/worksheets/sheet{i}.xml"), sheet.clone());
            if i == 1 {
                continue;
            }
            for (path, end, tag) in [
                (
                    "xl/workbook.xml",
                    "</sheets>",
                    format!(
                        r#"<sheet name="S{i}" sheetId="{i}" r:id="rId{}"/>"#,
                        100 + i
                    ),
                ),
                (
                    "xl/_rels/workbook.xml.rels",
                    "</Relationships>",
                    format!(
                        r#"<Relationship Id="rId{}" Type="{REL}/worksheet" Target="worksheets/sheet{i}.xml"/>"#,
                        100 + i
                    ),
                ),
                (
                    "[Content_Types].xml",
                    "</Types>",
                    format!(
                        r#"<Override PartName="/xl/worksheets/sheet{i}.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>"#
                    ),
                ),
            ] {
                let xml = parts.get_mut(path).unwrap();
                xml.insert_str(xml.find(end).unwrap(), &tag);
            }
        }
    });
    let dump = open_bytes_owner(bytes, false).dump().unwrap();
    assert_eq!(dump.items().len(), 901);
    assert!(dump.warnings().is_empty());
    let result = file.batch(dump.items(), BatchMode::Atomic).unwrap();
    let last = String::from_utf8(member(
        &result.file().to_bytes().unwrap(),
        "xl/worksheets/sheet100.xml",
    ))
    .unwrap();
    assert_eq!(last.matches("<col ").count(), 4);
    assert!(last.contains("zoomScale=\"130\"") && last.contains("pageMargins"));
}

#[test]
fn punctuation_in_a_string_does_not_reorder_sheets() {
    let source = create(FileFormat::Xlsx)
        .unwrap()
        .add(
            "/",
            litchi_ops::NewNode::wire("sheet").prop(Key::wire("name"), "Later"),
        )
        .unwrap()
        .file;
    for (formula, first) in [("LEN(\"!\")", false), ("Later!A1", true)] {
        let file = source
            .set("/Sheet1/B1", props! {Key::wire("formula")=>formula})
            .unwrap();
        let dump = file.dump().unwrap();
        let add = dump
            .items()
            .iter()
            .position(|i| i.kind.as_deref() == Some("sheet"))
            .unwrap();
        let cell = dump
            .items()
            .iter()
            .position(|i| i.path.as_deref() == Some("/sheet[1]/B1"))
            .unwrap();
        assert_eq!(add < cell, first);
    }
}
#[test]
fn names_are_declared_in_binding_order_and_cycles_are_diagnosed() {
    let xml = create(FileFormat::Xlsx).unwrap().to_bytes().unwrap();
    let xml = settings::modify(&xml, |parts| {
        parts.insert("xl/worksheets/sheet1.xml".into(),format!(r#"<worksheet xmlns="{MAIN}"><sheetData><row r="1"><c r="B1"><f>SUM(AliasRange)</f></c><c r="C1"><f>SUM(LoopA)</f></c></row></sheetData></worksheet>"#));
        let book = parts.get_mut("xl/workbook.xml").unwrap();
        *book=book.replace("</sheets>",r#"</sheets><definedNames><definedName name="AliasRange">Entries</definedName><definedName name="Entries">Sheet1!$A$1:$A$2</definedName><definedName name="LoopA">LoopB</definedName><definedName name="LoopB">LoopA</definedName></definedNames>"#);
    });
    let file = open_bytes_owner(xml, false);
    let dump = file.dump().unwrap();
    let names: Vec<_> = dump
        .items()
        .iter()
        .filter(|i| i.kind.as_deref() == Some("namedrange"))
        .map(|i| {
            i.props
                .as_ref()
                .unwrap()
                .get(Key::wire("name"))
                .unwrap()
                .as_text()
                .unwrap()
        })
        .collect();
    assert_eq!(names, ["Entries", "AliasRange"]);
    for what in ["LoopA", "C1"] {
        assert!(dump.warnings().iter().any(|w| w.message().contains(what)));
    }
    assert!(replay(&file).contains("SUM(AliasRange)"));
}
#[test]
fn external_indexes_do_not_survive_without_their_link_parts() {
    let book = open_bytes_owner(
        include_bytes!(
            "../../../../test-data/libreoffice-core/sc/qa/unit/data/xlsx/external-refs.xlsx"
        )
        .to_vec(),
        false,
    );
    let xml = replay(&book);
    assert!(!xml.contains("[1]Sheet1!"));
    assert!(xml.contains("Andy"));
    let local = source(
        r#"<sheetData><row r="1"><c r="A1"><f>LEN("[1]Sheet1!A2")</f></c></row></sheetData>"#,
    );
    assert!(replay(&local).contains("[1]Sheet1!A2"));
    assert!(
        book.dump()
            .unwrap()
            .warnings()
            .iter()
            .any(|w| w.message().contains("external") && w.message().contains("A1"))
    );
}
#[test]
fn scrolled_panes_freeze_the_split_counts() {
    for (split, top, expected) in [
        (r#"ySplit="1""#, "A15", "A2"),
        (r#"xSplit="1" ySplit="2""#, "E11", "B3"),
    ] {
        let book = source(&format!(
            r#"<sheetViews><sheetView workbookViewId="0"><pane {split} state="frozen" topLeftCell="{top}"/></sheetView></sheetViews><sheetData/>"#
        ));
        assert!(replay(&book).contains(&format!("topLeftCell=\"{expected}\"")));
        assert!(
            book.dump()
                .unwrap()
                .warnings()
                .iter()
                .any(|w| w.message().contains("scroll"))
        );
    }
}
#[test]
fn protected_dimensions_name_the_callers_key() {
    let file = source(r#"<sheetData/><sheetProtection sheet="1"/>"#);
    for (target, key, value) in [
        ("B:D", "WiDtH", "14"),
        ("2:4", "HeiGHt", "24pt"),
        ("row[2]", "HeiGHt", "24pt"),
        ("col[B]", "WiDtH", "14"),
    ] {
        let path = format!("/sheet[1]/{target}");
        let err = file
            .set(
                path.as_str(),
                props! {Key::wire(key)=>value,Key::wire("HiDdEn")=>true},
            )
            .unwrap_err();
        assert_eq!(err.code(), Code::DocumentProtected);
        assert_eq!(err.property_wire(), Some(key));
    }
}
#[test]
fn protection_follows_content_and_warns_for_verifiers() {
    for password in ["", r#" password="1234""#] {
        let file = source(&format!(
            r#"<cols><col min="1" max="2" width="20"/></cols><sheetData><row r="1"><c r="A1"><v>42</v></c></row></sheetData><sheetProtection sheet="1"{password}/>"#
        ));
        let xml = replay(&file);
        assert!(xml.contains("<sheetProtection") && xml.contains("width=\"20\""));
        assert_eq!(
            file.dump().unwrap().warnings().len(),
            usize::from(!password.is_empty())
        );
    }
}
#[test]
fn defaults_print_and_filter_have_independent_outcomes() {
    let book = source(
        r#"<sheetFormatPr defaultRowHeight="26" defaultColWidth="21" zeroHeight="1"/><sheetData/><autoFilter ref="A1:A3"><filterColumn colId="0"><filters><filter val="3"/></filters></filterColumn></autoFilter><printOptions gridLines="1" headings="1" horizontalCentered="1"/><pageSetup paperSize="9" firstPageNumber="3" useFirstPageNumber="1"/>"#,
    );
    assert!(replay(&book).contains("val=\"3\""));
    let dump = book.dump().unwrap();
    for key in ["defaults", "print options", "page setup"] {
        assert_eq!(
            dump.warnings()
                .iter()
                .filter(|w| w.message().contains(key))
                .count(),
            1
        );
    }
}
#[test]
fn a_skipped_filter_does_not_mask_other_columns() {
    let file = source(
        r#"<sheetData/><autoFilter ref="A1:B5"><filterColumn colId="0"><filters/></filterColumn><filterColumn colId="1"><customFilters><customFilter operator="greaterThan" val="7"/></customFilters></filterColumn></autoFilter>"#,
    );
    let dump = file.dump().unwrap();
    assert!(
        dump.warnings()
            .iter()
            .any(|w| w.message().contains("filter criteria"))
    );
    let xml = replay(&file);
    assert!(xml.contains("greaterThan") && xml.contains("val=\"7\""));
}

#[test]
fn a_covered_value_does_not_block_unrelated_merges() {
    let file = source(
        r#"<sheetData><row r="1"><c r="B1"><v>12</v></c></row></sheetData><mergeCells count="2"><mergeCell ref="A1:B1"/><mergeCell ref="C1:D1"/></mergeCells>"#,
    );
    let xml = replay(&file);
    assert!(xml.contains("C1:D1") && !xml.contains("A1:B1") && xml.contains("<v>12</v>"));
    assert!(
        file.dump()
            .unwrap()
            .warnings()
            .iter()
            .any(|w| w.message().contains("merged ranges"))
    );
}

#[test]
fn a_refused_formula_skips_only_its_own_validation() {
    let file = source(
        r#"<sheetData/><dataValidations count="2">
        <dataValidation type="custom" sqref="A1"><formula1>(B1,C1)</formula1></dataValidation>
        <dataValidation type="list" sqref="A2"><formula1>"B1,C1"</formula1></dataValidation>
        </dataValidations>"#,
    );
    let dump = file.dump().unwrap();
    assert_eq!(
        dump.warnings()
            .iter()
            .filter(|w| w.message().contains("data validations"))
            .count(),
        1
    );
    let xml = replay(&file);
    assert!(xml.contains(r#"sqref="A2""#));
    assert!(!xml.contains(r#"sqref="A1""#));
}
