//! Partial cell formats and formula text through package cell edits.

use litchi_core::sheet::{Cell as _, CellValue};
use litchi_xlsb::builder::{self, Builder};
use litchi_xlsb::cell_values::{BorderLine, Format, Reference};
use litchi_xlsb::package::PackageError;
use litchi_xlsb::package::styles as read;
use litchi_xlsb::styles::{BorderStyle, HorizontalAlignment, VerticalAlignment};
use litchi_xlsb::{Package, Workbook};

fn package() -> Package {
    let mut sheet = builder::Worksheet::new("Data");
    sheet.set_cell(0, 0, 1.5_f64);
    sheet.set_cell(0, 1, "label");
    sheet.set_cell(1, 0, 2.0_f64);
    let mut builder = Builder::new();
    builder.add_worksheet(sheet);
    builder.add_worksheet(builder::Worksheet::new("Other"));
    builder.build().unwrap()
}

fn at(row: u32, column: u32) -> Reference {
    Reference::new(row, column).unwrap()
}

fn style(workbook: &Workbook, row: u32, column: u32) -> u32 {
    workbook
        .worksheet(0)
        .unwrap()
        .get_cell(row, column)
        .map_or(0, litchi_xlsb::Cell::style_id)
}

fn format_all() -> Format {
    let mut format = Format::default();
    format.bold = Some(true);
    format.italic = Some(true);
    format.underline = Some(true);
    format.font_size = Some(14.0);
    format.font_name = Some("Arial".to_owned());
    format.font_color = Some(Some(0xFF1F_4E79));
    format.fill = Some(Some(0xFFFF_EE00));
    format.border_bottom = Some(Some(BorderLine {
        style: BorderStyle::Thick,
        color: Some(0xFF00_0000),
    }));
    format.number_format = Some("0.000".to_owned());
    format.horizontal = Some(HorizontalAlignment::Center);
    format.vertical = Some(VerticalAlignment::Top);
    format.wrap_text = Some(true);
    format.rotation = Some(45);
    format.indent = Some(2);
    format
}

#[test]
fn a_format_change_is_interned_and_reads_back() {
    let source = package();
    let mut edit = source
        .edit_cell_values(0_usize)
        .unwrap()
        .resolve()
        .unwrap()
        .unwrap();
    assert!(edit.set_format(at(0, 0), &format_all()).unwrap());
    // A blank coordinate becomes a formatted blank cell with the same XF.
    assert!(edit.set_format(at(4, 4), &format_all()).unwrap());
    let commit = edit.commit().unwrap();
    assert!(commit.diagnostics().changed());
    let (after, patch) = commit.into_parts();

    let workbook = after.workbook().unwrap();
    let xf_index = style(workbook, 0, 0);
    assert_ne!(xf_index, 0);
    assert_eq!(style(workbook, 4, 4), xf_index, "one interned XF");
    assert_eq!(
        style(workbook, 1, 0),
        style(source.workbook().unwrap(), 1, 0)
    );
    let styles = workbook.styles();
    let xf = styles.get_cell_format(xf_index as usize).unwrap();
    let font = styles.get_font(xf.font_id as usize).unwrap();
    assert!(font.bold && font.italic && font.underline && !font.strike);
    assert_eq!(font.size, 14.0);
    assert_eq!(font.name, "Arial");
    assert_eq!(font.color, Some(0xFF1F_4E79));
    let fill = styles.get_fill(xf.fill_id as usize).unwrap();
    assert_eq!((fill.pattern_type, fill.fg_color), (1, Some(0xFFFF_EE00)));
    let border = styles.get_border(xf.border_id as usize).unwrap();
    let bottom = border.bottom.as_ref().unwrap();
    assert_eq!(
        (bottom.style, bottom.color),
        (read::BorderStyle::Thick, Some(0xFF00_0000))
    );
    assert!(border.top.is_none());
    assert_eq!(styles.get_num_fmt(xf.num_fmt_id), Some("0.000"));
    let alignment = xf.alignment.as_ref().unwrap();
    assert_eq!(alignment.horizontal, read::HorizontalAlignment::Center);
    assert_eq!(alignment.vertical, read::VerticalAlignment::Top);
    assert!(alignment.wrap_text);
    assert_eq!((alignment.rotation, alignment.indent), (45, 2));

    // The values are untouched and the patch replays and inverts exactly.
    assert_eq!(
        workbook
            .worksheet(0)
            .unwrap()
            .get_cell(0, 0)
            .unwrap()
            .value(),
        &CellValue::Float(1.5)
    );
    assert_eq!(
        source
            .apply_cell_values(&patch)
            .unwrap()
            .package()
            .to_bytes()
            .unwrap(),
        after.to_bytes().unwrap()
    );
    assert_eq!(
        after
            .apply_cell_values(&patch.inverse())
            .unwrap()
            .package()
            .to_bytes()
            .unwrap(),
        source.to_bytes().unwrap()
    );
}

#[test]
fn a_partial_change_keeps_every_other_attribute() {
    let source = package();
    let mut first = source
        .edit_cell_values(0_usize)
        .unwrap()
        .resolve()
        .unwrap()
        .unwrap();
    first.set_format(at(0, 0), &format_all()).unwrap();
    let styled = first.commit().unwrap().into_package();
    let mut second = styled
        .edit_cell_values(0_usize)
        .unwrap()
        .resolve()
        .unwrap()
        .unwrap();
    let mut format = Format::default();
    format.bold = Some(false);
    format.border_bottom = Some(None);
    assert!(second.set_format(at(0, 0), &format).unwrap());
    let after = second.commit().unwrap().into_package();
    let workbook = after.workbook().unwrap();
    let styles = workbook.styles();
    let xf = styles
        .get_cell_format(style(workbook, 0, 0) as usize)
        .unwrap();
    let font = styles.get_font(xf.font_id as usize).unwrap();
    assert!(!font.bold && font.italic && font.underline);
    assert_eq!(font.name, "Arial");
    assert!(
        styles
            .get_border(xf.border_id as usize)
            .unwrap()
            .bottom
            .is_none()
    );
    assert_eq!(
        styles.get_fill(xf.fill_id as usize).unwrap().fg_color,
        Some(0xFFFF_EE00)
    );
    assert_eq!(styles.get_num_fmt(xf.num_fmt_id), Some("0.000"));
}

#[test]
fn an_equal_format_is_an_exact_no_op() {
    let source = package();
    let mut first = source
        .edit_cell_values(0_usize)
        .unwrap()
        .resolve()
        .unwrap()
        .unwrap();
    first.set_format(at(0, 0), &format_all()).unwrap();
    let styled = first.commit().unwrap().into_package();
    let mut again = styled
        .edit_cell_values(0_usize)
        .unwrap()
        .resolve()
        .unwrap()
        .unwrap();
    assert!(!again.set_format(at(0, 0), &format_all()).unwrap());
    assert!(!again.set_format(at(0, 0), &Format::default()).unwrap());
    let commit = again.commit().unwrap();
    assert!(!commit.diagnostics().changed());
    assert!(commit.patch().is_noop());
    assert_eq!(
        commit.into_package().to_bytes().unwrap(),
        styled.to_bytes().unwrap()
    );
}

#[test]
fn built_in_number_formats_keep_their_identifier_and_invalid_values_are_refused() {
    let source = package();
    let mut edit = source
        .edit_cell_values(0_usize)
        .unwrap()
        .resolve()
        .unwrap()
        .unwrap();
    let mut format = Format::default();
    format.number_format = Some("0.00%".to_owned());
    edit.set_format(at(0, 0), &format).unwrap();
    let after = edit.commit().unwrap().into_package();
    let workbook = after.workbook().unwrap();
    let xf = workbook
        .styles()
        .get_cell_format(style(workbook, 0, 0) as usize)
        .unwrap()
        .clone();
    assert_eq!(xf.num_fmt_id, 10);

    let mut edit = source
        .edit_cell_values(0_usize)
        .unwrap()
        .resolve()
        .unwrap()
        .unwrap();
    for invalid in [
        {
            let mut f = Format::default();
            f.font_size = Some(0.5);
            f
        },
        {
            let mut f = Format::default();
            f.font_name = Some(String::new());
            f
        },
        {
            let mut f = Format::default();
            f.rotation = Some(200);
            f
        },
    ] {
        assert!(matches!(
            edit.set_format(at(0, 0), &invalid),
            Err(PackageError::InvalidFormat(_))
        ));
    }
    assert!(edit.commit().unwrap().patch().is_noop());
}

fn formula(workbook: &Workbook, row: u32, column: u32) -> (String, Option<CellValue>) {
    let sheet = workbook.worksheet(0).unwrap();
    let cell = sheet.get_cell(row, column).unwrap();
    match cell.value() {
        CellValue::Formula {
            formula,
            cached_value,
            ..
        } => (formula.clone(), cached_value.as_deref().cloned()),
        other => panic!("not a formula: {other:?}"),
    }
}

#[test]
fn formula_text_compiles_into_new_value_and_formula_cells() {
    let source = package();
    let mut edit = source
        .edit_cell_values(0_usize)
        .unwrap()
        .resolve()
        .unwrap()
        .unwrap();
    assert!(edit.set_formula_text(at(2, 0), "=SUM(A1:A2)*2").unwrap());
    assert!(edit.set_formula_text(at(1, 0), "A1+1").unwrap());
    let after = edit.commit().unwrap().into_package();
    let workbook = after.workbook().unwrap();
    let (text, cache) = formula(workbook, 2, 0);
    // Reads render binary operators fully parenthesized.
    assert_eq!(text, "(SUM(A1:A2)*2)");
    assert_eq!(cache, Some(CellValue::String(String::new())));
    let (text, cache) = formula(workbook, 1, 0);
    assert_eq!(text, "(A1+1)");
    assert_eq!(cache, Some(CellValue::Float(2.0)), "the value is the cache");
    let sheet = workbook.worksheet(0).unwrap();
    assert_eq!(sheet.get_cell(2, 0).unwrap().formula_flags(), Some(0x0002));

    // Replacing the formula text keeps the cache; the same text is a no-op.
    let mut edit = after
        .edit_cell_values(0_usize)
        .unwrap()
        .resolve()
        .unwrap()
        .unwrap();
    assert!(!edit.set_formula_text(at(1, 0), "A1+1").unwrap());
    assert!(edit.set_formula_text(at(1, 0), "A1+2").unwrap());
    let replaced = edit.commit().unwrap().into_package();
    let (text, cache) = formula(replaced.workbook().unwrap(), 1, 0);
    assert_eq!(text, "(A1+2)");
    assert_eq!(cache, Some(CellValue::Float(2.0)));
}

#[test]
fn formulas_needing_workbook_context_are_refused_before_staging() {
    let source = package();
    let mut edit = source
        .edit_cell_values(0_usize)
        .unwrap()
        .resolve()
        .unwrap()
        .unwrap();
    for text in ["Other!A1", "SUM(Missing)", "=("] {
        let error = edit.set_formula_text(at(3, 3), text).unwrap_err();
        assert!(
            matches!(
                error,
                PackageError::Refused(_) | PackageError::InvalidFormula(_)
            ),
            "{text}: {error:?}"
        );
    }
    assert!(edit.commit().unwrap().patch().is_noop());
}

#[test]
fn first_custom_format_precedes_fonts_and_reuses_its_id() {
    use litchi_xlsb::raw::{Limits, Records, kind};
    let source = Package::from_bytes(include_bytes!(
        "../../../test-data/libreoffice-core/sc/qa/unit/data/xlsb/tdf94627.xlsb"
    ))
    .unwrap();
    let mut edit = source
        .edit_cell_values(0)
        .unwrap()
        .resolve()
        .unwrap()
        .unwrap();
    let mut format = Format::default();
    format.number_format = Some("0.0000\" q\"".into());
    assert!(edit.set_format(at(0, 0), &format).unwrap());
    assert!(!edit.set_format(at(0, 0), &format).unwrap());
    let (after, patch) = edit.commit().unwrap().into_parts();
    let uri = litchi_opc::PackURI::new("/xl/styles.bin").unwrap();
    let data = after.opc_package().get_part(&uri).unwrap().blob();
    let mut records = Records::new(data, Limits::DEFAULT).map(Result::unwrap);
    assert_eq!(records.next().unwrap().kind(), kind::BEGIN_STYLE_SHEET);
    let begin = records.next().unwrap();
    assert_eq!(begin.kind(), kind::BEGIN_FMTS);
    assert_eq!(begin.payload(), &1u32.to_le_bytes());
    let fmt = records.next().unwrap();
    assert_eq!(fmt.kind(), kind::FMT);
    assert_eq!(fmt.payload()[..2], 164u16.to_le_bytes());
    assert_eq!(records.next().unwrap().kind(), kind::END_FMTS);
    assert_eq!(records.next().unwrap().kind(), kind::BEGIN_FONTS);
    let mut again = after
        .edit_cell_values(0)
        .unwrap()
        .resolve()
        .unwrap()
        .unwrap();
    assert!(!again.set_format(at(0, 0), &format).unwrap());
    assert_eq!(
        again.commit().unwrap().into_package().to_bytes().unwrap(),
        after.to_bytes().unwrap()
    );
    assert_eq!(
        after
            .apply_cell_values(&patch.inverse())
            .unwrap()
            .into_package()
            .to_bytes()
            .unwrap(),
        source.to_bytes().unwrap()
    );
}

#[test]
fn cell_format_materializes_absent_style_resources_without_restyling_its_neighbour() {
    use litchi_opc::PackURI;
    use litchi_xlsb::raw::{Limits, Records, kind};
    let uri = PackURI::new("/xl/styles.bin").unwrap();
    for part_missing in [false, true] {
        let mut opc = package().into_opc();
        if part_missing {
            let book = opc
                .get_part_mut(&PackURI::new("/xl/workbook.bin").unwrap())
                .unwrap();
            let id = book
                .rels()
                .iter()
                .find(|r| r.target_ref() == "styles.bin")
                .unwrap()
                .r_id()
                .to_string();
            book.rels_mut().remove(&id);
            opc.remove_part(&uri);
        } else {
            let part = opc.get_part_mut(&uri).unwrap();
            let mut data = part.blob().to_vec();
            let offset = |k| {
                Records::new(&data, Limits::DEFAULT)
                    .map(Result::unwrap)
                    .find(|r| r.kind() == k)
                    .unwrap()
                    .offset()
            };
            data.drain(offset(kind::BEGIN_FONTS)..offset(kind::BEGIN_CELL_STYLE_XFS));
            part.set_blob(data);
        }
        let source = Package::from_opc(opc).unwrap();
        let mut edit = source
            .edit_cell_values(0)
            .unwrap()
            .resolve()
            .unwrap()
            .unwrap();
        assert!(edit.set_format(at(0, 0), &format_all()).unwrap());
        let (after, patch) = edit.commit().unwrap().into_parts();
        let workbook = after.workbook().unwrap();
        assert_eq!(style(workbook, 1, 0), 0);
        let table = workbook.styles();
        let xf = table
            .get_cell_format(style(workbook, 0, 0) as usize)
            .unwrap();
        assert!(xf.font_id > 0 && xf.fill_id > 0 && xf.border_id > 0);
        assert_eq!(table.get_num_fmt(xf.num_fmt_id), Some("0.000"));
        assert_eq!(
            after
                .apply_cell_values(&patch.inverse())
                .unwrap()
                .into_package()
                .to_bytes()
                .unwrap(),
            source.to_bytes().unwrap()
        );
    }
}

#[test]
fn equal_text_repairs_old_formula_tokens_and_preserves_excel_tokens() {
    use litchi_xlsb::formula::ParsedFormula;
    let mut sheet = builder::Worksheet::new("Sheet1");
    let values = [
        (
            "COLUMN(B1)",
            vec![0x44, 0, 0, 0, 0, 1, 0xc0, 0x42, 1, 9, 0],
            true,
        ),
        (
            "IFERROR(1,2)",
            vec![
                0x1e, 1, 0, 0x19, 0x80, 7, 0, 0x1e, 2, 0, 0x19, 8, 2, 0, 0x41, 0xe0, 1,
            ],
            true,
        ),
        (
            "CHOOSE(2,10,20)",
            vec![
                0x1e, 2, 0, 0x19, 4, 2, 0, 6, 0, 7, 0, 14, 0, 0x1e, 10, 0, 0x19, 8, 10, 0, 0x1e,
                20, 0, 0x19, 8, 3, 0, 0x42, 3, 100, 0,
            ],
            true,
        ),
        (
            "SUM(A1:A2)",
            vec![
                0x25, 0, 0, 0, 0, 1, 0, 0, 0, 0, 0xc0, 0, 0xc0, 0x19, 0x10, 0, 0,
            ],
            false,
        ),
    ];
    for (row, (_, tokens, repair)) in (0..).zip(&values) {
        sheet.set_cell_formula_binary(
            row,
            3,
            0.0.into(),
            ParsedFormula {
                rgce: tokens.clone(),
                rgcb: Vec::new(),
            },
            *repair,
            0,
        );
    }
    let mut builder = Builder::new();
    builder.add_worksheet(sheet);
    let package = builder.build().unwrap();
    let mut edit = package
        .edit_cell_values(0)
        .unwrap()
        .resolve()
        .unwrap()
        .unwrap();
    for (row, (text, _, repair)) in (0..).zip(values) {
        assert_eq!(formula(package.workbook().unwrap(), row, 3).0, text);
        assert_eq!(
            edit.set_formula_text(at(row, 3), text).unwrap(),
            repair,
            "{text}"
        );
        assert!(!edit.set_formula_text(at(row, 3), text).unwrap());
    }
    let after = edit.commit().unwrap().into_package();
    let mut edit = after
        .edit_cell_values(0)
        .unwrap()
        .resolve()
        .unwrap()
        .unwrap();
    assert!(edit.set_formula_text(at(0, 3), "ROW(B1)").unwrap());
    assert!(edit.set_formula_text(at(0, 3), "COLUMN(B1)").unwrap());
    assert!(edit.commit().unwrap().patch().is_noop());
}

#[test]
fn displayed_reference_errors_keep_their_original_tokens() {
    use litchi_xlsb::formula::ParsedFormula;
    let mut sheet = builder::Worksheet::new("Sheet1");
    for (row, (token, width)) in (0..).zip([(0x4a, 7), (0x4b, 13), (0x5c, 9), (0x5d, 15)]) {
        // IFERROR(#REF!,2) as a reference error followed by Excel's jump.
        let mut rgce = vec![token];
        rgce.resize(width, 0);
        rgce.extend([0x19, 0x80, 3, 0, 0x1e, 2, 0, 0x19, 8, 2, 0, 0x41, 0xe0, 1]);
        sheet.set_cell_formula_binary(
            row,
            3,
            2.0.into(),
            ParsedFormula { rgce, rgcb: vec![] },
            false,
            0,
        );
    }
    let mut builder = Builder::new();
    builder.add_worksheet(sheet);
    let package = builder.build().unwrap();
    let mut edit = package
        .edit_cell_values(0)
        .unwrap()
        .resolve()
        .unwrap()
        .unwrap();
    for row in 0..4 {
        let text = formula(package.workbook().unwrap(), row, 3).0;
        assert_eq!(text, "IFERROR(#REF!,2)");
        assert!(!edit.set_formula_text(at(row, 3), &text).unwrap());
    }
    assert!(edit.commit().unwrap().patch().is_noop());
}
