//! Compare the complete, bounded grid admitted by the Calc reader. Workbook
//! style ids, shared string indices and column runs are local to each file.
use super::{FileFormat, Recorder, Result, read};
use crate::Category;
use crate::shared::odf::equivalence::{Check, locale_independent, require};
use crate::sheet::{model::*, ods};
use litchi_core::sheet::CellValue;
use litchi_sheet::number_format;

pub(super) fn check(
    input: &[u8],
    output: &[u8],
    target: FileFormat,
    rec: &mut Recorder<'_>,
) -> Result<Check<()>> {
    let source = ods::read::comparison(input, target, rec)?;
    let dest = read(target, FileFormat::Ods, output, rec)?;
    Ok(require(
        dest.ods_details.hidden_rows.is_empty(),
        Category::Dimensions,
    )
    .and_then(|()| compare(&source, &dest.workbook, target)))
}

fn compare(a: &Workbook, b: &Workbook, target: FileFormat) -> Check<()> {
    require(
        a.sheets.len() == b.sheets.len()
            && !a.sheets.is_empty()
            && a.first_visible_sheet == b.first_visible_sheet
            && a.active_sheet == b.active_sheet,
        Category::SheetViews,
    )?;
    require(a.protection == b.protection, Category::Protection)?;
    require(a.date1904 == b.date1904, Category::Calculation)?;
    require(
        a.names.is_empty() && b.names.is_empty(),
        Category::DefinedNames,
    )?;
    require(
        a.external_books.is_empty() && b.external_books.is_empty(),
        Category::ExternalLinks,
    )?;
    let digit = ods::read::default_digit_width(&b.styles, target).ok_or(Category::Dimensions)?;
    // Unstored and covered positions share XF zero. Neither side of the
    // fixed-grid profile may override it with a row or column default.
    style(&a.styles, 0, &b.styles, 0)?;
    for (i, (left, right)) in a.sheets.iter().zip(&b.sheets).enumerate() {
        sheet(left, right, i == a.active_sheet, target, digit)?;
        require(left.cells.len() == right.cells.len(), Category::Cells)?;
        for (x, y) in left.cells.iter().zip(&right.cells) {
            require(
                (x.row, x.column) == (y.row, y.column)
                    && left.rows.contains_key(&x.row)
                    && left
                        .columns
                        .iter()
                        .any(|s| (s.first..=s.last).contains(&x.column)),
                Category::Cells,
            )?;
            require(x.formula == y.formula, Category::Formulas)?;
            let value = value_of(a, x)?;
            let actual = value_of(b, y)?;
            require(value == actual, Category::Cells)?;
            let (before, after) = style(&a.styles, x.xf, &b.styles, y.xf)?;
            require(
                locale_independent(before, &value)
                    && number_format::display(&value, before, a.date1904).to_string()
                        == number_format::display(&actual, after, b.date1904).to_string(),
                Category::NumberFormats,
            )?;
        }
    }
    Ok(())
}

fn value_of(book: &Workbook, cell: &Cell) -> Check<CellValue> {
    match cell.value {
        Value::Blank => Ok(CellValue::Empty),
        Value::Number(n) if n.is_finite() => Ok(CellValue::Float(n)),
        Value::Text(i) => {
            let text = book.strings.get(i as usize).ok_or(Category::Cells)?;
            require(
                text.runs.is_empty() && text.phonetic.is_none(),
                Category::CharacterFormatting,
            )?;
            Ok(CellValue::String(text.text.clone()))
        },
        _ => Err(Category::Cells),
    }
}

fn code<'a>(s: &'a Styles, xf: &Xf) -> Check<&'a str> {
    let id = xf.number_format;
    s.number_formats
        .iter()
        .find(|(i, _)| *i == id)
        .map(|(_, code)| code.as_str())
        .or_else(|| number_format::builtin(id.into()))
        .ok_or(Category::NumberFormats)
}

fn style<'a, 'b>(a: &'a Styles, i: u32, b: &'b Styles, j: u32) -> Check<(&'a str, &'b str)> {
    let x = a.cell_xfs.get(i as usize).ok_or(Category::CellStyles)?;
    let y = b.cell_xfs.get(j as usize).ok_or(Category::CellStyles)?;
    let codes = (code(a, x)?, code(b, y)?);
    require(
        codes.0 == codes.1 && locale_independent(codes.0, &CellValue::Empty),
        Category::NumberFormats,
    )?;
    require(
        (x.locked, x.hidden) == (y.locked, y.hidden),
        Category::Protection,
    )?;
    require(
        x.alignment == y.alignment && x.quote_prefix == y.quote_prefix,
        Category::CellStyles,
    )?;
    require(
        a.fonts.get(x.font as usize).ok_or(Category::Fonts)?
            == b.fonts.get(y.font as usize).ok_or(Category::Fonts)?,
        Category::Fonts,
    )?;
    require(
        a.fills.get(x.fill as usize).ok_or(Category::CellStyles)?
            == b.fills.get(y.fill as usize).ok_or(Category::CellStyles)?
            && a.borders
                .get(x.border as usize)
                .ok_or(Category::CellStyles)?
                == b.borders
                    .get(y.border as usize)
                    .ok_or(Category::CellStyles)?,
        Category::CellStyles,
    )?;
    Ok(codes)
}

/// Bounded by the same sixteen columns as the input profile. Compare
/// every position even when the writer split or coalesced a span.
fn columns(s: &Sheet, encoded: Option<(FileFormat, u16)>) -> Check<Vec<(u32, bool)>> {
    let mut columns = Vec::new();
    for span in &s.columns {
        require(
            span.first as usize == columns.len()
                && span.first <= span.last
                && span.last < 16
                && span.xf.is_none()
                && span.outline == 0
                && !span.collapsed,
            Category::Dimensions,
        )?;
        let width = span.width.ok_or(Category::Dimensions)?;
        require(width.is_finite() && width > 0., Category::Dimensions)?;
        let twips = match encoded {
            None => width,
            Some((FileFormat::Xls, digit)) => (width * f64::from(digit)).floor(),
            Some((_, digit)) => (width * f64::from(digit)).round(),
        };
        columns.resize(span.last as usize + 1, (twips as u32, span.hidden));
    }
    require(!columns.is_empty(), Category::Dimensions)?;
    Ok(columns)
}

fn sheet(a: &Sheet, b: &Sheet, active: bool, target: FileFormat, digit: u16) -> Check<()> {
    require(
        a.kind == b.kind
            && a.name == b.name
            && a.visibility == b.visibility
            && a.tab_color == b.tab_color,
        Category::SheetViews,
    )?;
    require(a.protection == b.protection, Category::Protection)?;
    // Producers often select the active tab explicitly.
    let mut view = a.view.clone();
    view.selected |= active;
    require(view == b.view || a.view == b.view, Category::SheetViews)?;
    require(a.merges == b.merges, Category::Merges)?;
    require(
        a.conditional_formats.is_empty() && b.conditional_formats.is_empty(),
        Category::ConditionalFormatting,
    )?;
    require(
        a.validations.is_empty() && b.validations.is_empty(),
        Category::DataValidation,
    )?;
    require(
        a.comments.is_empty() && b.comments.is_empty(),
        Category::Comments,
    )?;
    require(
        a.hyperlinks.is_empty() && b.hyperlinks.is_empty(),
        Category::Hyperlinks,
    )?;
    require(
        a.autofilter.is_none() && b.autofilter.is_none(),
        Category::AutoFilters,
    )?;
    // Default dimensions outside this explicitly sized grid are inert.
    require(
        !a.rows.is_empty()
            && a.rows == b.rows
            && a.rows
                .values()
                .all(|r| r.height.is_some() && r.xf.is_none() && r.outline == 0 && !r.collapsed)
            && a.outline_below == b.outline_below
            && a.outline_right == b.outline_right
            && columns(a, None)? == columns(b, Some((target, digit)))?,
        Category::Dimensions,
    )?;
    let mut page = b.page_setup.clone();
    if page.scale == Some(100) {
        page.scale = None;
    }
    if target == FileFormat::Xls
        && let Some(m) = page.margins.as_mut()
    {
        m[0] += 1. / 72.;
        m[2] += 1. / 72.;
    }
    require(
        a.page_setup.paper_size.is_some() && a.page_setup.margins.is_some() && page == a.page_setup,
        Category::PrintSettings,
    )
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn readback_checks_physical_units_and_effective_properties() {
        let mut sheet = Sheet::new("Grid");
        sheet.columns.push(ColumnInfo {
            first: 0,
            last: 1,
            width: Some(1110.),
            xf: None,
            hidden: false,
            outline: 0,
            collapsed: false,
        });
        sheet.rows.insert(
            0,
            RowInfo {
                height: Some(360),
                ..Default::default()
            },
        );
        sheet.cells.push(Cell {
            row: 0,
            column: 0,
            xf: 0,
            value: Value::Number(42.),
            formula: None,
        });
        sheet.page_setup.paper_size = Some(1);
        sheet.page_setup.margins = Some([0.5; 6]);
        let a = Workbook {
            sheets: vec![sheet],
            ..Default::default()
        };
        let mut b = a.clone();
        b.sheets[0].columns[0].width = Some(10.);
        let verify = |b: &Workbook| compare(&a, b, FileFormat::Xlsx);
        verify(&b).unwrap();
        let check = |edit: fn(&mut Workbook), category| {
            let mut changed = b.clone();
            edit(&mut changed);
            assert_eq!(verify(&changed), Err(category));
        };
        check(|b| b.styles.fonts[0].bold = true, Category::Fonts);
        check(
            |b| b.styles.cell_xfs[0].locked = false,
            Category::Protection,
        );
        check(
            |b| b.styles.cell_xfs[0].alignment.wrap = true,
            Category::CellStyles,
        );
        check(|b| b.styles.cell_xfs[0].border = 5, Category::CellStyles);
        check(|b| b.styles.cell_xfs[0].fill = 1, Category::CellStyles);
        check(
            |b| b.styles.cell_xfs[0].number_format = 2,
            Category::NumberFormats,
        );
        check(
            |b| b.sheets[0].cells[0].value = Value::Number(43.),
            Category::Cells,
        );
        check(
            |b| b.sheets[0].columns[0].width = Some(9.),
            Category::Dimensions,
        );
        check(|b| b.sheets[0].rows.clear(), Category::Dimensions);
        check(
            |b| b.sheets[0].page_setup.paper_size = None,
            Category::PrintSettings,
        );
        check(
            |b| b.sheets[0].protection.protected = true,
            Category::Protection,
        );
    }
}
