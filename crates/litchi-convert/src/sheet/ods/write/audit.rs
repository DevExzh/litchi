//! Compare the reopened physical runs to the ordered IR cells without
//! materializing rectangle-sized grids, hashes or secondary cell maps.

use super::{cells::iso_value, numfmt::Kind, styles::Styles};
use crate::shared::odf::xml::is_xml_char;
use crate::{Error, FileFormat, Result, sheet::model::*};
use litchi_ods::CellValue;
use std::collections::HashSet;

pub(super) fn check(
    book: &Workbook,
    sheets: &[litchi_ods::Sheet],
    styles: &Styles,
    dates: &HashSet<u32>,
) -> Result<()> {
    let invalid =
        |message| Error::write(FileFormat::Ods, litchi_core::Error::InvalidFormat(message));
    if !sheets
        .iter()
        .map(|s| &s.name)
        .eq(book.sheets.iter().map(|s| &s.name))
    {
        return Err(invalid(
            "reopened ODS sheet names differ from the workbook".into(),
        ));
    }
    for (original, reopened) in book.sheets.iter().zip(sheets) {
        let mut stored = original.cells.iter().filter(|c| c.value != Value::Blank);
        let mut row = 0;
        for r in &reopened.rows {
            // A repeated row emitted by the writer is an empty band, with
            // possible merge coverage. Only payload-bearing rows need a visit.
            let mut col = 0;
            for c in &r.cells {
                if c.value != CellValue::Empty {
                    for x in col..col + c.repeat() {
                        let matches = stored.next().is_some_and(|cell| {
                            (cell.row as usize, cell.column as usize) == (row, x)
                                && same_value(book, styles, dates, cell, &c.value)
                        });
                        if r.repeat() != 1 || !matches {
                            return Err(invalid(format!(
                                "reopened ODS value differs on sheet {:?}, row {}, column {}",
                                original.name,
                                row + 1,
                                x + 1
                            )));
                        }
                    }
                }
                col += c.repeat();
            }
            row += r.repeat();
        }
        if stored.next().is_some() {
            return Err(invalid(format!(
                "reopened ODS is missing cells on sheet {:?}",
                original.name
            )));
        }
    }
    Ok(())
}

fn same_value(
    book: &Workbook,
    styles: &Styles,
    dates: &HashSet<u32>,
    cell: &Cell,
    value: &CellValue,
) -> bool {
    match (&cell.value, value) {
        (
            Value::Number(n),
            CellValue::Number(v) | CellValue::Percentage(v) | CellValue::Currency { value: v, .. },
        ) => n.to_bits() == v.to_bits(),
        (Value::Number(n), CellValue::Date(s) | CellValue::Time(s)) => {
            let kind = styles.cell(cell.xf).1;
            matches!(kind, Kind::Date | Kind::Time)
                && iso_value(*n, kind, book.date1904).as_deref() == Some(s)
        },
        (Value::Bool(b), CellValue::Boolean(v)) => b == v,
        (Value::Error(e), CellValue::Text(v)) => e.text() == v,
        (Value::Text(id), CellValue::Text(v)) if !dates.contains(id) => {
            book.strings.get(*id as usize).is_some_and(|s| {
                s.text == *v || s.text.chars().filter(|c| is_xml_char(*c)).eq(v.chars())
            })
        },
        (Value::Text(id), CellValue::Date(v)) if dates.contains(id) => {
            book.strings.get(*id as usize).is_some_and(|s| s.text == *v)
        },
        _ => false,
    }
}
