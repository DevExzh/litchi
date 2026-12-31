//! Translate inert external-link metadata without opening the target.
use litchi_sheet::formula::{Expr, Reference, SheetScope, Target, text};
use litchi_xls::writer::{ExternalCacheRowOptions, ExternalSheetOptions, book::ExternalLink};
use litchi_xls::{CachedValue, ErrorValue};
use litchi_xlsx::external_links::{Cell, CellType, Workbook};

pub(super) fn prepare(book: &Workbook) -> Option<ExternalLink> {
    let mut sheets: Vec<_> = book
        .sheet_names
        .iter()
        .map(|name| ExternalSheetOptions {
            name: name.clone(),
            cache_rows: Vec::new(),
        })
        .collect();
    if book.cached_sheets.is_empty() && !book.defined_names.is_empty() {
        return None;
    }
    for data in &book.cached_sheets {
        if data.refresh_error {
            return None;
        }
        let sheet = sheets.get_mut(data.sheet_id as usize)?;
        for row in &data.rows {
            for cell in &row.cells {
                let (r, c, _, _) = text::parse_range(cell.reference.as_deref()?)?;
                let row = u16::try_from(r).ok()?;
                let first_column = u8::try_from(c).ok()?;
                let value = cached_value(cell)?;
                // Keep gaps sparse. A single CRN can contain several adjacent
                // cache values but cannot span missing cells.
                if let Some(last) = sheet.cache_rows.last_mut()
                    && last.row == row
                    && usize::from(last.first_column) + last.values.len()
                        == usize::from(first_column)
                {
                    last.values.push(value);
                } else {
                    sheet.cache_rows.push(ExternalCacheRowOptions {
                        row,
                        first_column,
                        values: vec![value],
                    });
                }
            }
        }
    }
    let mut names = Vec::new();
    for name in &book.defined_names {
        let body = name.refers_to.as_deref()?;
        let expr = text::parse(body.strip_prefix('=').unwrap_or(body)).ok()?;
        let reference = match &expr {
            Expr::Reference(reference) => reference.clone(),
            Expr::Error(litchi_sheet::formula::ErrorValue::Ref) => Reference {
                scope: SheetScope::Local,
                target: Target::Error,
            },
            _ => return None,
        };
        names.push((
            name.name.clone(),
            name.sheet_id.map(|v| v as usize),
            reference,
        ));
    }
    ExternalLink::prepare(&book.target.target, sheets, names)
}

fn cached_value(cell: &Cell) -> Option<CachedValue> {
    if cell.value_metadata_index != 0 {
        return None;
    }
    let Some(value) = cell.raw_value.as_deref() else {
        return Some(CachedValue::Blank);
    };
    Some(match cell.cell_type {
        CellType::Number => CachedValue::Number(value.parse().ok()?),
        CellType::String => CachedValue::Text(value.to_owned()),
        CellType::Boolean => CachedValue::Boolean(match value {
            "1" | "true" => true,
            "0" | "false" => false,
            _ => return None,
        }),
        CellType::Error => CachedValue::Error(match value {
            "#NULL!" => ErrorValue::Null,
            "#DIV/0!" => ErrorValue::DivisionByZero,
            "#VALUE!" => ErrorValue::Value,
            "#REF!" => ErrorValue::Reference,
            "#NAME?" => ErrorValue::Name,
            "#NUM!" => ErrorValue::Number,
            "#N/A" => ErrorValue::NotAvailable,
            "#GETTING_DATA" => ErrorValue::GettingData,
            _ => return None,
        }),
        _ => return None,
    })
}
