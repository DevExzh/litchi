//! Excel uses the cell's data style to display native ODF dates and clocks.
use super::{Cell, Code, Edit, Ods, Result, odf_leaf};
use crate::format::workbook::date::DateFormat;
use litchi_ods::CellValue;
use std::collections::BTreeMap;

pub(in crate::format::ods) fn kind(value: &CellValue) -> Option<DateFormat> {
    match value {
        CellValue::Date(iso) => Some(DateFormat::calendar(iso.contains('T'))),
        CellValue::Time(_) => Some(DateFormat::Time),
        _ => None,
    }
}

/// Reuse each derived style across the whole edit, including different sheets.
pub(super) fn format(
    file: &Ods,
    edit: &mut Edit,
    changes: &mut BTreeMap<u32, BTreeMap<(u32, u32), Cell>>,
) -> Result<()> {
    let mut styles = std::collections::HashMap::new();
    for (&sheet, cells) in changes {
        for (&(row, col), cell) in cells {
            let Some(kind) = kind(&cell.value) else {
                continue;
            };
            let base = match cell.style_name.as_deref() {
                Some(name) => Some(name),
                None => file.default_cell_style(sheet, row, col)?,
            };
            let key = (base.map(str::to_owned), kind.code());
            let name = match styles.entry(key) {
                std::collections::hash_map::Entry::Occupied(entry) => entry.into_mut(),
                std::collections::hash_map::Entry::Vacant(entry) => {
                    entry.insert(edit.ensure_date_format(base, kind.code()).map_err(|e| {
                        odf_leaf(e, Code::UnsupportedProperty).with_property_wire("type")
                    })?)
                },
            };
            if let Some(name) = name {
                cell.style_name = Some(name.clone());
            }
        }
    }
    Ok(())
}
