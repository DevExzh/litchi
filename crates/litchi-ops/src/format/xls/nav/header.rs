//! Bind predicates to native tables first, then to the blocks exposed by
//! the detected-table query. Keep only the matching coordinates.
use super::{
    Code, Error, FileFormat, HeaderBinding, HeaderKey, Item, Node, Position, Result, Sheet,
    SheetHandle, tab_count,
};
use crate::format::workbook::detected::Source;
use crate::path::vocabulary::Case;
use litchi_core::selector::column_number;

pub(super) fn bind(scope: &Node<'_>, keys: &[HeaderKey<'_>]) -> Result<HeaderBinding> {
    search(scope, keys, false)?.ok_or_else(|| {
        Error::new(Code::NotFound, "no XLS table has all the requested columns")
            .with_format(FileFormat::Xls)
            .with_suggestion("query table to see the available columns")
    })
}

pub(super) fn names_column(scope: &Node<'_>, key: &str) -> Result<bool> {
    Ok(search(
        scope,
        &[HeaderKey {
            name: key,
            forced: false,
        }],
        true,
    )?
    .is_some())
}

fn search(
    scope: &Node<'_>,
    keys: &[HeaderKey<'_>],
    name_only: bool,
) -> Result<Option<HeaderBinding>> {
    let file = scope.file();
    let positions = match scope.item() {
        Item::Workbook => 0..tab_count(file)?,
        Item::Sheet(sheet) => sheet.position..sheet.position + 1,
        _ => return Ok(None),
    };
    let mut found = None;
    for detected in [false, true] {
        for index in positions.clone() {
            let Some(handle) = SheetHandle::at(file, index)?.filter(|h| h.is_grid()) else {
                continue;
            };
            let sheet = Sheet::new(index, handle);
            let mut consider = |left: u32, rows: (u32, u32), names: &[&str]| -> Result<()> {
                let mut columns = Vec::with_capacity(keys.len());
                for key in keys {
                    let mut hits = names
                        .iter()
                        .enumerate()
                        .filter(|(_, n)| Case::Caseless.matches(n, key.name));
                    if let Some((offset, _)) = hits.next() {
                        if !name_only && hits.next().is_some() {
                            return Err(Error::new(
                                Code::InvalidSelector,
                                "the heading matches multiple columns. Use a column letter",
                            )
                            .with_format(FileFormat::Xls));
                        }
                        columns.push(left + offset as u32 + 1);
                    } else if !name_only
                        && let Some(column) = column_number(key.name)
                            .filter(|&c| c > left && c <= left + names.len() as u32)
                    {
                        columns.push(column);
                    } else {
                        return Ok(());
                    }
                }
                if !name_only && found.is_some() {
                    return Err(Error::new(
                        Code::InvalidSelector,
                        "multiple tables match this row predicate",
                    )
                    .with_format(FileFormat::Xls)
                    .with_suggestion("select one sheet or specify another column"));
                }
                found = Some(HeaderBinding {
                    sheet: Position::new(index),
                    rows,
                    columns,
                    source: None,
                });
                Ok(())
            };
            if detected {
                for (top, left, bottom, right) in sheet.detect(None)? {
                    let mut names = Vec::new();
                    for col in left..=right {
                        names.push(sheet.header(top, col)?.trim());
                    }
                    consider(left, (top + 2, bottom + 1), &names)?;
                }
            } else {
                for table in sheet.handle.eager_worksheet()?.list_objects() {
                    let range = table.range();
                    let first =
                        u32::from(range.first_row()) + 1 + u32::from(table.has_header_row());
                    let last = u32::from(range.last_row()) + 1 - u32::from(table.has_totals_row());
                    let names: Vec<_> = table
                        .columns()
                        .iter()
                        .map(litchi_xls::ListObjectColumn::name)
                        .collect();
                    consider(range.first_column().into(), (first, last), &names)?;
                }
            }
        }
        if found.is_some() {
            break;
        }
    }
    Ok(found)
}
