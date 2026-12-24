//! Worksheet, auto-filter and table sort state (ECMA-376 §18.3.1.92).

use super::{Key, Rect, Result, Worksheet, refused, splice};
use crate::auto_filter::sort;
use crate::error::malformed;
use crate::part_edit::WorksheetLayout;
use crate::part_edit::{Staged, exclusively_owned};
use crate::sort::{SortBy, SortState};
use litchi_opc::PackURI;

use std::ops::Range;

impl SortState {
    /// The data rectangle and (column, descending) keys of an ordinary
    /// row sort. Custom lists and visual or case-sensitive sorts have no
    /// equivalent in the value-sort interface.
    pub fn row_keys(&self) -> Option<(Rect, Vec<(crate::ColumnIndex, bool)>)> {
        let area = Rect::from_a1(&self.ref_range).ok()?;
        if self.column_sort == Some(true)
            || self.case_sensitive == Some(true)
            || self.conditions.is_empty()
        {
            return None;
        }
        let mut keys = Vec::new();
        for key in &self.conditions {
            let col = Rect::from_a1(&key.ref_range).ok()?.start().column();
            if key.custom_list.is_some()
                || !matches!(key.sort_by, None | Some(SortBy::Value))
                || col < area.start().column()
                || col.get() >= area.end().1
                || keys.iter().any(|&(c, _)| c == col)
            {
                return None;
            }
            keys.push((col, key.descending.unwrap_or(false)));
        }
        Some((area, keys))
    }
}

impl Worksheet {
    /// The worksheet's sort state, including a sort nested in its auto-filter.
    pub fn sort_state(&self) -> Result<Option<SortState>> {
        read(crate::workbook::worksheet::xml(self)?)
    }
}

pub(crate) fn read(xml: &[u8]) -> Result<Option<SortState>> {
    if memchr::memmem::find(xml, b"sortState").is_none() {
        return Ok(None);
    }
    crate::part_edit::core_edit_names(xml, &[b"sortState", b"sortCondition"])?;
    let layout = WorksheetLayout::for_settings(xml)?;
    let mut block = child(xml, &layout, "sortState");
    if let Some(filter) = child(xml, &layout, "autoFilter")
        && !filter.ends_with(b"/>")
        && let Some(nested) = child(filter, &WorksheetLayout::scan(filter)?, "sortState")
        && block.replace(nested).is_some()
    {
        return Err(refused("ambiguous sort state"));
    }
    block.map(sort::read).transpose()
}

fn child<'a>(xml: &'a [u8], layout: &WorksheetLayout, name: &str) -> Option<&'a [u8]> {
    Some(&xml[layout.child(name)?.span.clone()])
}

pub(super) fn filter(xml: &[u8]) -> Result<Option<Rect>> {
    if memchr::memmem::find(xml, b"autoFilter").is_none() {
        return Ok(None);
    }
    let layout = WorksheetLayout::for_settings(xml)?;
    child(xml, &layout, "autoFilter").map(range).transpose()
}

fn range(xml: &[u8]) -> Result<Rect> {
    let span = super::attribute(xml, b"ref")?;
    Ok(Rect::from_a1(
        std::str::from_utf8(&xml[span]).map_err(malformed)?,
    )?)
}

pub(super) fn matches(area: Rect, saved: Rect) -> bool {
    area == saved
        || (area.union(saved) == area
            && area.columns() == saved.columns()
            && area.end() == saved.end()
            && saved.rows() + 1 == area.rows())
}

// Clearing needs only the owning range, including for colour and custom-list sorts.
pub(super) fn clear(
    staged: &mut Staged,
    sheet: &Worksheet,
    uri: &PackURI,
    request: Option<Rect>,
) -> Result<()> {
    let xml = staged.blob(uri)?;
    let layout = WorksheetLayout::for_settings(xml)?;
    let mut current = child(xml, &layout, "sortState");
    if let Some(f) = child(xml, &layout, "autoFilter")
        && !f.ends_with(b"/>")
    {
        current = current.or(child(f, &WorksheetLayout::scan(f)?, "sortState"));
    }
    if let Some(block) = current {
        let area = range(block)?;
        if request.is_none_or(|r| matches(r, area)) {
            if sheet.protection_details()?.protected {
                return Err(refused("the worksheet is protected"));
            }
            staged.replace_blob(uri, write(xml, area, &[], false, false)?)?;
        }
    }
    if let Some(r) = request {
        for part in sheet.tables()? {
            let t = part.table();
            if let Some(state) = &t.sort_state
                && (matches(r, Rect::from_a1(&state.ref_range)?) || t.data_range()? == Some(r))
            {
                let name = PackURI::new(part.part_name())?;
                if !exclusively_owned(staged.opc(), [&name])?
                    || sheet.protection_details()?.protected
                {
                    return Err(refused("cannot clear a shared or protected table sort"));
                }
                staged.replace_blob(&name, write(staged.blob(&name)?, r, &[], true, false)?)?;
            }
        }
    }
    Ok(())
}

pub(super) fn write(
    xml: &[u8],
    area: Rect,
    keys: &[Key],
    table: bool,
    filtered: bool,
) -> Result<Vec<u8>> {
    let layout = WorksheetLayout::for_settings(xml)?;
    let mut edits = Vec::<(Range<usize>, String)>::new();
    let mut direct = sort::write(&layout.prefix, area, keys)?;
    if let Some(filter) = layout.child("autoFilter") {
        let span = filter.span.clone();
        let bytes = &xml[span.clone()];
        let nested = filtered && !table && !keys.is_empty();
        if bytes.ends_with(b"/>") {
            if nested {
                let name = std::str::from_utf8(
                    bytes[1..]
                        .split(|b| b" \t\r\n/".contains(b))
                        .next()
                        .unwrap_or_default(),
                )
                .map_err(malformed)?;
                edits.push((span.end - 2..span.end, format!(">{direct}</{name}>")));
            }
        } else {
            let inner = WorksheetLayout::scan(bytes)?;
            let at = inner
                .child("extLst")
                .map_or(inner.root_close, |c| c.span.start);
            let offset = span.start;
            let current = inner.child("sortState");
            if nested || current.is_some() {
                let span = current.map_or(at..at, |s| s.span.clone());
                edits.push((
                    offset + span.start..offset + span.end,
                    if nested {
                        direct.clone()
                    } else {
                        String::new()
                    },
                ));
            }
        }
        if nested {
            direct.clear();
        }
    }
    let at = if table {
        layout
            .child("tableColumns")
            .ok_or_else(|| refused("table has no columns"))?
            .span
            .start
    } else {
        layout.insertion("sortState")
    };
    let span = layout.child("sortState").map_or(at..at, |s| s.span.clone());
    edits.push((span, direct));
    splice(xml, edits)
}
