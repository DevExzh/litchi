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

// The worksheet can store a sort directly or inside its auto-filter.
// Keep byte spans so a clear never needs to parse the sort conditions.
fn blocks(xml: &[u8]) -> Result<[Option<Range<usize>>; 2]> {
    if memchr::memmem::find(xml, b"sortState").is_none() {
        return Ok([None, None]);
    }
    crate::part_edit::core_edit_names(xml, &[b"sortState", b"sortCondition"])?;
    let layout = WorksheetLayout::for_settings(xml)?;
    let direct = layout.child("sortState").map(|s| s.span.clone());
    let mut nested = None;
    if let Some(filter) = layout.child("autoFilter") {
        let bytes = &xml[filter.span.clone()];
        if !bytes.ends_with(b"/>")
            && let Some(inner) = WorksheetLayout::scan(bytes)?.child("sortState")
        {
            let start = filter.span.start;
            nested = Some(start + inner.span.start..start + inner.span.end);
        }
    }
    Ok([direct, nested])
}

pub(crate) fn read(xml: &[u8]) -> Result<Option<SortState>> {
    match blocks(xml)? {
        [None, None] => Ok(None),
        [Some(span), None] | [None, Some(span)] => sort::read(&xml[span]).map(Some),
        _ => Err(refused("ambiguous sort state")),
    }
}

pub(super) fn filter(xml: &[u8]) -> Result<Option<Rect>> {
    if memchr::memmem::find(xml, b"autoFilter").is_none() {
        return Ok(None);
    }
    let layout = WorksheetLayout::for_settings(xml)?;
    layout
        .child("autoFilter")
        .map(|f| range(&xml[f.span.clone()]))
        .transpose()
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

pub(super) fn table(
    staged: &mut Staged,
    owner: &PackURI,
    id: &str,
    area: Rect,
    keys: &[Key],
) -> Result<()> {
    let name = staged
        .opc()
        .get_part(owner)?
        .rels()
        .get(id)
        .ok_or_else(|| refused("missing table relationship"))?
        .target_partname()?;
    if !exclusively_owned(staged.opc(), [&name])? {
        return Err(refused("shared table ownership"));
    }
    let after = write(staged.blob(&name)?, area, keys, true, false)?;
    staged.replace_blob(&name, after)?;
    Ok(())
}

pub(super) fn clear(
    staged: &mut Staged,
    sheet: &Worksheet,
    uri: &PackURI,
    request: Option<Rect>,
) -> Result<()> {
    let xml = staged.blob(uri)?;
    let mut edits = Vec::new();
    for span in blocks(xml)?.into_iter().flatten() {
        if let Some(r) = request
            && !matches(r, range(&xml[span.clone()])?)
        {
            continue;
        }
        edits.push((span, String::new()));
    }
    let protect = || {
        if sheet.protection_details()?.protected {
            return Err(refused("the worksheet is protected"));
        }
        Ok(())
    };
    if !edits.is_empty() {
        protect()?;
        staged.replace_blob(uri, splice(xml, edits)?)?;
    }
    if let Some(r) = request {
        for part in &sheet.tables()? {
            let t = part.table();
            if let Some(state) = &t.sort_state
                && (t.data_range()? == Some(r) || matches(r, Rect::from_a1(&state.ref_range)?))
            {
                protect()?;
                table(staged, uri, part.relationship_id(), r, &[])?;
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
