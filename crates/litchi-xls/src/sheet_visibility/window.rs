//! Fixed-width directory and window changes for one atomic visibility edit.

use super::{
    BOF, Change, EOF, Error, Result, SheetKind, SheetVisibility, Snapshot, encode_visibility,
};
use crate::custom_view::{USER_S_VIEW_BEGIN_RECORD_TYPE, USER_S_VIEW_END_RECORD_TYPE};
use crate::view::WINDOW2_RECORD_TYPE;
use crate::workbook_view::WINDOW1_RECORD_TYPE;
use litchi_biff::Records;
use litchi_core::{binary, edit::RefusalKind};

pub(super) struct Field {
    pub(super) offset: usize,
    pub(super) before: u8,
    pub(super) after: u8,
}

fn word(fields: &mut Vec<Field>, bytes: &[u8], offset: usize, after: u16) -> Result<()> {
    let before = binary::read_u16_le_at(bytes, offset)?.to_le_bytes();
    for (i, (old, new)) in before.into_iter().zip(after.to_le_bytes()).enumerate() {
        if old != new {
            fields.push(Field {
                offset: offset + i,
                before: old,
                after: new,
            });
        }
    }
    Ok(())
}

/// The ordinary windows of one BIFF substream. Embedded charts and custom
/// views have their own settings. [MS-XLS] 2.4.345 associates Window2 with
/// Window1 by ordinal within the substream.
pub(crate) fn windows(bytes: &[u8], start: usize, kind: u16) -> Result<Vec<usize>> {
    let mut offsets = Vec::new();
    let mut depth = 0usize;
    let mut custom = false;
    for item in Records::new(&bytes[start..], litchi_biff::Limits::default())? {
        let record = item?;
        match record.kind().get() {
            BOF => depth += 1,
            EOF if depth <= 1 => return Ok(offsets),
            EOF => depth -= 1,
            USER_S_VIEW_BEGIN_RECORD_TYPE if depth == 1 => custom = true,
            USER_S_VIEW_END_RECORD_TYPE if depth == 1 => custom = false,
            k if k == kind && depth == 1 && !custom => {
                let required = if kind == WINDOW1_RECORD_TYPE { 16 } else { 2 };
                if record.payload().len() < required {
                    return Err(Error::InvalidRecord {
                        record_type: kind,
                        message: "window selection fields are truncated".into(),
                    });
                }
                offsets.push(start + record.offset() + 4);
            },
            _ => {},
        }
    }
    Err(Error::Eof("end of window substream"))
}

fn nearest(visible: &[bool], tab: u16) -> Result<u16> {
    if visible.get(usize::from(tab)) == Some(&true) {
        return Ok(tab);
    }
    let tab = usize::from(tab);
    // Excel advances to the right when two visible tabs are equally near.
    let index = visible
        .iter()
        .enumerate()
        .filter(|(_, shown)| **shown)
        .min_by_key(|(i, _)| (i.abs_diff(tab), *i < tab))
        .map(|(i, _)| i)
        .ok_or_else(|| {
            Error::refused(
                RefusalKind::InvalidValue,
                "edit sheet visibility",
                "visibility batch would hide every sheet tab",
            )
        })?;
    u16::try_from(index).map_err(|_| Error::InvalidData("window tab index exceeds u16".into()))
}

pub(super) fn fields(source: &Snapshot, changes: &[Change]) -> Result<Vec<Field>> {
    if changes.is_empty() {
        return Ok(Vec::new());
    }
    let bytes = source.workbook_stream();
    let sheets = &source.inner.sheets;
    let mut result = Vec::new();
    let mut visible: Vec<_> = sheets
        .iter()
        .map(|s| s.kind != SheetKind::VbaModule && s.visibility == SheetVisibility::Visible)
        .collect();
    let mut hiding = vec![false; sheets.len()];
    for change in changes {
        let entry = &sheets[change.sheet];
        let old = encode_visibility(change.before);
        if bytes.get(entry.visibility_offset) != Some(&old) {
            return Err(Error::PatchConflict {
                operation: "edit sheet visibility",
                reason: "BoundSheet8 visibility precondition is stale",
            });
        }
        result.push(Field {
            offset: entry.visibility_offset,
            before: old,
            after: encode_visibility(change.after),
        });
        visible[change.sheet] = change.after == SheetVisibility::Visible;
        hiding[change.sheet] = !visible[change.sheet];
    }
    if !visible.iter().any(|v| *v) {
        return Err(Error::refused(
            RefusalKind::InvalidValue,
            "edit sheet visibility",
            "visibility batch would hide every sheet tab",
        ));
    }
    if !hiding.contains(&true) {
        result.sort_unstable_by_key(|field| field.offset);
        return Ok(result);
    }
    let globals = windows(bytes, 0, WINDOW1_RECORD_TYPE)?;
    let mut active = Vec::with_capacity(globals.len());
    for &offset in &globals {
        let old = binary::read_u16_le_at(bytes, offset + 10)?;
        let next = nearest(&visible, old)?;
        let first = binary::read_u16_le_at(bytes, offset + 12)?;
        word(&mut result, bytes, offset + 10, next)?;
        word(&mut result, bytes, offset + 12, nearest(&visible, first)?)?;
        active.push((old, next));
    }
    let mut delta = vec![0i32; globals.len()];
    for (tab, sheet) in sheets.iter().enumerate() {
        if !hiding[tab]
            && !active
                .iter()
                .any(|&(old, new)| old != new && usize::from(new) == tab)
        {
            continue;
        }
        for (i, offset) in windows(bytes, sheet.substream_offset as usize, WINDOW2_RECORD_TYPE)?
            .into_iter()
            .enumerate()
        {
            let old = binary::read_u16_le_at(bytes, offset)?;
            let mask = if sheet.kind == SheetKind::ChartSheet {
                0x0200
            } else {
                0x0600
            };
            let new = if hiding[tab] {
                old & !mask
            } else if active
                .get(i)
                .is_some_and(|&(a, b)| a != b && usize::from(b) == tab)
            {
                old | mask
            } else {
                old
            };
            word(&mut result, bytes, offset, new)?;
            if let Some(count) = delta.get_mut(i) {
                *count += i32::from(new & 0x0200 != 0) - i32::from(old & 0x0200 != 0);
            }
        }
    }
    for (&offset, difference) in globals.iter().zip(delta) {
        if difference != 0 {
            let old = binary::read_u16_le_at(bytes, offset + 14)?;
            let max = u16::try_from(visible.iter().filter(|&&v| v).count()).unwrap_or(u16::MAX);
            let count = (i32::from(old) + difference).clamp(1, i32::from(max)) as u16;
            word(&mut result, bytes, offset + 14, count)?;
        }
    }
    result.sort_unstable_by_key(|field| field.offset);
    Ok(result)
}

/// Check every original byte between the exact field replacements as well.
pub(super) fn matches(before: &Snapshot, after: &Snapshot, changes: &[Change]) -> Result<bool> {
    let source = before.workbook_stream();
    let target = after.workbook_stream();
    let mut pos = 0;
    for field in fields(before, changes)? {
        if source[pos..field.offset] != target[pos..field.offset]
            || target[field.offset] != field.after
        {
            return Ok(false);
        }
        pos = field.offset + 1;
    }
    Ok(source[pos..] == target[pos..])
}
