//! Keep worksheet-relative records intact. Only workbook-wide identities and
//! references back to the copied tab need new values.

use super::{
    BOF, EOF, EXTERN_SHEET, Error, LBL, MSO_DRAWING, OBJ, RefusalKind, Result, SST, SX_VIEW,
    WINDOW2, WINDOW2_PAGED, WINDOW2_SELECTED, binary, internal_sup_books, raw_records_until_eof,
    record_bytes, window_offsets,
};
use crate::cell_values::structural::name_refs::{self, Link};
use crate::sheet_features::{
    self,
    edit::{defined_name, name_companion},
    splice,
};
use std::collections::BTreeSet;

fn unsupported(reason: &'static str) -> Error {
    Error::refused(RefusalKind::UnsupportedTarget, "copy sheet", reason)
}

pub(super) fn finish(
    book: &mut Vec<u8>,
    source: usize,
    target: usize,
    kind: u8,
    start: usize,
    len: usize,
) -> Result<()> {
    let mut drawings = false;
    let mut tables = false;
    let mut labels = 0_u32;
    let mut depth = 0usize;
    let mut end = None;
    for item in
        litchi_biff::Records::new(&book[start..start + len], litchi_biff::Limits::default())?
    {
        let r = item?;
        match r.kind().get() {
            BOF => {
                if depth == 0
                    && !matches!(
                        (kind, binary::read_u16_le_at(r.payload(), 2)?),
                        (0, super::WORKSHEET_SUBSTREAM) | (2, 0x0020)
                    )
                {
                    return Err(unsupported(
                        "the tab is not a worksheet or chart sheet with matching records. Copy it in Excel",
                    ));
                }
                depth += 1;
            },
            EOF => {
                depth = depth.checked_sub(1).ok_or(Error::Eof("sheet BOF"))?;
                if depth == 0 {
                    end = Some(start + r.offset() + 4);
                    break;
                }
            },
            SX_VIEW => {
                return Err(unsupported(
                    "the sheet owns a pivot report. Copy it in Excel to allocate a new report",
                ));
            },
            crate::list_object::FEATURE11_RECORD_TYPE
            | crate::list_object::FEATURE12_RECORD_TYPE
                if binary::read_u16_le_at(r.payload(), 12)? == crate::list_object::ISF_LIST =>
            {
                if binary::read_u32_le_at(r.payload(), 35)? != 0 {
                    return Err(unsupported(
                        "the sheet contains a linked table. Copy it in Excel to preserve the connection",
                    ));
                }
                tables = true
            },
            MSO_DRAWING | OBJ => drawings = true,
            crate::cell_values::LABEL_SST => labels += 1,
            _ => {},
        }
    }
    let end = end.ok_or(Error::Eof("copied sheet EOF"))?;
    let mask = if kind == 2 {
        WINDOW2_SELECTED
    } else {
        WINDOW2_SELECTED | WINDOW2_PAGED
    };
    for at in window_offsets(book, start, WINDOW2)? {
        let flags = binary::read_u16_le_at(book, at)? & !mask;
        book[at..at + 2].copy_from_slice(&flags.to_le_bytes());
    }
    let records = raw_records_until_eof(book)?;
    if labels != 0 {
        let sst = records
            .iter()
            .find(|r| r.kind == SST)
            .ok_or(Error::Eof("shared string table"))?;
        let count = binary::read_u32_le_at(sst.payload(book)?, 0)?
            .checked_add(labels)
            .ok_or_else(|| {
                unsupported("the shared string count is full. Copy this sheet in Excel")
            })?;
        book[sst.start + 4..sst.start + 8].copy_from_slice(&count.to_le_bytes());
    }
    // Each splice below changes only the globals. The copied stream
    // moves by the exact length added to the workbook.
    let suffix = book.len() - start;
    let length = end - start;
    if records.iter().any(|r| matches!(r.kind, LBL | EXTERN_SHEET)) {
        bindings(book, &records, source, target, start..end)?;
    }
    if drawings {
        let at = book.len() - suffix;
        sheet_features::copy_drawings(book, at..at + length)?;
    }
    if tables {
        let at = book.len() - suffix;
        crate::list_object::copy_tables(book, at..at + length)?;
    }
    Ok(())
}

fn uncertain() -> Error {
    unsupported("a sheet formula or defined name cannot be rebound safely. Copy the sheet in Excel")
}

fn bindings(
    book: &mut Vec<u8>,
    globals: &[super::RawRecord],
    source: usize,
    target: usize,
    sheet: std::ops::Range<usize>,
) -> Result<()> {
    let internal = internal_sup_books(book, globals)?;
    // The directory rewrite has already checked each XTI count and
    // remapped both endpoints of every multi-sheet range. Only references
    // to the source tab alone are self-references in the copy.
    let mut xti = None;
    let mut slots = Vec::new();
    for record in globals.iter().filter(|r| r.kind == EXTERN_SHEET) {
        xti = Some(record);
        let payload = record.payload(book)?;
        for entry in payload[2..].chunks_exact(6) {
            let book_id = binary::read_u16_le_at(entry, 0)?;
            slots.push(
                (internal.contains(&book_id)
                    && usize::from(binary::read_u16_le_at(entry, 2)?) == source
                    && entry[2..4] == entry[4..])
                    .then_some(book_id),
            );
        }
    }
    let mut names = vec![0_u32];
    let mut append = 0;
    let mut labels = Vec::new();
    for (i, r) in globals.iter().enumerate().filter(|(_, r)| r.kind == LBL) {
        append = globals[i + 1..]
            .iter()
            .take_while(|r| name_companion(r.kind))
            .last()
            .unwrap_or(r)
            .end;
        labels.push(r.start..append);
        names.push(u32::from(
            usize::from(binary::read_u16_le_at(r.payload(book)?, 8)?) == source + 1,
        ));
    }
    if !names.contains(&1) && slots.iter().all(Option::is_none) {
        return Ok(());
    }
    // Scan just the globals and this substream. All saved offsets below
    // belong to this buffer, before either new family changes its size.
    let base = globals.last().ok_or_else(uncertain)?.end;
    let mut data = book[..base].to_vec();
    data.extend_from_slice(&book[sheet.clone()]);
    // A global name follows the copy only if all its references lead to
    // the source. Track both kinds of target through chains of names.
    const HERE: u8 = 1;
    const ELSEWHERE: u8 = 2;
    let mut scope = vec![0_u8; names.len()];
    let mut readers = vec![Vec::new(); names.len()];
    let mut refs = Vec::new();
    if name_refs::visit_links(&data, 0..0, &mut |owner, link, at| {
        match link {
            Link::Sheet(i) => {
                let here = slots.get(i as usize).is_some_and(Option::is_some);
                if owner != 0 {
                    let Some(bits) = scope.get_mut(owner) else {
                        return true;
                    };
                    *bits |= if here { HERE } else { ELSEWHERE };
                }
                if !here {
                    return false;
                }
            },
            Link::Name(n) if owner != 0 => {
                let Some(uses) = readers.get_mut(n as usize) else {
                    return true;
                };
                uses.push(owner);
            },
            _ => {},
        }
        refs.push((owner, link, at));
        false
    }) != Some(false)
    {
        return Err(uncertain());
    }
    // Each of the two bits can be propagated at most once per edge,
    // even when names form a cycle or refer to a later declaration.
    let mut pending: Vec<_> = (1..scope.len()).filter(|&n| scope[n] != 0).collect();
    while let Some(n) = pending.pop() {
        for &reader in &readers[n] {
            let targets = scope[n];
            let bits = scope.get_mut(reader).ok_or_else(uncertain)?;
            if *bits | targets != *bits {
                *bits |= targets;
                pending.push(reader);
            }
        }
    }
    let mut locals = BTreeSet::new();
    for (i, r) in labels.iter().enumerate() {
        let p = &data[r.start + 4..r.end];
        if names[i + 1] != 0 && p[0] & 0x20 == 0 {
            locals.insert(crate::sheet_name::key(
                &defined_name(p).ok_or_else(uncertain)?,
            ));
        }
    }
    for (i, r) in labels.iter().enumerate() {
        let p = &data[r.start + 4..r.end];
        if scope[i + 1] == HERE
            && p[0] & 0x2e == 0
            && binary::read_u16_le_at(p, 8)? == 0
            && !locals.contains(&crate::sheet_name::key(
                &defined_name(p).ok_or_else(uncertain)?,
            ))
        {
            names[i + 1] = 1;
        }
    }
    let mut next = labels.len() as u32;
    for n in &mut names {
        if *n != 0 {
            next += 1;
            *n = next;
        }
    }
    let mut new_link = None;
    for (owner, link, at) in refs {
        if owner != 0 && *names.get(owner).ok_or_else(uncertain)? == 0 {
            continue;
        }
        match link {
            Link::Name(n) => {
                let ordinal = names.get(n as usize).ok_or_else(uncertain)?;
                if *ordinal == 0 {
                    continue;
                }
                let at = at.ok_or_else(uncertain)?;
                data[at..at + 4].copy_from_slice(&ordinal.to_le_bytes());
            },
            Link::Sheet(slot) => {
                let at = at.ok_or_else(uncertain)?;
                let index = u16::try_from(slots.len()).map_err(|_| uncertain())?;
                data[at..at + 2].copy_from_slice(&index.to_le_bytes());
                new_link = slots[usize::from(slot)];
            },
        }
    }
    book[sheet].copy_from_slice(&data[base..]);
    let mut added = Vec::new();
    for (i, range) in labels.into_iter().enumerate() {
        if names[i + 1] != 0 {
            let body = &mut data[range];
            body[12..14].copy_from_slice(&((target + 1) as u16).to_le_bytes());
            added.extend_from_slice(body);
        }
    }
    if let Some(book_id) = new_link {
        let r = xti.ok_or_else(uncertain)?;
        let mut payload = r.payload(book)?.to_vec();
        if payload.len() + 6 > 8224 {
            return Err(unsupported(
                "the sheet reference table is full. Copy this sheet in Excel",
            ));
        }
        let count = 1 + binary::read_u16_le_at(&payload, 0)?;
        payload[..2].copy_from_slice(&count.to_le_bytes());
        for field in [book_id, target as u16, target as u16] {
            payload.extend_from_slice(&field.to_le_bytes());
        }
        splice(book, r.start, r.end, &record_bytes(EXTERN_SHEET, &payload)?)?;
        if append >= r.end {
            append += 6;
        }
    }
    if !added.is_empty() {
        splice(book, append, append, &added)?;
    }
    Ok(())
}
