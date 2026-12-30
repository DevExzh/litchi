//! Keep worksheet-relative records intact. Only workbook-wide identities and
//! references back to the copied tab need new values.

use super::{
    BOF, EOF, EXTERN_SHEET, Error, LBL, MSO_DRAWING, OBJ, RefusalKind, Result, SST, SX_VIEW,
    WINDOW2, WINDOW2_PAGED, WINDOW2_SELECTED, binary, catalog, internal_sup_books,
    raw_records_until_eof, record_bytes, window_offsets,
};
use crate::cell_values::structural::name_refs::{self, Link};
use crate::sheet_features::{self, edit::name_companion, splice};

fn unsupported(reason: &'static str) -> Error {
    Error::refused(RefusalKind::UnsupportedTarget, "copy sheet", reason)
}

pub(super) fn finish(book: &mut Vec<u8>, source: usize, target: usize) -> Result<()> {
    let tabs = catalog(book)?;
    let tab = &tabs[target];
    let mut drawings = false;
    let mut labels = 0_u32;
    let mut depth = 0usize;
    let mut end = None;
    for item in
        litchi_biff::Records::new(&book[tab.start..tab.end], litchi_biff::Limits::default())?
    {
        let r = item?;
        match r.kind().get() {
            BOF => depth += 1,
            EOF => {
                depth = depth.checked_sub(1).ok_or(Error::Eof("sheet BOF"))?;
                if depth == 0 {
                    end = Some(tab.start + r.offset() + 4);
                    break;
                }
            },
            SX_VIEW => {
                return Err(unsupported(
                    "the sheet owns a pivot report. Copy it in Excel to allocate a new report",
                ));
            },
            crate::list_object::FEATURE11_RECORD_TYPE
            | crate::list_object::FEATURE12_RECORD_TYPE => {
                return Err(unsupported(
                    "the sheet contains a table with a workbook-wide identifier. Copy it in Excel",
                ));
            },
            MSO_DRAWING | OBJ => drawings = true,
            crate::cell_values::LABEL_SST => labels += 1,
            _ => {},
        }
    }
    let end = end.ok_or(Error::Eof("copied sheet EOF"))?;
    for at in window_offsets(book, tab.start, WINDOW2)? {
        let flags = binary::read_u16_le_at(book, at)? & !(WINDOW2_SELECTED | WINDOW2_PAGED);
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
    if drawings {
        sheet_features::copy_drawings(book, tab.start..end)?;
    }
    if records.iter().any(|r| matches!(r.kind, LBL | EXTERN_SHEET)) {
        let tab = &catalog(book)?[target];
        bindings(
            book,
            source,
            target,
            tab.start..tab.start + (end - tabs[target].start),
        )?;
    }
    Ok(())
}

fn uncertain() -> Error {
    unsupported("a sheet formula or defined name cannot be rebound safely. Copy the sheet in Excel")
}

fn bindings(
    book: &mut Vec<u8>,
    source: usize,
    target: usize,
    sheet: std::ops::Range<usize>,
) -> Result<()> {
    let globals = raw_records_until_eof(book)?;
    let internal = internal_sup_books(book, &globals)?;
    let xti = globals.iter().find(|r| r.kind == EXTERN_SHEET);
    let mut slots = Vec::new();
    if let Some(record) = xti {
        let payload = record.payload(book)?;
        for entry in payload[2..].chunks_exact(6) {
            slots.push(
                internal.contains(&binary::read_u16_le_at(entry, 0)?)
                    && usize::from(binary::read_u16_le_at(entry, 2)?) == source
                    && entry[2..4] == entry[4..],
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
    if !names.contains(&1) && !slots.contains(&true) {
        return Ok(());
    }
    // Scan just the globals and this substream. All saved offsets below
    // belong to this buffer, before either new family changes its size.
    let base = globals.last().ok_or_else(uncertain)?.end;
    let mut data = book[..base].to_vec();
    data.extend_from_slice(&book[sheet.clone()]);
    let mut refs = Vec::new();
    if name_refs::visit_links(&data, 0..0, &mut |owner, link, at| {
        match link {
            Link::Sheet(i) if !slots.get(i as usize).copied().unwrap_or(false) => return false,
            Link::Name(i) if names.get(i as usize).copied().unwrap_or(0) == 0 => return false,
            _ => {},
        }
        refs.push((owner, link, at));
        false
    }) != Some(false)
    {
        return Err(uncertain());
    }
    let mut next = labels.len() as u32;
    for n in &mut names {
        if *n != 0 {
            next += 1;
            *n = next;
        }
    }
    let mut new_link = false;
    for (owner, link, at) in refs {
        if owner != 0 && names[owner] == 0 {
            continue;
        }
        let at = at.ok_or_else(uncertain)?;
        match link {
            Link::Name(n) => data[at..at + 4].copy_from_slice(&names[n as usize].to_le_bytes()),
            Link::Sheet(_) => {
                data[at..at + 2].copy_from_slice(&(slots.len() as u16).to_le_bytes());
                new_link = true;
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
    if !added.is_empty() {
        splice(book, append, append, &added)?;
    }
    if new_link {
        let r = xti.ok_or_else(uncertain)?;
        let mut payload = r.payload(book)?.to_vec();
        if payload.len() + 6 > 8224 {
            return Err(unsupported(
                "the sheet reference table is full. Copy this sheet in Excel",
            ));
        }
        payload[..2].copy_from_slice(&((slots.len() + 1) as u16).to_le_bytes());
        for field in [internal[0], target as u16, target as u16] {
            payload.extend_from_slice(&field.to_le_bytes());
        }
        splice(book, r.start, r.end, &record_bytes(EXTERN_SHEET, &payload)?)?;
    }
    Ok(())
}
