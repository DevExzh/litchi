//! A copied sheet keeps its sheet-local object numbers and picture slots.
//! Each OfficeArt drawing, including those inside charts, needs fresh clusters.

use super::drawing::{Group, header};
use super::stream::{BOF, CONTINUE, EOF, Globals, MSO_DRAWING, OBJ, splice, u16_at, u32_at};
use crate::{Error, Result};
use litchi_core::edit::RefusalKind;
use litchi_odraw::RecordKind;
use std::ops::Range;

fn unsupported() -> Error {
    Error::refused(
        RefusalKind::UnsupportedTarget,
        "copy sheet",
        "the sheet has an embedded object or drawing references that cannot be duplicated safely. Copy it in Excel",
    )
}

fn add(bytes: &mut [u8], at: usize, n: u32) -> Result<()> {
    let value = u32_at(bytes, at).checked_add(n).ok_or_else(unsupported)?;
    bytes[at..at + 4].copy_from_slice(&value.to_le_bytes());
    Ok(())
}

pub(crate) fn copy_drawings(book: &mut Vec<u8>, sheet: Range<usize>) -> Result<()> {
    let globals = Globals::parse(book)?;
    let mut group = Group::parse(book, &globals)?.ok_or_else(unsupported)?;
    group.check()?;
    let info = group.fdgg()?;
    let store = group
        .store()?
        .map(|(_, entries)| entries)
        .unwrap_or_default();
    let mut counts = vec![0; store.len() + 1];
    let mut next = info.clusters.iter().map(|c| c.drawing).max().unwrap_or(0);
    let mut mapping = vec![0; info.clusters.len() + 1];
    let mut extra = Vec::new();
    let mut drawings = Vec::<Vec<Range<usize>>>::new();
    let mut stack = Vec::new();
    let mut fragment = false;
    let mut text = 0usize;
    let mut runs = 0usize;
    let mut notes = Vec::new();
    for r in litchi_biff::Records::new(&book[sheet.clone()], litchi_biff::Limits::default())? {
        let r = r?;
        let at = sheet.start + r.offset() + 4;
        let p = r.payload();
        let k = r.kind().get();
        // Excel can resume an interrupted drawing with Continue after
        // Obj or TxO. Consume only the text and runs declared by TxO.
        if k == CONTINUE && text != 0 {
            let (flag, chars) = p.split_first().ok_or_else(unsupported)?;
            text = text.saturating_sub(chars.len() >> (flag & 1));
            continue;
        }
        if k == CONTINUE && runs != 0 {
            runs = runs.saturating_sub(p.len());
            continue;
        }
        text = 0;
        runs = 0;
        fragment = k == MSO_DRAWING || (fragment && k == CONTINUE);
        match k {
            super::stream::TXO if p.len() >= 14 => {
                text = usize::from(u16_at(p, 10));
                runs = usize::from(u16_at(p, 12));
                fragment = true;
            },
            BOF => {
                stack.push(drawings.len());
                drawings.push(Vec::new());
            },
            EOF => {
                stack.pop().ok_or_else(unsupported)?;
            },
            OBJ => {
                fragment = p.ends_with(&[0; 4]);
                if p.len() < 22 || u16_at(p, 0) != 0x15 {
                    return Err(unsupported());
                }
                if u16_at(p, 4) == 8
                    && crate::ole_object::parse_subrecords(p)
                        .map_err(|_| unsupported())?
                        .iter()
                        .any(|part| {
                            matches!(part, crate::ole_object::ObjSubrecord::PictureFormula(_))
                        })
                {
                    return Err(unsupported());
                }
                if u16_at(p, 4) == 25 && p.len() >= 42 && u16_at(p, 22) == 13 {
                    notes.push((at + 26, u16_at(p, 6)));
                }
            },
            _ if fragment => {
                drawings[*stack.last().ok_or_else(unsupported)?].push(at..at + p.len())
            },
            _ => {},
        }
    }
    let mut maximum = info.spid_max;
    for ranges in drawings.iter().filter(|v| !v.is_empty()) {
        let mut bytes = Vec::new();
        for range in ranges {
            bytes.extend_from_slice(&book[range.clone()]);
        }
        litchi_odraw::image::count_references(&bytes, &mut counts).map_err(|_| unsupported())?;
        let dg = header(&bytes, 8)?;
        if dg.kind != RecordKind::Dg.raw() || dg.length != 8 || bytes.len() < 24 || next >= 4095 {
            return Err(unsupported());
        }
        next += 1;
        bytes[8..10].copy_from_slice(&((next as u16) << 4).to_le_bytes());
        let before = extra.len();
        for (i, c) in info.clusters.iter().enumerate() {
            if c.drawing == u32::from(dg.instance) {
                let slot = info.clusters.len() + 1 + extra.len() / 8;
                mapping[i + 1] = u32::try_from(slot)
                    .ok()
                    .and_then(|id| id.checked_mul(1024))
                    .ok_or_else(unsupported)?;
                extra.extend_from_slice(&next.to_le_bytes());
                extra.extend_from_slice(&c.used.to_le_bytes());
            }
        }
        if before == extra.len() {
            return Err(unsupported());
        }
        let mut remap = |bytes: &mut [u8], at: usize| -> Result<()> {
            let old = u32_at(bytes, at);
            if old == u32::MAX || old == 0 {
                return Ok(());
            }
            let base = mapping
                .get((old / 1024) as usize)
                .copied()
                .filter(|&v| v != 0)
                .ok_or_else(unsupported)?;
            let new = base + old % 1024;
            bytes[at..at + 4].copy_from_slice(&new.to_le_bytes());
            maximum = maximum.max(new.checked_add(1).ok_or_else(unsupported)?);
            Ok(())
        };
        remap(&mut bytes, 20)?;
        let mut at = 0;
        while at < bytes.len() {
            let h = header(&bytes, at)?;
            at += 8;
            if h.version == 15 {
                continue;
            }
            let end = at
                .checked_add(h.length)
                .filter(|e| *e <= bytes.len())
                .ok_or_else(unsupported)?;
            match RecordKind::from_raw(h.kind) {
                RecordKind::Sp if h.length == 8 => remap(&mut bytes, at)?,
                RecordKind::ConnectorRule if h.length == 24 => {
                    for offset in [4, 8, 12] {
                        remap(&mut bytes, at + offset)?;
                    }
                },
                RecordKind::ArcRule | RecordKind::CalloutRule if h.length >= 8 => {
                    remap(&mut bytes, at + 4)?
                },
                RecordKind::AlignRule
                | RecordKind::ClientRule
                | RecordKind::Sp
                | RecordKind::ConnectorRule => return Err(unsupported()),
                _ => {},
            }
            at = end;
        }
        add(&mut group.bytes, 24, u32_at(&bytes, 16))?;
        add(&mut group.bytes, 28, 1)?;
        let mut at = 0;
        for range in ranges {
            book[range.clone()].copy_from_slice(&bytes[at..at + range.len()]);
            at += range.len();
        }
    }
    if extra.is_empty() {
        return Err(unsupported());
    }
    for (at, id) in notes {
        let guid = crate::writer::deterministic_comment_guid(next as usize, 0, 0, id);
        book[at..at + 16].copy_from_slice(&guid);
    }
    for (entry, count) in store.iter().zip(&counts[1..]) {
        if *count != 0 {
            if !entry.fbse {
                return Err(unsupported());
            }
            add(&mut group.bytes, entry.at + 32, *count)?;
        }
    }
    let end = 32 + info.clusters.len() * 8;
    let n = u32::try_from(extra.len()).map_err(|_| unsupported())?;
    add(&mut group.bytes, 4, n)?;
    add(&mut group.bytes, 12, n)?;
    add(&mut group.bytes, 20, n / 8)?;
    group.bytes[16..20].copy_from_slice(&maximum.to_le_bytes());
    group.bytes.splice(end..end, extra);
    splice(
        book,
        globals.records[group.first].start,
        globals.records[group.end - 1].end,
        &group.encode()?,
    )
}
