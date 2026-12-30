//! Table identifiers and display names are unique across the workbook.
//! Patch the copied FEAT11 family together, retaining the column records.

use super::codec::{append_string, parse_string};
use super::{
    AUTO_FILTER12_RECORD_TYPE, CONTINUE_FRT11_RECORD_TYPE, FEAT_HDR11_RECORD_TYPE as HEADER,
    FEATURE11_RECORD_TYPE as FEATURE, FEATURE12_RECORD_TYPE as FEATURE12, ISF_LIST,
    LIST12_RECORD_TYPE as LIST,
};
use crate::{Error, Result, sheet_features, sheet_name};
use litchi_core::binary::{read_u16_le_at, read_u32_le_at};
use litchi_core::edit::RefusalKind;
use std::collections::BTreeSet;
use std::ops::Range;

fn unsupported() -> Error {
    Error::refused(
        RefusalKind::UnsupportedTarget,
        "copy sheet",
        "a linked, continued or dependent table cannot be assigned a new identity. Copy this sheet in Excel",
    )
}

pub(crate) fn copy_tables(book: &mut Vec<u8>, sheet: Range<usize>) -> Result<()> {
    let mut names = BTreeSet::new();
    let mut id = 0;
    let mut start = None;
    let mut end = 0;
    for r in litchi_biff::Records::new(book, litchi_biff::Limits::default())? {
        let r = r?;
        let p = r.payload();
        let kind = r.kind().get();
        let local = sheet.contains(&r.offset());
        match kind {
            0x0018 if p.first().is_some_and(|v| v & 0x20 == 0) => {
                names.insert(sheet_name::key(
                    &sheet_features::edit::defined_name(p).ok_or_else(unsupported)?,
                ));
            },
            HEADER if local && read_u16_le_at(p, 12)? == ISF_LIST => start = Some(r.offset()),
            FEATURE | FEATURE12 if read_u16_le_at(p, 12)? == ISF_LIST => {
                id = id.max(read_u32_le_at(p, 39)?);
                names.insert(sheet_name::key(&super::feature_name(p, kind)?));
                if local {
                    end = r.offset() + r.encoded().len();
                }
            },
            LIST if local => end = r.offset() + r.encoded().len(),
            CONTINUE_FRT11_RECORD_TYPE
            | AUTO_FILTER12_RECORD_TYPE
            | crate::sort_data::SORT_DATA_RECORD_TYPE
                if local && start.is_some() =>
            {
                return Err(unsupported());
            },
            _ => {},
        }
    }
    let start = start.filter(|s| *s < end).ok_or_else(unsupported)?;
    let mut out = Vec::new();
    let mut name = String::new();
    let mut original = None;
    for r in litchi_biff::Records::new(&book[start..end], litchi_biff::Limits::default())? {
        let r = r?;
        let kind = r.kind().get();
        let p = r.payload();
        let mut updated = p.to_vec();
        match kind {
            HEADER if p.len() >= 27 && out.is_empty() => {},
            FEATURE | FEATURE12
                if read_u32_le_at(p, 35)? == 0 && read_u16_le_at(p, 12)? == ISF_LIST =>
            {
                original = Some(read_u32_le_at(p, 39)?);
                loop {
                    id = id.checked_add(1).ok_or_else(unsupported)?;
                    name = format!("Table{id}");
                    if !names.contains(&sheet_name::key(&name)) {
                        break;
                    }
                }
                updated[39..43].copy_from_slice(&id.to_le_bytes());
                let mut tail = parse_string(p, 99, kind, "table name")?.1;
                updated.truncate(99);
                append_string(&mut updated, &name);
                if read_u32_le_at(p, 63)? & 0x0010_0000 != 0 {
                    updated.extend_from_slice(p.get(tail..tail + 2).ok_or_else(unsupported)?);
                    tail = parse_string(p, tail + 2, kind, "entryId")?.1;
                    append_string(&mut updated, &id.to_string());
                }
                updated.extend_from_slice(&p[tail..]);
                if read_u32_le_at(p, 21)? != 0 {
                    let length = (updated.len() - 35) as u32;
                    updated[21..25].copy_from_slice(&length.to_le_bytes());
                }
            },
            LIST if Some(read_u32_le_at(p, 14)?) == original => {
                updated[14..18].copy_from_slice(&id.to_le_bytes());
                if read_u16_le_at(p, 12)? == 2 {
                    let tail = parse_string(p, 18, kind, "display name")?.1;
                    updated.truncate(18);
                    append_string(&mut updated, &name);
                    updated.extend_from_slice(&p[tail..]);
                }
            },
            _ => return Err(unsupported()),
        }
        if updated.len() > super::MAX_PAYLOAD {
            return Err(unsupported());
        }
        out.extend(sheet_features::record(kind, &updated)?);
    }
    out[27..31].copy_from_slice(&id.checked_add(1).ok_or_else(unsupported)?.to_le_bytes());
    sheet_features::splice(book, start, end, &out)
}
