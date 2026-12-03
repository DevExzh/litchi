//! Record boundaries of calculated cache fields and calculated items
//! ([MS-XLS] 2.1.7.12). Keep formulas and their operands together.

use super::codec::cache_invalid;
use crate::Result;

type Records<'a> = [(u16, &'a [u8])];

fn take<'a>(records: &Records<'a>, index: &mut usize, kind: u16) -> Result<&'a [u8]> {
    let &(actual, data) = records
        .get(*index)
        .ok_or_else(|| cache_invalid(kind, "incomplete PivotCache formula record sequence"))?;
    if actual != kind {
        return Err(cache_invalid(
            actual,
            format!("expected PivotCache formula record 0x{kind:04X}"),
        ));
    }
    *index += 1;
    Ok(data)
}

fn word(data: &[u8], offset: usize, kind: u16) -> Result<u16> {
    let b = data
        .get(offset..offset + 2)
        .ok_or_else(|| cache_invalid(kind, "incomplete PivotCache formula metadata"))?;
    Ok(u16::from_le_bytes([b[0], b[1]]))
}

fn formula(records: &Records<'_>, index: &mut usize) -> Result<()> {
    let data = take(records, index, 0xf9)?;
    let bytes = usize::from(word(data, 0, 0xf9)?);
    let names = word(data, 2, 0xf9)?;
    if data.len() != 4 + bytes {
        return Err(cache_invalid(
            0xf9,
            "PivotParsedFormula token length differs from SxFmla payload",
        ));
    }
    for _ in 0..names {
        let name = take(records, index, 0xf6)?;
        if name.len() != 8 {
            return Err(cache_invalid(0xf6, "invalid SxName length"));
        }
        let pairs = word(name, 6, 0xf6)?;
        if pairs > 1 {
            return Err(cache_invalid(0xf6, "SxName has more than one SXPair"));
        }
        for _ in 0..pairs {
            if take(records, index, 0xf8)?.len() != 8 {
                return Err(cache_invalid(0xf8, "invalid SXPair length"));
            }
        }
    }
    Ok(())
}

fn encoded(records: &Records<'_>) -> Vec<u8> {
    let mut bytes = Vec::new();
    for &(kind, data) in records {
        bytes.extend_from_slice(&kind.to_le_bytes());
        // Every payload came from one frame with a two-byte length.
        bytes.extend_from_slice(&(data.len() as u16).to_le_bytes());
        bytes.extend_from_slice(data);
    }
    bytes
}

pub(super) fn field(records: &Records<'_>, index: &mut usize) -> Result<Vec<u8>> {
    let start = *index;
    formula(records, index)?;
    Ok(encoded(&records[start..*index]))
}

pub(super) fn item(records: &Records<'_>, index: &mut usize) -> Result<Vec<u8>> {
    let start = *index;
    formula(records, index)?;
    let rule = take(records, index, 0xf0)?;
    if !matches!(rule.len(), 8 | 12) {
        return Err(cache_invalid(0xf0, "invalid SxRule length"));
    }
    for _ in 0..word(rule, 6, 0xf0)? {
        let filter = take(records, index, 0xf2)?;
        if filter.len() != 8 {
            return Err(cache_invalid(0xf2, "invalid SxFilt length"));
        }
        let count = usize::from(word(filter, 6, 0xf2)?);
        if count != 0 || records.get(*index).is_some_and(|r| r.0 == 0xf5) {
            let mut len = take(records, index, 0xf5)?.len();
            while records.get(*index).is_some_and(|r| r.0 == 0x3c) {
                len += take(records, index, 0x3c)?.len();
            }
            if len != 2 * count {
                return Err(cache_invalid(0xf5, "SxItm count differs from SxFilt"));
            }
        }
    }
    if take(records, index, 0x103)?.len() != 4 {
        return Err(cache_invalid(0x103, "invalid SXFormula length"));
    }
    Ok(encoded(&records[start..*index]))
}

/// Resolve the SxName operands of a field formula into source field names.
pub(super) fn expression(
    encoded: &[u8],
    cache: &super::PivotCache,
) -> std::result::Result<litchi_sheet::formula::Expr, crate::formula_expr::DecodeError> {
    use crate::formula_expr::DecodeError::Invalid;
    let mut frames =
        litchi_biff::Records::new(encoded, litchi_biff::Limits::default()).map_err(|_| Invalid)?;
    let head = frames.next().ok_or(Invalid)?.map_err(|_| Invalid)?;
    let tokens = head.payload().get(4..).ok_or(Invalid)?;
    let mut names = Vec::new();
    for frame in frames {
        let frame = frame.map_err(|_| Invalid)?;
        let b = frame.payload();
        if frame.kind().get() != 0xf6 || b.len() != 8 || b[6..] != [0, 0] {
            return Err(Invalid);
        }
        let index = usize::from(u16::from_le_bytes([b[2], b[3]]));
        names.push(
            cache
                .fields()
                .get(index)
                .filter(|_| b[0] & 2 == 0)
                .map(super::PivotCacheField::name),
        );
    }
    crate::formula_expr::decode_pivot(tokens, &names)
}
