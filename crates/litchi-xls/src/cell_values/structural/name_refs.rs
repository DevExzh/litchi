//! A PtgName selects a one-based Lbl slot, even when the name is built in.
//! Walk physical records so embedded charts are included in the same check.

use super::{
    ARRAY, BRAI, CF, CONTINUE, DV, EOF, FORMULA, LBL, OBJ, SHARED_FORMULA, binary, extern_sheets,
    formula_anchor, raw_records, rules,
};
use crate::formula_metadata::{formula_payload_parts, validate_formula_extra, visit_formula_links};
use crate::list_object::{self, ListObjectCollector, ListObjectSourceMetadata};
use crate::ole_object::ObjSubrecord;

const TXO: u16 = 0x01B6;

fn counted(data: &[u8], length_at: usize, start: usize) -> Option<&[u8]> {
    let length = usize::from(binary::read_u16_le_at(data, length_at).ok()?);
    data.get(start..start + length)
}

// ObjectParsedFormula starts with a length and four unused bytes. An
// embedded object can also have an embedInfo suffix after its PtgTbl.
fn object_tokens(data: &[u8]) -> Option<&[u8]> {
    if data.is_empty() {
        return Some(data);
    }
    let tokens = counted(data, 0, 6)?;
    if tokens.is_empty() {
        return None;
    }
    // In a picture link the four bytes of PtgTbl are an object-specific
    // value, not a worksheet address with a reserved high column byte.
    if matches!(tokens, [0x02, _, _, _, _]) {
        return Some(&[]);
    }
    Some(tokens)
}

/// None means a formula could not be framed and the name must be kept.
pub(crate) fn references_name_from(workbook: &[u8], first: u32) -> Option<bool> {
    visit(workbook, 0..0, &mut |_, ordinal, _| ordinal >= first)
}

/// Report the owning name (zero for other records), referenced ordinal
/// and its position in the stream. An assembled object or table formula
/// may be read from a separate buffer and has no writable position.
pub(in crate::cell_values) fn visit(
    workbook: &[u8],
    skip: std::ops::Range<usize>,
    accept: &mut dyn FnMut(usize, u32, Option<usize>) -> bool,
) -> Option<bool> {
    visit_links(workbook, skip, &mut |owner, link, at| match link {
        Link::Name(n) => accept(owner, n, at),
        Link::Sheet(_) => false,
    })
}

pub(in crate::cell_values) enum Link {
    Name(u32),
    Sheet(u16),
}

pub(in crate::cell_values) fn visit_links(
    workbook: &[u8],
    skip: std::ops::Range<usize>,
    accept: &mut dyn FnMut(usize, Link, Option<usize>) -> bool,
) -> Option<bool> {
    let records = raw_records(workbook).ok()?;
    let links = extern_sheets(workbook, &records).ok()?;
    let mut tables = None;
    let mut name = 0;
    for (i, record) in records.iter().enumerate() {
        if skip.contains(&record.start) {
            continue;
        }
        let kind = record.kind;
        let owner = if kind == LBL {
            name += 1;
            name
        } else {
            0
        };
        let p = &workbook[record.start + 4..record.end];
        let mut used = false;
        let mut scan = |tokens: &[u8]| -> Option<()> {
            visit_formula_links(tokens, kind, &mut |xti, ordinal, offset| {
                // External names use the external book's own ordinal space.
                let local = xti.is_none_or(|index| {
                    links
                        .entries
                        .get(usize::from(index))
                        .is_none_or(|&(book, _, _)| Some(book) == links.self_book)
                });
                if local {
                    let at = workbook
                        .as_ptr_range()
                        .contains(&tokens.as_ptr())
                        .then(|| tokens.as_ptr().addr() - workbook.as_ptr().addr() + offset);
                    if let Some(ordinal) = ordinal {
                        used |= accept(owner, Link::Name(ordinal), at);
                    }
                    // A workbook-level XTI on PtgNameX selects the name's
                    // book and does not add a sheet to its dependencies.
                    if let Some(xti) = xti
                        && !(ordinal.is_some()
                            && links
                                .entries
                                .get(usize::from(xti))
                                .is_some_and(|&(_, a, b)| a == -2 && b == -2))
                    {
                        let at = if ordinal.is_some() {
                            at.and_then(|a| a.checked_sub(2))
                        } else {
                            at
                        };
                        used |= accept(owner, Link::Sheet(xti), at);
                    }
                } else if owner != 0
                    && let Some(slot) = xti
                {
                    used |= accept(owner, Link::Sheet(slot), None);
                }
            })
            .ok()
        };
        let continued = records
            .get(i + 1)
            .is_some_and(|r| matches!(r.kind, CONTINUE | 0x0812 | 0x0875 | 0x087f));
        if continued
            && matches!(
                kind,
                FORMULA | SHARED_FORMULA | ARRAY | LBL | BRAI | CF | rules::CF12 | DV
            )
        {
            return None;
        }
        match kind {
            FORMULA => {
                let (tokens, extra) = formula_payload_parts(p).ok()?;
                validate_formula_extra(tokens, extra).ok()?;
                // PtgExp and PtgTbl refer to separately scanned shared/array
                // records or a data table, without any inline expression.
                if formula_anchor(tokens).is_none() {
                    scan(tokens)?;
                }
            },
            SHARED_FORMULA => scan(counted(p, 8, 10)?)?,
            ARRAY => scan(counted(p, 12, 14)?)?,
            LBL => {
                let wide = *p.get(14)? & 1;
                let start = 15 + usize::from(p[3]) * (1 + usize::from(wide));
                scan(counted(p, 4, start)?)?;
            },
            BRAI => {
                let tokens = counted(p, 6, 8)?;
                if p.len() != 8 + tokens.len() {
                    return None;
                }
                scan(tokens)?;
            },
            CF | rules::CF12 | DV => {
                for range in rules::rule_formula_ranges(kind, p).ok()? {
                    scan(p.get(range)?)?;
                }
            },
            TXO => scan(object_tokens(counted(p, 16, 18)?)?)?,
            OBJ => {
                let parts = crate::ole_object::parse_subrecords(p).ok()?;
                // A Continue after a complete Obj can resume the drawing.
                if continued && !matches!(parts.last(), Some(ObjSubrecord::End)) {
                    return None;
                }
                for part in &parts {
                    match part {
                        ObjSubrecord::PictureFormula(f) => scan(object_tokens(&f.formula)?)?,
                        ObjSubrecord::ListBoxData(f) => scan(object_tokens(&f.formula)?)?,
                        // The formula comes first, so it is readable even when the
                        // list fields after it are not, as for AutoFilter arrows.
                        ObjSubrecord::RawListBoxData { data, .. } => {
                            scan(object_tokens(counted(data, 0, 2)?)?)?
                        },
                        // FtMacro and ObjLinkFmla use the subrecord length as cbFmla.
                        ObjSubrecord::Unknown {
                            kind: 0x04 | 0x0e | 0x14,
                            data,
                        } => scan(object_tokens(data)?)?,
                        ObjSubrecord::Unknown { kind: 0x13, .. } => return None,
                        _ => {},
                    }
                }
            },
            list_object::FEAT_HDR11_RECORD_TYPE
            | list_object::FEATURE11_RECORD_TYPE
            | list_object::FEATURE12_RECORD_TYPE => {
                tables.get_or_insert_with(ListObjectCollector::new);
            },
            EOF => {
                if let Some(collector) = tables.take() {
                    for table in &collector.finish_counting().ok()?.0 {
                        if table.opaque_feature().is_some() {
                            return None;
                        }
                        for col in table.columns() {
                            if let Some(tokens) = col.total_formula_tokens() {
                                scan(tokens)?;
                            }
                        }
                        if let Some(ListObjectSourceMetadata::Web(web)) = table.source_metadata() {
                            for field in web.fields() {
                                if let Some(tokens) = field.calculated_formula_tokens() {
                                    scan(tokens)?;
                                }
                            }
                        }
                    }
                }
            },
            _ => {},
        }
        if used {
            return Some(true);
        }
        if let Some(collector) = &mut tables {
            collector.feed_record(kind, p).ok()?;
        }
    }
    if tables.is_some() {
        return None;
    }
    Some(false)
}

#[cfg(test)]
mod tests {
    use super::*;

    fn record(kind: u16, payload: &[u8]) -> Vec<u8> {
        let mut bytes = kind.to_le_bytes().to_vec();
        bytes.extend((payload.len() as u16).to_le_bytes());
        bytes.extend(payload);
        bytes
    }

    #[test]
    fn scans_each_formula_at_token_boundaries() {
        // The three operand classes share the same one-based name index.
        for opcode in [0x23, 0x43, 0x63] {
            let name = [opcode, 2, 0, 0, 0];
            for (kind, length_at, at, trailer) in [
                (FORMULA, 20, 22, 0),
                (ARRAY, 12, 14, 0),
                (SHARED_FORMULA, 8, 10, 0),
                (LBL, 4, 16, 0),
                (BRAI, 6, 8, 0),
                (CF, 2, 12, 0),
                (DV, 16, 20, 4),
                (rules::CF12, 24, 26, 22),
                (TXO, 18, 24, 1),
            ] {
                let mut body = vec![0; at];
                body[length_at] = 5;
                match kind {
                    LBL => body[3] = 1,
                    rules::CF12 => body[12] = 2,
                    TXO => body[16] = 12,
                    _ => {},
                }
                body.extend(name);
                body.resize(body.len() + trailer, 0);
                let bytes = record(kind, &body);
                assert!(references_name_from(&bytes, 2).unwrap(), "{kind:#x}");
                assert!(!references_name_from(&bytes, 3).unwrap(), "{kind:#x}");
            }
        }
        let object = record(0x14, &[5, 0, 0, 0, 0, 0, 0x23, 2, 0, 0, 0, 0]);
        assert!(references_name_from(&record(OBJ, &object), 2).unwrap());
        let object = record(0x09, &[12, 0, 5, 0, 0, 0, 0, 0, 2, 0, 120, 66, 1, 0]);
        assert!(!references_name_from(&record(OBJ, &object), 1).unwrap());
        // An apparent name inside PtgStr is only string data.
        let text = [0x17, 5, 0, 0x43, 2, 0, 0, 0];
        let mut body = vec![0; 8];
        body[6] = 8;
        body.extend(text);
        assert!(!references_name_from(&record(BRAI, &body), 1).unwrap());
        body[8] = 0xff;
        assert!(references_name_from(&record(BRAI, &body), 1).is_none());
        body.pop();
        assert!(references_name_from(&record(BRAI, &body), 1).is_none());
    }
}
