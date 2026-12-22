//! A PtgName selects a one-based Lbl slot, even when the name is built in.
//! Walk physical records so embedded charts are included in the same check.

use super::{
    ARRAY, BRAI, CF, CONTINUE, DV, EOF, Error, FORMULA, LBL, OBJ, Result, SHARED_FORMULA, binary,
    extern_sheets, formula_anchor, raw_records, rules,
};
use crate::formula_metadata::{formula_payload_parts, validate_formula_extra, visit_formula_names};
use crate::list_object::{self, ListObjectCollector, ListObjectSourceMetadata};
use crate::ole_object::ObjSubrecord;

const TXO: u16 = 0x01B6;

fn unscannable() -> Error {
    Error::InvalidData("cannot locate BIFF8 name references".into())
}

fn counted(data: &[u8], length_at: usize, start: usize) -> Result<&[u8]> {
    let length = usize::from(binary::read_u16_le_at(data, length_at)?);
    data.get(start..start + length).ok_or_else(unscannable)
}

// ObjectParsedFormula starts with a length and four unused bytes. An
// embedded object can also have an embedInfo suffix after its PtgTbl.
fn object_tokens(data: &[u8]) -> Result<&[u8]> {
    if data.is_empty() {
        return Ok(data);
    }
    let tokens = counted(data, 0, 6)?;
    if tokens.is_empty() {
        return Err(unscannable());
    }
    // In a picture link the four bytes of PtgTbl are an object-specific
    // value, not a worksheet address with a reserved high column byte.
    if matches!(tokens, [0x02, _, _, _, _]) {
        return Ok(&[]);
    }
    Ok(tokens)
}

pub(crate) fn references_name_from(workbook: &[u8], first: u32) -> Result<bool> {
    let records = raw_records(workbook)?;
    let links = extern_sheets(workbook, &records)?;
    let mut tables = None;
    for (i, record) in records.iter().enumerate() {
        let kind = record.kind;
        let p = &workbook[record.start + 4..record.end];
        let mut used = false;
        let mut scan = |tokens: &[u8]| -> Result<()> {
            if formula_anchor(tokens).is_some() {
                return Ok(());
            }
            visit_formula_names(tokens, kind, &mut |xti, ordinal| {
                // External names use the external book's own ordinal space.
                let local = xti.is_none_or(|index| {
                    links
                        .entries
                        .get(usize::from(index))
                        .is_none_or(|&(book, _, _)| Some(book) == links.self_book)
                });
                used |= local && ordinal >= first;
            })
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
            return Err(unscannable());
        }
        match kind {
            FORMULA => {
                let (tokens, extra) = formula_payload_parts(p)?;
                validate_formula_extra(tokens, extra)?;
                scan(tokens)?;
            },
            SHARED_FORMULA => scan(counted(p, 8, 10)?)?,
            ARRAY => scan(counted(p, 12, 14)?)?,
            LBL => {
                let wide = *p.get(14).ok_or_else(unscannable)? & 1;
                let start = 15 + usize::from(p[3]) * (1 + usize::from(wide));
                scan(counted(p, 4, start)?)?;
            },
            BRAI => {
                let tokens = counted(p, 6, 8)?;
                if p.len() != 8 + tokens.len() {
                    return Err(unscannable());
                }
                scan(tokens)?;
            },
            CF | rules::CF12 | DV => {
                for range in rules::rule_formula_ranges(kind, p)? {
                    scan(p.get(range).ok_or_else(unscannable)?)?;
                }
            },
            TXO => scan(object_tokens(counted(p, 16, 18)?)?)?,
            OBJ => {
                let parts = crate::ole_object::parse_subrecords(p)?;
                // A Continue after a complete Obj can resume the drawing.
                if continued && !matches!(parts.last(), Some(ObjSubrecord::End)) {
                    return Err(unscannable());
                }
                for part in parts {
                    match part {
                        ObjSubrecord::PictureFormula(f) => scan(object_tokens(&f.formula)?)?,
                        ObjSubrecord::ListBoxData(f) if !f.partial => {
                            scan(object_tokens(&f.formula)?)?
                        },
                        // FtMacro and ObjLinkFmla use the subrecord length as cbFmla.
                        ObjSubrecord::Unknown {
                            kind: 0x04 | 0x0e | 0x14,
                            data,
                        } => scan(object_tokens(&data)?)?,
                        ObjSubrecord::ListBoxData(_)
                        | ObjSubrecord::RawListBoxData { .. }
                        | ObjSubrecord::Unknown { kind: 0x13, .. } => return Err(unscannable()),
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
                    for table in collector.finish_counting()?.0 {
                        if table.opaque_feature().is_some() {
                            return Err(unscannable());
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
            return Ok(true);
        }
        if let Some(collector) = &mut tables {
            collector.feed_record(kind, p)?;
        }
    }
    if tables.is_some() {
        return Err(unscannable());
    }
    Ok(false)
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
        assert!(references_name_from(&record(BRAI, &body), 1).is_err());
        body.pop();
        assert!(references_name_from(&record(BRAI, &body), 1).is_err());
    }
}
