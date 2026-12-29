//! Patch the fields of an existing ordinary table without re-encoding its
//! formatting, calculated column flags, internal field names or criteria.
use super::binary::{append_range, append_string, parse_string, record, u16_at, u32_at};
use crate::list_object::{FEATURE12_RECORD_TYPE, LIST12_RECORD_TYPE, ListObject};
use crate::sheet_features::edit::{Result, refused};
use litchi_core::edit::RefusalKind;

impl ListObject {
    pub(crate) fn patch_feature(&self, table: &Self, mut data: Vec<u8>) -> Result<Vec<u8>> {
        let rt = u16_at(&data, 0, FEATURE12_RECORD_TYPE, "feature type")?;
        let mut fields = Vec::new();
        Self::parse_fields(&data, rt, Some(&mut fields))?;
        if fields.len() != table.columns.len() || self.id != table.id {
            return Err(refused(
                RefusalKind::UnsupportedContent,
                "keep the table identifier and column count",
            ));
        }
        if self.range != table.range {
            let mut range = Vec::new();
            append_range(&mut range, table.range);
            data[4..12].copy_from_slice(&range);
            data[27..35].copy_from_slice(&range);
        }
        data[43] = u8::from(table.has_header);
        data[47] = u8::from(table.has_totals);
        let mut flags = self.table_flags;
        if table.has_totals && !self.has_totals {
            flags = flags.with_shown_total_row(true);
        }
        if self.autofilter != table.autofilter {
            flags = flags
                .with_auto_filter(table.autofilter)
                .with_persist_auto_filter(table.autofilter)
                .with_apply_auto_filter(table.autofilter);
        }
        data[63..67].copy_from_slice(&flags.raw().to_le_bytes());
        let mut out = data[..99].to_vec();
        let mut cursor = 99;
        if self.name != table.name {
            cursor = parse_string(&data, 99, rt, "table name")?.1;
            append_string(&mut out, &table.name);
        }
        for ((old, col), [at, caption, end, filter, tail, cache, stop]) in
            self.columns.iter().zip(&table.columns).zip(fields)
        {
            let change = self.autofilter != table.autofilter;
            if change {
                if tail - filter > 6 {
                    return Err(refused(
                        RefusalKind::UnsupportedContent,
                        "clear the table filter criteria first",
                    ));
                }
                data[at + 24] = (data[at + 24] & !1) | u8::from(table.autofilter);
            }
            let total = old.aggregation != col.aggregation
                || old.total_formula != col.total_formula
                || old.total_string != col.total_string;
            if total {
                data[at + 12..at + 16].copy_from_slice(&col.aggregation.code().to_le_bytes());
                data[at + 24] =
                    (data[at + 24] & !0x80) | (u8::from(col.total_formula.is_some()) << 7);
                data[at + 25] = (data[at + 25] & !4) | (u8::from(col.total_string.is_some()) << 2);
            }
            if old.name != col.name {
                out.extend_from_slice(&data[cursor..caption]);
                append_string(&mut out, &col.name);
                cursor = end;
            }
            if change {
                out.extend_from_slice(&data[cursor..filter]);
                if table.autofilter {
                    out.extend_from_slice(&[0, 0, 0, 0, 255, 255]);
                }
                cursor = tail;
            }
            if total {
                out.extend_from_slice(&data[cursor..tail]);
                col.append_total(&mut out);
                cursor = cache;
            }
            if self.has_header != table.has_header {
                out.extend_from_slice(&data[cursor..cache]);
                if !table.has_header {
                    out.extend_from_slice(&0u32.to_le_bytes());
                } else if stop - cache > 4 {
                    return Err(refused(
                        RefusalKind::UnsupportedContent,
                        "the table has cached header formatting",
                    ));
                }
                cursor = stop;
            }
        }
        out.extend_from_slice(&data[cursor..]);
        if u32_at(&out, 21, rt, "cbFeatData")? != 0 {
            let length = (out.len() - 35) as u32;
            out[21..25].copy_from_slice(&length.to_le_bytes());
        }
        let rt = if !table.has_header
            || table
                .columns
                .iter()
                .any(|c| c.total_formula.is_some() || c.total_string.is_some())
        {
            FEATURE12_RECORD_TYPE
        } else {
            rt
        };
        out[..2].copy_from_slice(&rt.to_le_bytes());
        Ok(Self::feature_records(rt, out)?.concat())
    }

    pub(crate) fn patch_list(&self, table: &Self, data: &[u8], out: &mut Vec<u8>) -> Result<bool> {
        let rt = LIST12_RECORD_TYPE;
        let mut p = data[..18].to_vec();
        match u16_at(data, 12, rt, "lsd")? {
            1 if self.style != table.style => {
                let Some(style) = &table.style else {
                    return Ok(false);
                };
                let mut bits = u16_at(data, 18, rt, "style flags")? & !15;
                if self.style.as_ref().is_none_or(|s| s.name != style.name) {
                    bits &= !0x40;
                }
                p.extend_from_slice(&(bits | (style.bits() & 15)).to_le_bytes());
                append_string(&mut p, &style.name);
            },
            2 if self.name != table.name => {
                append_string(&mut p, &table.name);
                p.extend_from_slice(&data[parse_string(data, 18, rt, "display name")?.1..]);
            },
            _ => return Ok(false),
        }
        out.extend(record(rt, p)?);
        Ok(true)
    }
}
