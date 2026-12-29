//! Worksheet table geometry for both full-axis and rectangular shifts.
use super::{Band, Error, RawRecord, Result, binary, features, refused};
use crate::list_object::{
    self, AUTO_FILTER12_RECORD_TYPE, CONTINUE_FRT11_RECORD_TYPE, LIST12_RECORD_TYPE,
};
use std::collections::BTreeSet;

impl Band {
    pub(in crate::cell_values::structural) fn move_list(
        &self,
        p: &mut [u8],
        records: &[RawRecord],
        sheet: &str,
        names: Option<&BTreeSet<String>>,
    ) -> Result<bool> {
        if binary::read_u16_le_at(p, 12)? != list_object::ISF_LIST {
            return Ok(false);
        }
        // Only the second Ref8U is authoritative. Keep an undefined FRT
        // reference unchanged so the inverse restores the same bytes.
        let area = features::read(
            p.get(27..)
                .ok_or_else(|| refused("truncated table range"))?,
        )?;
        if !self.touches(area) {
            return Ok(false);
        }
        let kind = records[0].kind;
        let name = list_object::feature_name(p, kind)?;
        let pivot = names.is_some_and(|ns| ns.contains(&name.to_lowercase()));
        let blocked = || {
            let label = if pivot { "pivot source table" } else { "table" };
            Error::UnsupportedFeature(format!(
                "the shift would break {label} {name:?} on sheet {sheet:?}. Make this change in Excel"
            ))
        };
        let [start, end, x, y] = self.axes(self.area);
        let [first, last, lo, hi] = self.axes(area);
        let inside = self.vertical
            && start > first
            && x <= lo
            && hi <= y
            && (self.insert || end < last || end == last && p.get(47) == Some(&0));
        let dependent = records[1..]
            .iter()
            .find(|r| r.kind != LIST12_RECORD_TYPE)
            .is_some_and(|r| {
                matches!(
                    r.kind,
                    CONTINUE_FRT11_RECORD_TYPE
                        | AUTO_FILTER12_RECORD_TYPE
                        | crate::sort_data::SORT_DATA_RECORD_TYPE
                )
            });
        if pivot
            || dependent
            || (!self.whole(area) && !inside)
            || !list_object::simple_range(p, kind)
        {
            return Err(blocked());
        }
        let count = u32::from(end - start) + 1;
        let max = if self.vertical { 65535 } else { 255 };
        let shift = |n: u16| {
            if self.insert {
                u32::from(n).checked_add(count).filter(|&v| v <= max)
            } else {
                u32::from(n).checked_sub(count)
            }
            .map(|v| v as u16)
            .ok_or_else(blocked)
        };
        let (a, b) = (if inside { first } else { shift(first)? }, shift(last)?);
        if self.vertical && b - a < u16::from(p[43]) + u16::from(p[47]) {
            return Err(blocked());
        }
        let offset = if self.vertical { 0 } else { 4 };
        let echo = p[4..12] == p[27..35];
        for at in [27, 4].into_iter().take(if echo { 2 } else { 1 }) {
            let at = at + offset;
            p[at..at + 2].copy_from_slice(&a.to_le_bytes());
            p[at + 2..at + 4].copy_from_slice(&b.to_le_bytes());
        }
        Ok(true)
    }
}
