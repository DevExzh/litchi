//! State machine for collecting one contiguous worksheet `ListObject` family.

use super::super::codec::{PendingFeature, u16_at, u32_at, validate_frt, validate_frt_any};
use super::super::model::ListObject;
use super::super::{
    AUTO_FILTER12_RECORD_TYPE, CONTINUE_FRT11_RECORD_TYPE, FEAT_HDR11_RECORD_TYPE,
    FEATURE11_RECORD_TYPE, FEATURE12_RECORD_TYPE, ISF_LIST, LIST12_RECORD_TYPE, MAX_FEATURE_BYTES,
    MAX_PAYLOAD, invalid,
};
use super::future::PendingFuture;
use super::validation::validate_tables;
use crate::{Error, Result};
use std::collections::HashSet;

/// Where a worksheet's record stream stands relative to its one list FEAT11
/// family (the list FeatHdr11 followed directly by the table features).
///
/// ```text
/// Before --list FeatHdr11--> Open --record outside the list family--> Closed
/// Open   --list family record--> Open
/// ```
///
/// A FeatHdr11, Feature11 or Feature12 of another feature counts as outside
/// the list family. A table feature is refused in `Before`, a second list
/// FeatHdr11 in `Open`, and every list header, table feature and List12 in
/// `Closed`.
#[derive(Clone, Copy)]
enum Feat11FamilyState {
    Before,
    Open,
    Closed,
}

impl Feat11FamilyState {
    const fn is_before(self) -> bool {
        match self {
            Self::Before => true,
            Self::Open | Self::Closed => false,
        }
    }

    const fn is_closed(self) -> bool {
        match self {
            Self::Before | Self::Open => false,
            Self::Closed => true,
        }
    }

    /// A record outside the list family ends a family that has begun.
    const fn leave_family(&mut self) {
        *self = match *self {
            Self::Before => Self::Before,
            Self::Open | Self::Closed => Self::Closed,
        };
    }
}

pub(crate) struct ListObjectCollector {
    family: Feat11FamilyState,
    pending: Option<PendingFeature>,
    current: Option<ListObject>,
    pending_future: Option<PendingFuture>,
    kinds: HashSet<u16>,
    list12_count: usize,
    sort_continuations: usize,
    tables: Vec<ListObject>,
    /// Tables read without a table style.
    unstyled: u32,
}

impl ListObjectCollector {
    pub(crate) fn new() -> Self {
        Self {
            family: Feat11FamilyState::Before,
            pending: None,
            current: None,
            pending_future: None,
            kinds: HashSet::new(),
            list12_count: 0,
            sort_continuations: 0,
            tables: Vec::new(),
            unstyled: 0,
        }
    }

    pub(crate) fn feed_record(&mut self, rt: u16, data: &[u8]) -> Result<()> {
        if self.family.is_before()
            && matches!(
                rt,
                AUTO_FILTER12_RECORD_TYPE
                    | crate::sort_data::SORT_DATA_RECORD_TYPE
                    | crate::sort_data::CONTINUE_FRT12_RECORD_TYPE
            )
        {
            return Ok(());
        }
        let family = matches!(
            rt,
            FEAT_HDR11_RECORD_TYPE
                | FEATURE11_RECORD_TYPE
                | FEATURE12_RECORD_TYPE
                | CONTINUE_FRT11_RECORD_TYPE
                | LIST12_RECORD_TYPE
                | AUTO_FILTER12_RECORD_TYPE
                | crate::sort_data::SORT_DATA_RECORD_TYPE
                | crate::sort_data::CONTINUE_FRT12_RECORD_TYPE
        );
        if !family {
            if !self.family.is_before() {
                if self.sort_continuations != 0 {
                    return Err(invalid(rt, "incomplete table SortData continuation chain"));
                }
                self.materialize()?;
                self.finish_future()?;
                self.family = Feat11FamilyState::Closed;
            }
            return Ok(());
        }
        if rt == FEAT_HDR11_RECORD_TYPE {
            // FeatHdr11 is shared by all Feat11 feature families. Leave non-list
            // discriminators to their dedicated collectors.
            if data.len() < 14 || u16_at(data, 12, rt, "isf")? != ISF_LIST {
                self.family.leave_family();
                return Ok(());
            }
            if self.family.is_closed() {
                return Err(invalid(rt, "noncontiguous list FEAT11 family"));
            }
            if !self.family.is_before() || data.len() != 29 {
                return Err(invalid(rt, "duplicate or malformed FeatHdr11"));
            }
            validate_frt(data, rt, false)?;
            if u16_at(data, 12, rt, "isf")? != ISF_LIST
                || data[14] != 1
                || u32_at(data, 15, rt, "reserved2")? != u32::MAX
                || u32_at(data, 19, rt, "reserved3")? != u32::MAX
                || u16_at(data, 27, rt, "reserved4")? != 0
            {
                return Err(invalid(rt, "invalid FeatHdr11 fields"));
            }
            // idListNext is read for its bounds check only; nothing uses it.
            u32_at(data, 23, rt, "idListNext")?;
            self.family = Feat11FamilyState::Open;
        } else if matches!(rt, FEATURE11_RECORD_TYPE | FEATURE12_RECORD_TYPE) {
            if data.len() < 14 || u16_at(data, 12, rt, "isf")? != ISF_LIST {
                self.family.leave_family();
                return Ok(());
            }
            if self.family.is_closed() {
                return Err(invalid(rt, "noncontiguous list FEAT11 family"));
            }
            if self.family.is_before() {
                return Err(invalid(rt, "table feature without FeatHdr11"));
            }
            if self.sort_continuations != 0 {
                return Err(invalid(
                    rt,
                    "table feature interrupts SortData continuation chain",
                ));
            }
            self.materialize()?;
            self.finish_future()?;
            self.flush()?;
            if data.len() > MAX_PAYLOAD {
                return Err(invalid(rt, "base table feature exceeds BIFF record limit"));
            }
            self.pending = Some(PendingFeature {
                record_type: rt,
                base: data.to_vec(),
                continuations: Vec::new(),
                combined: data.to_vec(),
            });
            self.kinds.clear();
            self.list12_count = 0;
        } else if rt == CONTINUE_FRT11_RECORD_TYPE {
            let pending = self
                .pending
                .as_mut()
                .ok_or_else(|| invalid(rt, "orphan ContinueFrt11"))?;
            if pending.base.len() != MAX_PAYLOAD
                || pending
                    .continuations
                    .last()
                    .is_some_and(|v| v.len() != MAX_PAYLOAD)
            {
                return Err(invalid(
                    rt,
                    "ContinueFrt11 follows a non-full feature fragment",
                ));
            }
            if !(12..=MAX_PAYLOAD).contains(&data.len()) {
                return Err(invalid(rt, "invalid ContinueFrt11 length"));
            }
            validate_frt(data, rt, false)?;
            pending.combined.extend_from_slice(&data[12..]);
            if pending.combined.len() > MAX_FEATURE_BYTES {
                return Err(Error::ReaderLimit {
                    collection: "table feature bytes",
                    limit: MAX_FEATURE_BYTES,
                });
            }
            pending.continuations.push(data.to_vec());
        } else if rt == LIST12_RECORD_TYPE {
            self.materialize()?;
            self.finish_future()?;
            if self.family.is_closed() {
                return Err(invalid(rt, "noncontiguous list FEAT11 family"));
            }
            let kind = self
                .current
                .as_mut()
                .ok_or_else(|| invalid(rt, "List12 without Feature11"))?
                .apply_list12(data)?;
            if !self.kinds.insert(kind) {
                return Err(invalid(rt, "duplicate List12 type"));
            }
            self.list12_count += 1;
        } else if rt == AUTO_FILTER12_RECORD_TYPE {
            self.materialize()?;
            self.finish_future()?;
            if self.current.is_none() || self.list12_count == 0 {
                return Err(invalid(
                    rt,
                    "AutoFilter12 is not attached after a table List12",
                ));
            }
            if self.current.as_ref().is_some_and(|table| {
                table.autofilter12_criteria.is_some()
                    || table
                        .opaque_future_records
                        .iter()
                        .any(|future| future.record_type == AUTO_FILTER12_RECORD_TYPE)
            }) {
                return Err(invalid(rt, "duplicate AutoFilter12 for table"));
            }
            if !(12..=MAX_PAYLOAD).contains(&data.len()) {
                return Err(invalid(rt, "invalid AutoFilter12 length"));
            }
            validate_frt_any(data, rt)?;
            self.pending_future = Some(PendingFuture::new(data.to_vec(), self.list12_count));
        } else if rt == crate::sort_data::SORT_DATA_RECORD_TYPE {
            self.materialize()?;
            self.finish_future()?;
            let table = self
                .current
                .as_ref()
                .ok_or_else(|| invalid(rt, "SortData without table feature"))?;
            if data.len() != 38
                || ((u16_at(data, 12, rt, "sort flags")? >> 3) & 0x7) != 1
                || u32_at(data, 34, rt, "sort parent id")? != table.id.value()
            {
                return Err(invalid(
                    rt,
                    "table SortData parent does not match Feature11/12",
                ));
            }
            self.sort_continuations = u32_at(data, 30, rt, "sort condition count")? as usize;
        } else if let Some(future) = self.pending_future.as_mut() {
            future.push_continuation(rt, data)?;
        } else if self.sort_continuations != 0 {
            self.sort_continuations -= 1;
        } else {
            return Err(invalid(rt, "orphan ContinueFrt12 in table feature family"));
        }
        Ok(())
    }

    fn materialize(&mut self) -> Result<()> {
        let Some(pending) = self.pending.take() else {
            return Ok(());
        };
        let source_type = u32_at(&pending.combined, 35, pending.record_type, "lt")?;
        self.current = Some(
            if pending.record_type == FEATURE12_RECORD_TYPE && source_type == 3 {
                ListObject::parse_external_feature12(pending)?
            } else if pending.record_type == FEATURE12_RECORD_TYPE && source_type > 3 {
                ListObject::parse_opaque_feature12(pending)?
            } else {
                ListObject::parse_feature(&pending.combined, pending.record_type)?
            },
        );
        Ok(())
    }

    fn finish_future(&mut self) -> Result<()> {
        if let Some(future) = self.pending_future.take() {
            let table = self
                .current
                .as_mut()
                .ok_or_else(|| invalid(AUTO_FILTER12_RECORD_TYPE, "detached AutoFilter12"))?;
            future.finish(table)?;
        }
        Ok(())
    }

    fn flush(&mut self) -> Result<()> {
        if let Some(table) = self.current.take() {
            // A table without its List12 style reads with none, as
            // LibreOffice reads it.
            table.validate_structure()?;
            if table.style.is_none() {
                self.unstyled = self.unstyled.saturating_add(1);
            }
            self.tables.push(table);
        }
        Ok(())
    }

    #[cfg(test)]
    pub(crate) fn finish(self) -> Result<Vec<ListObject>> {
        self.finish_counting().map(|(tables, _)| tables)
    }

    /// [`Self::finish`], with the number of tables read without a table
    /// style (`List12` `TableStyleInfo`).
    pub(crate) fn finish_counting(mut self) -> Result<(Vec<ListObject>, u32)> {
        if self.sort_continuations != 0 {
            return Err(invalid(
                crate::sort_data::SORT_DATA_RECORD_TYPE,
                "incomplete table SortData continuation chain",
            ));
        }
        self.materialize()?;
        self.finish_future()?;
        self.flush()?;
        validate_tables(&self.tables)?;
        Ok((self.tables, self.unstyled))
    }
}
