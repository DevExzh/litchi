//! Worksheet formula placement. A definition belongs to the immediately
//! preceding formula. Later members need only its anchor and range.

use crate::formula::{FormulaStreams, GroupFrame, GroupKind, Range};
use crate::package::error::{Error, Result};
use crate::raw::{Kind, Limits, kind};

/// Both readers match this enum exhaustively. A new sheet-data record must
/// have a disposition in the grid and in the scalar scan.
#[derive(Clone, Copy)]
pub(crate) enum DataRecord {
    Row,
    Cell,
    Definition(GroupKind),
    End,
    Other,
}

impl DataRecord {
    #[inline]
    pub(crate) fn classify(typ: Kind) -> Self {
        match typ {
            kind::ROW_HDR => Self::Row,
            kind::END_SHEET_DATA => Self::End,
            kind::ARR_FMLA => Self::Definition(GroupKind::Array),
            kind::SHR_FMLA => Self::Definition(GroupKind::Shared),
            _ if crate::binary_index::is_cell_kind(typ) => Self::Cell,
            _ => Self::Other,
        }
    }
}

pub(crate) fn orphan_definition() -> Error {
    Error::InvalidFormula(
        "array/shared formula definition is not immediately preceded by a formula cell",
    )
}

pub(crate) enum GroupRole<'a, T> {
    Definition((u32, u32), GroupFrame<'a>),
    Member(T),
    Standalone,
}

/// Only the placement information survives the inflater chunk boundary.
pub(crate) struct FormulaSite {
    position: (u32, u32),
    target: Option<(u32, u32)>,
    expression: crate::formula::Result<()>,
}

impl FormulaSite {
    pub(crate) fn new(position: (u32, u32), formula: &FormulaStreams<'_>) -> Result<Self> {
        Ok(Self {
            position,
            target: formula.exp_cell()?,
            // Check a following definition before reporting an empty body,
            // preserving the grid's error order.
            expression: formula.check_expression(),
        })
    }

    pub(crate) fn follow<'a, T: Clone>(
        self,
        next: DataRecord,
        data: &'a [u8],
        limits: Limits,
        groups: &[((u32, u32), T)],
        range: impl Fn(&T) -> Range,
    ) -> Result<GroupRole<'a, T>> {
        if let DataRecord::Definition(kind) = next {
            let group = GroupFrame::parse(kind, data, limits)?;
            let target = self.target.ok_or(Error::InvalidFormula(
                "formula definition is not preceded by PtgExp",
            ))?;
            if target != self.position {
                return Err(Error::InvalidFormula(
                    "group definition at (, ) is referenced by PtgExp (, )",
                ));
            }
            if group.formula.is_placeholder() {
                return Err(Error::InvalidFormula(
                    "array/shared formula definition cannot contain PtgExp",
                ));
            }
            // A shared range can have holes, including its top-left cell.
            // The PtgExp just before the definition identifies its anchor.
            match kind {
                GroupKind::Array if group.range.top_left() != self.position => {
                    return Err(Error::InvalidFormula("BrtArrFmla range is not anchored"));
                },
                GroupKind::Shared if !group.range.contains(self.position.0, self.position.1) => {
                    return Err(Error::InvalidFormula("BrtShrFmla anchor outside its range"));
                },
                GroupKind::Array | GroupKind::Shared => {},
            }
            group.formula.check_expression()?;
            return Ok(GroupRole::Definition(self.position, group));
        }
        if let Some(target) = self.target {
            let member = groups.iter().rev().find(|(anchor, group)| {
                *anchor == target && range(group).contains(self.position.0, self.position.1)
            });
            return member
                .map(|(_, group)| GroupRole::Member(group.clone()))
                .ok_or(Error::InvalidFormula(
                    "PtgExp cell has no array/shared formula definition",
                ));
        }
        self.expression?;
        Ok(GroupRole::Standalone)
    }
}
