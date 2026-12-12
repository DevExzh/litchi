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
    Definition(GroupFrame<'a>),
    Member(T),
    Standalone,
}

/// Only the placement information survives the inflater chunk boundary.
pub(crate) struct FormulaSite {
    position: (u32, u32),
    target: Option<(u32, u32)>,
    empty: bool,
}

impl FormulaSite {
    pub(crate) fn new(position: (u32, u32), formula: &FormulaStreams<'_>) -> Result<Self> {
        Ok(Self {
            position,
            target: formula.exp_cell()?,
            empty: formula.is_empty(),
        })
    }

    pub(crate) fn follow<'a, T: Clone>(
        self,
        next: DataRecord,
        data: &'a [u8],
        limits: Limits,
        groups: &[T],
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
            if group.range.top_left() != self.position {
                return Err(Error::InvalidFormula(match kind {
                    GroupKind::Array => "BrtArrFmla range is not anchored",
                    GroupKind::Shared => "BrtShrFmla range is not anchored",
                }));
            }
            require_expression(group.formula.is_empty())?;
            return Ok(GroupRole::Definition(group));
        }
        if let Some(target) = self.target {
            let member = groups.iter().rev().find(|group| {
                let span = range(group);
                span.top_left() == target && span.contains(self.position.0, self.position.1)
            });
            return member
                .cloned()
                .map(GroupRole::Member)
                .ok_or(Error::InvalidFormula(
                    "PtgExp cell has no array/shared formula definition",
                ));
        }
        require_expression(self.empty)?;
        Ok(GroupRole::Standalone)
    }
}

fn require_expression(empty: bool) -> Result<()> {
    if empty {
        return Err(Error::InvalidFormula(
            "formula leaves values on the evaluation stack",
        ));
    }
    Ok(())
}
