//! The values a merge assignment accepts in the Excel workbook formats.

use std::collections::HashSet;

use litchi_core::FileFormat;
use litchi_sheet::Rect;

use super::merge::{MergeWord, merge_word};
use crate::error::{Code, Error, Result};
use crate::transaction::{Error as TransactionError, LimitKind, SemanticLimits};
use crate::value::Scalar;

/// The staged bytes one merged range is charged with.
pub(crate) const ENTRY_OVERHEAD: usize = 64;

/// What a `merge` value asks for.
#[derive(Debug)]
pub(crate) enum MergeMode {
    Enable,
    Disable,
    Sweep,
    Explicit(Vec<Rect>),
}

impl MergeMode {
    pub(crate) fn adds(&self) -> bool {
        matches!(self, Self::Enable | Self::Explicit(_))
    }

    /// The meaning of a coerced `merge` value; a null value unmerges.
    pub(crate) fn of(
        value: Option<Scalar<'_>>,
        format: FileFormat,
        limits: &SemanticLimits,
    ) -> Result<Self> {
        match value {
            None | Some(Scalar::Bool(false)) => Ok(Self::Disable),
            Some(Scalar::Bool(true)) => Ok(Self::Enable),
            Some(Scalar::Text(text)) => Self::parse(text, format, limits),
            _ => Err(invalid(
                format,
                "the merge property must be boolean or a bounded range operation",
            )),
        }
    }

    fn parse(text: &str, format: FileFormat, limits: &SemanticLimits) -> Result<Self> {
        // Bound ingress work even if a long list deduplicates to one rectangle.
        // Check before trimming so whitespace cannot evade the same byte bound.
        let staged = |observed| {
            admit(
                format,
                LimitKind::StagedBytes,
                observed,
                limits.max_staged_bytes(),
            )
        };
        staged(text.len())?;
        match merge_word(text) {
            Some(MergeWord::Merge) => return Ok(Self::Enable),
            Some(MergeWord::Unmerge) => return Ok(Self::Disable),
            Some(MergeWord::Sweep) => return Ok(Self::Sweep),
            None => {},
        }
        let mut ranges = Vec::new();
        let mut seen = HashSet::new();
        for item in text.split(',') {
            let item = item.trim();
            if item.is_empty() {
                return Err(invalid(
                    format,
                    "the merge range list contains an empty item",
                ));
            }
            let range =
                Rect::from_a1(item).map_err(|_| invalid(format, "the merge range is invalid"))?;
            if !seen.insert(range) {
                continue;
            }
            let count = ranges.len() + 1;
            let maximum = limits.max_expanded_targets();
            admit(format, LimitKind::ExpandedTargets, count, maximum)?;
            staged(count.saturating_mul(ENTRY_OVERHEAD))?;
            ranges.push(range);
        }
        Ok(Self::Explicit(ranges))
    }
}

fn admit(format: FileFormat, kind: LimitKind, observed: usize, maximum: usize) -> Result<()> {
    if observed <= maximum {
        return Ok(());
    }
    Err(Error::from(TransactionError::Limit {
        kind,
        observed,
        maximum,
    })
    .with_format(format))
}

/// A refused `merge` value.
pub(crate) fn invalid(format: FileFormat, message: &'static str) -> Error {
    Error::new(Code::InvalidValue, message)
        .with_format(format)
        .with_property_wire("merge")
}

pub(crate) const RANGE_MISMATCH: &str = "a range merge value must match its range target";
pub(crate) const SINGLE_CELL: &str = "a merged range must contain at least two cells";
