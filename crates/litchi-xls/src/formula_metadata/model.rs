//! Semantic values for the BIFF8 `Formula` record metadata.

use std::sync::Arc;

use super::array::Owner as ArrayOwner;
use super::shared::{Cell, Owner};
use crate::{CompatibilityProfile, Error, Result};

/// Validated source-bound `RgbExtra` attached to one cell Formula.
///
/// The owner remains private so callers cannot manufacture an unchecked
/// suffix. The original cell and token stream are part of the identity because
/// `PtgExtraMem` contains coordinate-sensitive ranges.
#[derive(Debug, Clone, PartialEq, Eq)]
pub(crate) struct Ancillary {
    original_cell: (u16, u16),
    token_len: usize,
    source: Vec<u8>,
}

impl Ancillary {
    pub(crate) fn new(
        original_cell: (u16, u16),
        original_tokens: &[u8],
        bytes: &[u8],
    ) -> Result<Self> {
        let length = original_tokens
            .len()
            .checked_add(bytes.len())
            .ok_or(Error::Allocation("retaining Formula RgbExtra"))?;
        let mut source = Vec::new();
        source
            .try_reserve_exact(length)
            .map_err(|_error| Error::Allocation("retaining Formula RgbExtra"))?;
        source.extend_from_slice(original_tokens);
        source.extend_from_slice(bytes);
        Ok(Self {
            original_cell,
            token_len: original_tokens.len(),
            source,
        })
    }

    pub(crate) const fn original_cell(&self) -> (u16, u16) {
        self.original_cell
    }

    pub(crate) fn original_tokens(&self) -> &[u8] {
        &self.source[..self.token_len]
    }

    pub(crate) fn bytes(&self) -> &[u8] {
        &self.source[self.token_len..]
    }
}

/// A bounded, inert producer defect preserved while opening a workbook.
///
/// Defects never authorize formula evaluation or canonical writing. They are
/// reported only under the explicit compatibility profile that preserves
/// them; the strict profile ignores a stale `fShrFmla` flag and records
/// [`crate::WorksheetDefect::SharedFormulaFlag`] instead.
#[derive(Debug, Clone, Copy, PartialEq, Eq, Hash)]
#[non_exhaustive]
pub enum Defect {
    /// `[MS-XLS]` 2.4.127 requires `fShrFmla` Formula token streams to begin
    /// with `PtgExp`, but the source record contains another token sequence.
    SharedFlagWithoutPtgExp {
        /// Checked BIFF8 cell containing the nonconforming Formula record.
        cell: Cell,
        /// Explicit profile selected before this record was parsed.
        compatibility_profile: CompatibilityProfile,
    },
}

impl Defect {
    /// Checked BIFF8 location of the source Formula record.
    #[must_use]
    pub const fn cell(self) -> Cell {
        match self {
            Self::SharedFlagWithoutPtgExp { cell, .. } => cell,
        }
    }

    /// Explicit compatibility profile that authorized preservation.
    #[must_use]
    pub const fn compatibility_profile(self) -> CompatibilityProfile {
        match self {
            Self::SharedFlagWithoutPtgExp {
                compatibility_profile,
                ..
            } => compatibility_profile,
        }
    }

    #[must_use]
    pub const fn row(self) -> u16 {
        self.cell().row()
    }

    #[must_use]
    pub const fn column(self) -> u8 {
        self.cell().col()
    }
}

/// Calculation and preservation metadata surrounding one BIFF8 cell formula.
///
/// The flags are inert: this type never evaluates a formula, starts a
/// recalculation engine, or interprets the application-specific `chn` cache.
#[derive(Debug, Clone, Default, PartialEq, Eq)]
pub struct Metadata {
    always_calculate: bool,
    pub(crate) pending_result: bool,
    fill_alignment: bool,
    shared_formula: bool,
    clear_errors: bool,
    calculation_cache: u32,
    shared_owner: Option<Arc<Owner>>,
    array_owner: Option<Arc<ArrayOwner>>,
    ancillary: Option<Arc<Ancillary>>,
}

impl Metadata {
    /// Construct metadata with all flags cleared and an empty application
    /// cache.
    #[must_use]
    pub const fn new() -> Self {
        Self {
            always_calculate: false,
            pending_result: false,
            fill_alignment: false,
            shared_formula: false,
            clear_errors: false,
            calculation_cache: 0,
            shared_owner: None,
            array_owner: None,
            ancillary: None,
        }
    }

    /// Set whether the formula requests calculation during the next
    /// recalculation.
    #[must_use]
    pub const fn with_always_calculate(mut self, value: bool) -> Self {
        self.always_calculate = value;
        self
    }

    /// Set whether the cell has fill or center-across-selection alignment.
    #[must_use]
    pub const fn with_fill_alignment(mut self, value: bool) -> Self {
        self.fill_alignment = value;
        self
    }

    /// Set whether the formula is represented by a following `ShrFmla`
    /// record.
    ///
    /// This low-level flag is preserved by the reader. For authoring, prefer
    /// [`Self::with_shared`], which binds the bit to a checked `ShrFmla`
    /// owner.
    #[must_use]
    pub const fn with_shared_formula(mut self, value: bool) -> Self {
        self.shared_formula = value;
        self
    }

    /// Bind the Formula metadata to a checked shared-formula owner.
    #[must_use]
    pub fn with_shared(mut self, owner: Owner) -> Self {
        self.shared_formula = true;
        self.shared_owner = Some(Arc::new(owner));
        self.array_owner = None;
        self
    }

    /// Bind this Formula record to one checked, inert BIFF8 array-formula
    /// owner. This clears shared-formula ownership because the wire formats
    /// are mutually exclusive.
    pub(crate) fn with_array(mut self, owner: ArrayOwner) -> Self {
        self.shared_formula = false;
        self.shared_owner = None;
        self.array_owner = Some(Arc::new(owner));
        self
    }

    pub(crate) fn attach_array(&mut self, owner: Arc<ArrayOwner>) {
        self.shared_formula = false;
        self.shared_owner = None;
        self.array_owner = Some(owner);
    }

    pub(crate) fn with_ancillary(mut self, ancillary: Ancillary) -> Self {
        self.ancillary = Some(Arc::new(ancillary));
        self
    }

    /// Set whether formula error checking is disabled for this cell.
    #[must_use]
    pub const fn with_clear_errors(mut self, value: bool) -> Self {
        self.clear_errors = value;
        self
    }

    /// Set the opaque application-specific calculation cache.
    #[must_use]
    pub const fn with_calculation_cache(mut self, value: u32) -> Self {
        self.calculation_cache = value;
        self
    }

    #[must_use]
    pub const fn always_calculate(&self) -> bool {
        self.always_calculate
    }

    #[must_use]
    pub const fn fill_alignment(&self) -> bool {
        self.fill_alignment
    }

    #[must_use]
    pub const fn shared_formula(&self) -> bool {
        self.shared_formula
    }

    #[must_use]
    pub const fn clear_errors(&self) -> bool {
        self.clear_errors
    }

    #[must_use]
    pub const fn calculation_cache(&self) -> u32 {
        self.calculation_cache
    }

    /// The checked owner used to emit the following `ShrFmla`, if any.
    #[must_use]
    pub fn shared_owner(&self) -> Option<&Owner> {
        self.shared_owner.as_deref()
    }

    /// The checked owner of the following `Array` record, if this Formula is
    /// an array-formula participant.
    #[must_use]
    pub fn array_owner(&self) -> Option<&ArrayOwner> {
        self.array_owner.as_deref()
    }

    /// Exact validated `RgbExtra` bytes retained from the source Formula.
    ///
    /// The bytes are read-only. A writer also checks the source cell and token
    /// identity held by the private owner before it can emit this suffix.
    #[must_use]
    pub fn ancillary_bytes(&self) -> Option<&[u8]> {
        self.ancillary.as_deref().map(Ancillary::bytes)
    }

    pub(crate) fn ancillary(&self) -> Option<&Ancillary> {
        self.ancillary.as_deref()
    }

    pub(crate) const fn from_wire(flags: u16, calculation_cache: u32) -> Self {
        Self {
            always_calculate: flags & 0x0001 != 0,
            pending_result: false,
            fill_alignment: flags & 0x0004 != 0,
            shared_formula: flags & 0x0008 != 0,
            clear_errors: flags & 0x0020 != 0,
            calculation_cache,
            shared_owner: None,
            array_owner: None,
            ancillary: None,
        }
    }

    pub(crate) const fn wire_flags(&self) -> u16 {
        (if self.always_calculate { 1 } else { 0 })
            | ((if self.fill_alignment { 1 } else { 0 }) << 2)
            | ((if self.shared_formula { 1 } else { 0 }) << 3)
            | ((if self.clear_errors { 1 } else { 0 }) << 5)
    }
}
