//! Staging row and column layout changes against a workbook snapshot.

use super::default_width::first_values;
use crate::cell_values::{
    Edit, MAX_STAGED_CHANGES, Selector, SourceProtectionPolicy, layout, tabs,
};
use crate::{Error, Result};
use litchi_core::edit::RefusalKind;

impl Edit {
    /// Sets one row's height in twips (1/20 point) and marks it custom.
    ///
    /// The row need not hold cells: a missing `Row` record is created. Row
    /// layout composes with cell edits of the same worksheet but not with an
    /// axis shift.
    ///
    /// ```
    /// use litchi_core::Position;
    /// use litchi_xls::cell_values::{Selector};
    /// # let bytes = litchi_xls::Package::new()?.to_bytes()?;
    /// let source = litchi_xls::Package::from_bytes(&bytes)?;
    /// let mut edit = source.edit()?;
    /// edit.set_row_height(Selector::Position(Position::new(0)), 4, 600)?;
    /// edit.set_row_hidden(Selector::Position(Position::new(0)), 5, true)?;
    /// let committed = edit.commit()?;
    /// assert!(committed.diagnostics().changed());
    /// # Ok::<(), Box<dyn std::error::Error>>(())
    /// ```
    ///
    /// # Errors
    ///
    /// Returns a typed range, selector, axis-overlap, or bound refusal
    /// without staging.
    pub(crate) fn set_row_height(
        &mut self,
        selector: Selector<'_>,
        row: u16,
        twips: u16,
    ) -> Result<()> {
        self.set_row_layout(selector, row, Some(twips), None, None, None)
            .map(|_| ())
    }

    pub(crate) fn reset_row_height(&mut self, selector: Selector<'_>, row: u16) -> Result<bool> {
        let sheet = self.require_layout_sheet(selector, "row layout")?;
        let mut height = layout::FALLBACK_ROW_HEIGHT;
        for record in
            litchi_biff::Records::new(self.sheet_stream(sheet)?, litchi_biff::Limits::default())?
        {
            let record = record?;
            match record.kind().get() {
                layout::DEFAULT_ROW_HEIGHT => {
                    let value = litchi_core::binary::read_u16_le_at(record.payload(), 2)?;
                    if value >= layout::MIN_VISIBLE_ROW_TWIPS {
                        height = value;
                    }
                    break;
                },
                layout::ROW | layout::EOF => break,
                _ => {},
            }
        }
        let mut changed = false;
        self.stage_row_layout(selector, row, |state| {
            if state.present && state.custom {
                state.height = height;
                state.custom = false;
                changed = true;
            }
        })?;
        Ok(changed)
    }

    /// Hides or shows one row, keeping its height.
    ///
    /// # Errors
    ///
    /// Returns a typed selector, axis-overlap, or bound refusal without
    /// staging.
    pub(crate) fn set_row_hidden(
        &mut self,
        selector: Selector<'_>,
        row: u16,
        hidden: bool,
    ) -> Result<()> {
        self.set_row_layout(selector, row, None, Some(hidden), None, None)
            .map(|_| ())
    }

    /// Sets one column's width in 1/256 of a character and marks it user-set.
    /// A `ColInfo` range covering other columns is split around it.
    ///
    /// # Errors
    ///
    /// Returns a typed range, selector, record-layout, axis-overlap, or bound
    /// refusal without staging.
    pub(crate) fn set_column_width(
        &mut self,
        selector: Selector<'_>,
        column: u8,
        width: u16,
    ) -> Result<()> {
        if width > layout::MAX_COLUMN_WIDTH {
            return Err(Error::InvalidData(
                "column width must be at most 255 characters".into(),
            ));
        }
        self.stage_column_layout(selector, column, |state| {
            if state.present && state.width == width {
                return;
            }
            state.present = true;
            if state.width != width {
                state.best_fit = false;
            }
            state.width = width;
            state.user_set = true;
        })
    }

    pub(super) fn require_editable_outline(&self) -> Result<()> {
        if self.source.inner.source_policy.protection != SourceProtectionPolicy::Unprotected {
            return Err(Error::refused(
                RefusalKind::Protected,
                "edit worksheet layout",
                "outlines and automatic widths require an unprotected workbook",
            ));
        }
        Ok(())
    }

    pub(crate) fn ensure_row(&mut self, selector: Selector<'_>, row: u16) -> Result<()> {
        self.stage_row_layout(selector, row, |state| state.present = true)
    }

    pub(crate) fn ensure_column(&mut self, selector: Selector<'_>, column: u8) -> Result<()> {
        let width = self.default_column_width(selector)?;
        self.stage_column_layout(selector, column, |state| {
            if !state.present {
                state.present = true;
                state.width = width;
            }
        })
    }

    pub(crate) fn set_column_best_fit(
        &mut self,
        selector: Selector<'_>,
        column: u8,
        best_fit: bool,
    ) -> Result<()> {
        self.require_editable_outline()?;
        let width = self.default_column_width(selector)?;
        self.stage_column_layout(selector, column, |state| {
            if !state.present && best_fit {
                state.width = width;
                state.present = true;
            }
            state.best_fit = best_fit;
        })
    }

    /// Hides or shows one column, keeping its width.
    ///
    /// # Errors
    ///
    /// Returns a typed selector, record-layout, axis-overlap, or bound
    /// refusal without staging.
    pub(crate) fn set_column_hidden(
        &mut self,
        selector: Selector<'_>,
        column: u8,
        hidden: bool,
    ) -> Result<()> {
        let default_width = self.default_column_width(selector)?;
        self.stage_column_layout(selector, column, |state| {
            if state.present || hidden {
                if !state.present {
                    state.width = default_width;
                }
                state.present = true;
                state.hidden = hidden;
            }
        })
    }

    pub(crate) fn set_row_outline(
        &mut self,
        selector: Selector<'_>,
        row: u16,
        level: Option<u8>,
        collapsed: Option<bool>,
    ) -> Result<()> {
        self.set_row_layout(selector, row, None, None, level, collapsed)
            .map(|_| ())
    }

    pub(crate) fn set_row_layout(
        &mut self,
        selector: Selector<'_>,
        row: u16,
        height: Option<u16>,
        hidden: Option<bool>,
        level: Option<u8>,
        collapsed: Option<bool>,
    ) -> Result<bool> {
        if level.is_some() || collapsed.is_some() {
            layout::Outline::validate(level)?;
            self.require_editable_outline()?;
        }
        if height.is_some_and(|twips| !(2..=layout::MAX_ROW_TWIPS).contains(&twips)) {
            return Err(Error::InvalidData(
                "row height must be 2 through 8,180 twips (409 pt)".into(),
            ));
        }
        if hidden == Some(false) && height.is_some_and(|n| n < layout::MIN_VISIBLE_ROW_TWIPS) {
            return Err(Error::refused(
                RefusalKind::UnsupportedProperty,
                "height",
                "Excel hides rows shorter than 0.7 points",
            ));
        }
        let mut changed = false;
        self.stage_row_layout(selector, row, |state| {
            let before = *state;
            state.outline.update(level, collapsed);
            if let Some(twips) = height.filter(|&n| !state.present || state.height != n) {
                state.height = twips;
                state.custom = true;
            }
            if hidden == Some(false) && state.height < layout::MIN_VISIBLE_ROW_TWIPS {
                state.height = layout::FALLBACK_ROW_HEIGHT;
            }
            state.hidden = hidden.unwrap_or(state.hidden);
            state.present |= height.is_some() || *state != before;
            changed = *state != before;
        })?;
        Ok(changed)
    }

    pub(crate) fn set_column_outline(
        &mut self,
        selector: Selector<'_>,
        column: u8,
        level: Option<u8>,
        collapsed: Option<bool>,
    ) -> Result<()> {
        layout::Outline::validate(level)?;
        self.require_editable_outline()?;
        let width = self.default_column_width(selector)?;
        self.stage_column_layout(selector, column, |state| {
            state.outline.update(level, collapsed);
            if !state.present && state.outline != layout::Outline::default() {
                state.width = width;
                state.present = true;
            }
        })
    }

    /// The source substream of one editable worksheet.
    pub(in crate::cell_values) fn sheet_stream(&self, sheet: usize) -> Result<&[u8]> {
        let workbook_index = self.source.inner.sheets[sheet].workbook_index;
        let catalog = tabs::catalog(&self.source.inner.workbook_stream)?;
        let tab = catalog.get(workbook_index).ok_or(Error::PatchConflict {
            operation: "edit cells",
            reason: "worksheet tab position is stale",
        })?;
        self.source
            .inner
            .workbook_stream
            .get(tab.start..tab.end)
            .ok_or_else(|| Error::InvalidData("worksheet substream is outside Workbook".into()))
    }

    /// The width a column without `ColInfo` has, for a newly covered column.
    fn default_column_width(&self, selector: Selector<'_>) -> Result<u16> {
        const DEF_COL_WIDTH: u16 = 0x0055;
        const FONT: u16 = 0x0031;
        let sheet = self.require_sheet(selector, "column layout")?;
        // The standard width follows the cell table.
        let kinds = [DEF_COL_WIDTH, layout::STANDARD_WIDTH];
        let [characters, standard] = first_values(self.sheet_stream(sheet)?, kinds)?;
        let [font, _] = first_values(&self.source.inner.workbook_stream, [FONT, FONT])?;
        Ok(layout::default_column_width(
            characters.unwrap_or(8),
            standard,
            font.unwrap_or(200),
        ))
    }

    fn require_layout_sheet(&self, selector: Selector<'_>, context: &str) -> Result<usize> {
        self.require_no_tab_change()?;
        let sheet = self.require_sheet(selector, context)?;
        if self.structural_index.axis(sheet).is_some() {
            return Err(Error::refused(
                RefusalKind::UnsupportedOperation,
                "edit cells",
                "a row or column layout change cannot follow an axis shift of its worksheet",
            ));
        }
        Ok(sheet)
    }

    pub(super) fn stage_row_layout(
        &mut self,
        selector: Selector<'_>,
        row: u16,
        update: impl FnOnce(&mut layout::RowState),
    ) -> Result<()> {
        let sheet = self.require_layout_sheet(selector, "row layout")?;
        // Ascending row runs append directly. A further property of
        // the same row usually updates the most recent transition.
        let existing = if self.max_layout_row < Some((sheet, row)) {
            None
        } else {
            self.layout_changes.iter().rposition(|change| {
                matches!(change, layout::LayoutChange::Row { sheet: owner, row: target, .. } if *owner == sheet && *target == row)
            })
        };
        match existing {
            Some(index) => {
                if let layout::LayoutChange::Row { after, .. } = &mut self.layout_changes[index] {
                    update(after);
                }
                Ok(())
            },
            None => {
                // The source is immutable. A run of newly inserted rows
                // shares one absent range and the same inherited height.
                let before = match self.empty_layout_rows {
                    Some((owner, first, last, state))
                        if owner == sheet && (first..=last).contains(&row) =>
                    {
                        state
                    },
                    _ => {
                        let (state, _, last) = layout::find_row(self.sheet_stream(sheet)?, 0, row)?;
                        if !state.present {
                            self.empty_layout_rows = Some((sheet, row, last, state));
                        }
                        state
                    },
                };
                let mut after = before;
                update(&mut after);
                self.push_layout(layout::LayoutChange::Row {
                    sheet,
                    row,
                    before,
                    after,
                })
            },
        }
    }

    pub(super) fn stage_column_layout(
        &mut self,
        selector: Selector<'_>,
        column: u8,
        update: impl FnOnce(&mut layout::ColumnState),
    ) -> Result<()> {
        let sheet = self.require_layout_sheet(selector, "column layout")?;
        let existing = self.layout_changes.iter().position(|change| {
            matches!(change, layout::LayoutChange::Column { sheet: owner, column: target, .. } if *owner == sheet && *target == column)
        });
        match existing {
            Some(index) => {
                if let layout::LayoutChange::Column { after, .. } = &mut self.layout_changes[index]
                {
                    update(after);
                }
                Ok(())
            },
            None => {
                let before = layout::column_state(self.sheet_stream(sheet)?, column)?;
                let mut after = before;
                update(&mut after);
                self.push_layout(layout::LayoutChange::Column {
                    sheet,
                    column,
                    before,
                    after,
                })
            },
        }
    }

    fn push_layout(&mut self, change: layout::LayoutChange) -> Result<()> {
        let observed = self
            .changes
            .len()
            .saturating_add(self.structural_changes.len())
            .saturating_add(self.resource_changes.len())
            .saturating_add(self.layout_changes.len());
        if observed >= MAX_STAGED_CHANGES {
            return Err(Error::Limit {
                kind: crate::LimitKind::Operations,
                observed: observed.saturating_add(1) as u64,
                maximum: MAX_STAGED_CHANGES as u64,
            });
        }
        self.layout_changes
            .try_reserve(1)
            .map_err(|_error| Error::Allocation("staging XLS layout changes"))?;
        if let layout::LayoutChange::Row { sheet, row, .. } = &change {
            self.max_layout_row = self.max_layout_row.max(Some((*sheet, *row)));
        }
        self.layout_changes.push(change);
        Ok(())
    }
}
