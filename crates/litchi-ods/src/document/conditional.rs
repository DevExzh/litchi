//! Keep rule edits and the cell assignments in their reversible package edit.
use super::{CoreResult, Edit};
use crate::advanced::sheet_features::maps;
use std::borrow::Cow;

impl Edit {
    pub(super) fn rule_source(&self, sheet: &str, insertions: usize) -> CoreResult<Cow<'_, [u8]>> {
        maps::source(
            &self.package,
            &self.candidate,
            sheet,
            self.before.limits.package_bytes,
            insertions,
        )
    }

    /// Reconcile contradictory cell maps even when a rule assignment
    /// matches the value of the Calc rule.
    ///
    /// # Errors
    /// Returns an error if the sheet or its automatic styles cannot be read.
    pub fn reconcile_sheet_maps(&mut self, sheet: &str) -> super::FamilyResult<()> {
        let xml = self.package.content_xml();
        if xml.contains(":map")
            && xml.contains(":conditional-format")
            && let Some(bytes) = maps::refresh(
                &self.package,
                &self.before.package,
                self.before.limits.package_bytes,
                maps::Update::Reconcile(sheet),
            )?
        {
            self.stage_spliced("conditional-format.edit", sheet, bytes)?;
        }
        Ok(())
    }

    pub(super) fn project_rules(&mut self) -> CoreResult<()> {
        // Removing a sheet does not change any remaining cell assignments.
        // A rule replacement already projected before releasing named styles.
        if self.steps.last().is_some_and(|s| {
            matches!(
                s.op.as_str(),
                "sheet.remove" | "conditional-format.remove" | "conditional-format.set"
            )
        }) {
            return Ok(());
        }
        if self
            .before
            .workbook
            .get()
            .is_some_and(|w| !w.layout_index().has_rules())
            && !self
                .steps
                .iter()
                .any(|s| s.op.starts_with("conditional-format."))
        {
            return Ok(());
        }
        if let Some(bytes) = maps::refresh(
            &self.package,
            &self.before.package,
            self.before.limits.package_bytes,
            match self.steps.last() {
                Some(step)
                    if matches!(
                        step.op.as_str(),
                        "conditional-format.add" | "conditional-format.edit"
                    ) =>
                {
                    maps::Update::Sheet(&step.target)
                },
                _ => maps::Update::Changed,
            },
        )? {
            self.stage_spliced("conditional-format.edit", "cells", bytes)?;
        }
        Ok(())
    }
}
