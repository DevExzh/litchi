//! Keep rule edits and the cell assignments in their reversible package edit.
use super::{CoreResult, Edit};
use crate::advanced::sheet_features::maps;
use std::borrow::Cow;

impl Edit {
    pub(super) fn maps_allowed(&self) -> bool {
        *self.map_names.get_or_init(|| {
            maps::map_namespaces(
                self.before.package.content_xml(),
                self.before.package.styles_xml(),
            )
        })
    }

    pub(super) fn rule_source(
        &self,
        sheet: &str,
        insertions: Option<maps::Insert>,
    ) -> CoreResult<Cow<'_, [u8]>> {
        if !self.package.content_xml().contains(":map") || !self.maps_allowed() {
            return Ok(Cow::Borrowed(&self.candidate));
        }
        maps::source(
            &self.package,
            &self.candidate,
            sheet,
            self.before.limits.package_bytes,
            insertions,
        )
    }

    /// Append consecutive conditional formats that share one differential
    /// style and return the position of the first one.
    ///
    /// # Errors
    /// Returns an error for missing sheets, empty lists or invalid rules.
    pub fn add_sheet_formats(
        &mut self,
        sheet: &str,
        formats: &[crate::model::conditional_format::Format],
        style: &crate::advanced::sheet_features::FormatStyle,
    ) -> super::FamilyResult<usize> {
        let (bytes, position) = crate::advanced::sheet_features::add_format(
            &self.rule_source(sheet, None)?,
            sheet,
            formats,
            style,
            self.maps_allowed(),
            self.before.limits.package_bytes,
        )?;
        let step = self.steps.len();
        self.stage_feature("conditional-format.add", sheet, bytes)?;
        self.added_rules.push((step, position));
        Ok(position)
    }

    /// Reconcile contradictory cell maps even when a rule assignment
    /// matches the value of the Calc rule.
    ///
    /// # Errors
    /// Returns an error if the sheet or its automatic styles cannot be read.
    pub fn reconcile_sheet_maps(&mut self, sheet: &str) -> super::FamilyResult<()> {
        self.reconcile_format_maps(sheet, None)
    }

    /// Reconcile a disagreement only when it affects the selected format.
    /// An absent index checks every rule on the sheet.
    ///
    /// # Errors
    /// Returns an error if the sheet or its automatic styles cannot be read.
    pub fn reconcile_format_maps(
        &mut self,
        sheet: &str,
        index: Option<usize>,
    ) -> super::FamilyResult<()> {
        let xml = self.package.content_xml();
        if xml.contains(":map")
            && xml.contains(":conditional-format")
            && self.maps_allowed()
            && let Some(bytes) = maps::refresh(
                &self.package,
                &self.before.package,
                self.before.limits.package_bytes,
                maps::Update::Reconcile(sheet, index),
                &mut self.projection,
            )?
        {
            // A targeted repair has already projected and verified its maps.
            // Do not run a second sheet-wide projection at commit.
            let op = if index.is_some() {
                "conditional-format.set"
            } else {
                "conditional-format.edit"
            };
            self.stage_spliced(op, sheet, bytes)?;
        }
        Ok(())
    }

    pub(super) fn project_rules(&mut self) -> CoreResult<()> {
        if self.same_assignments && self.steps.len() == 1 && self.steps[0].op == "worksheet.edit" {
            return Ok(());
        }
        // Rule replacements and removals publish their own maps. Name edits
        // rewrite both predicates without changing any assignments. Deriving
        // new maps here would also fork shared flat automatic styles.
        if let [step] = self.steps.as_slice()
            && matches!(
                step.op.as_str(),
                "conditional-format.remove" | "conditional-format.set" | "definition.edit"
            )
        {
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
        if !self.maps_allowed() {
            self.projection.skipped |= self
                .steps
                .iter()
                .any(|s| s.op.starts_with("conditional-format."));
            return Ok(());
        }
        let explicit = |sheet: &str| {
            if let Some(&(_, first)) = self
                .added_rules
                .iter()
                .find(|&&(i, _)| self.steps.get(i).is_some_and(|step| step.target == sheet))
            {
                return Some(first..usize::MAX);
            }
            self.steps
                .iter()
                .any(|s| s.target == sheet && s.op.starts_with("conditional-format."))
                .then_some(0..0)
        };

        if let Some(bytes) = maps::refresh(
            &self.package,
            &self.before.package,
            self.before.limits.package_bytes,
            match self.steps.as_slice() {
                [step] if step.op == "sheet.remove" => {
                    maps::Update::Sheet(&step.target, 0..0, None)
                },
                [step]
                    if matches!(
                        step.op.as_str(),
                        "conditional-format.add" | "conditional-format.edit"
                    ) =>
                {
                    maps::Update::Sheet(&step.target, explicit(&step.target).unwrap_or(0..0), None)
                },
                _ => maps::Update::Changed(&explicit),
            },
            &mut self.projection,
        )? {
            self.stage_spliced("conditional-format.edit", "cells", bytes)?;
        }

        Ok(())
    }
}

// Value-only worksheet edits already have both semantic grids in memory.
// Changing only values preserves even a pre-existing disagreement between
// the two representations, just as an ordinary worksheet edit does. A rule
// or style edit, a changed default or a new coordinate requires projection.
pub(super) fn same_assignments(before: &[crate::Sheet], after: &[crate::Sheet]) -> bool {
    before.len() == after.len()
        && before.iter().zip(after).all(|(a, b)| {
            a.name == b.name
                && a.rows.len() == b.rows.len()
                && a.rows.iter().zip(&b.rows).all(|(a, b)| {
                    a.repeat() == b.repeat()
                        && a.default_cell_style_name == b.default_cell_style_name
                        && a.cells.len() == b.cells.len()
                        && a.cells.iter().zip(&b.cells).all(|(a, b)| {
                            a.repeat() == b.repeat()
                                && a.merge == b.merge
                                && a.style_name == b.style_name
                        })
                })
        })
}
