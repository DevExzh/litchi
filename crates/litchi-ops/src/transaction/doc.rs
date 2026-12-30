//! Admit a run of DOC settings only after its native commit succeeds.
use super::{Edit, File, wrap_doc};
use crate::{BatchItem, batch::DocSkip as Skip, format::doc::Settings};

/// Whether an item changed the document, the path of a new element and the
/// refusals of the properties that were skipped.
pub(crate) type Report<'a> =
    dyn FnMut(bool, Option<crate::path::Path<'static>>, Vec<crate::Error>) + 'a;

impl Edit {
    /// Fold a run of paragraph appends into the charge for its two
    /// boundary patches. The isolated run can retry from its original
    /// compound file if the ordinary saves exhaust the history budget.
    pub(crate) fn doc_history(
        &mut self,
        run: impl FnOnce(&mut Self) -> crate::Result<()>,
    ) -> crate::Result<()> {
        let start = self.snapshot_bytes;
        self.isolated(|edit| {
            run(edit)?;
            if let Some(last) = &edit.steps.last
                && let super::Leaf::Ends(pair) = &last.leaf
                && let super::Leaf::Doc(first) = &pair.0
                && let crate::format::doc::StepPatch::Primary(first) = first.as_ref()
            {
                edit.snapshot_bytes = start
                    .saturating_add(crate::format::doc::patch_snapshot_bytes(first))
                    .saturating_add(last.snapshot_bytes);
                edit.steps.count = 1;
            }
            Ok(())
        })
        .map(|_| ())
    }

    /// Each replay setting already has its own rollback point. Fold its
    /// charge as we go, without retaining the parsed document at the start
    /// of the group. Steps keeps the original and latest endpoints for undo.
    pub(crate) fn doc_replay_formatting(
        &mut self,
        items: &[BatchItem<'_>],
        mut apply: impl FnMut(&mut Self, &BatchItem<'_>) -> crate::Result<()>,
    ) -> crate::Result<()> {
        let start = self.steps.count;
        let mut first = None;
        for item in items {
            apply(self, item)?;
            if self.steps.count == start + 1 {
                first.get_or_insert(self.snapshot_bytes);
            } else if let Some(first) = first
                && let Some(last) = &self.steps.last
            {
                self.snapshot_bytes = first.saturating_add(last.snapshot_bytes);
                self.steps.count = start + 1;
            }
        }
        Ok(())
    }

    /// Return the successfully staged prefix, or None to retry a failed
    /// publication with the ordinary item-by-item dispatcher.
    pub(crate) fn doc_settings(
        &mut self,
        items: &[BatchItem<'_>],
        skip: Option<Skip>,
        report: &mut Report<'_>,
    ) -> Option<usize> {
        let File::Doc(doc) = &self.current else {
            return None;
        };
        if doc.signature() == crate::format::signature::Signature::Signed {
            return None;
        }
        let limits = self.limits.with_snapshot_budget(
            self.limits
                .max_snapshot_bytes()
                .saturating_sub(self.snapshot_bytes),
        );
        let first = items.first()?;
        let definitions = if self.doc_replay && first.doc_comment().is_some() {
            Some(doc.comment_group(items, &limits, report)?)
        } else if first.is_section_add() {
            Some(doc.section_group(items, &limits, skip, report)?)
        } else if first.doc_style_change().is_some() {
            Some(doc.style_group(items, &limits, skip, report)?)
        } else if first.doc_list_change().is_some() {
            Some(doc.list_group(items, &limits, skip, report)?)
        } else {
            None
        };
        if let Some((commit, count)) = definitions {
            let Some(commit) = commit else {
                return Some(0);
            };
            let (step, ()) = wrap_doc(doc, commit, ()).ok()?;
            self.admit_published(step, Vec::new()).ok()?;
            self.operations += count;
            return Some(count);
        }
        let mut group = Settings::new(doc, limits);
        let mut count = 0;
        for item in items {
            let Some((index, props)) = item.doc_assignment() else {
                break;
            };
            if index.is_some_and(|i| i >= doc.parsed().sections().len())
                || props.len() > limits.max_operations()
            {
                break;
            }
            let Ok(changed) = group.stage(index, props) else {
                break;
            };
            report(changed, None, Vec::new());
            count += 1;
            if group.reopen {
                break;
            }
        }
        if count > 0 {
            let (step, ()) = wrap_doc(doc, group.commit().ok()?, ()).ok()?;
            self.admit_published(step, Vec::new()).ok()?;
            self.operations += count;
        }
        Some(count)
    }
}
