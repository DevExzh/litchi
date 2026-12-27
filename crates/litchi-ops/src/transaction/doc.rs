//! Admit a run of DOC settings only after its native commit succeeds.
use super::{Edit, File, wrap_doc};
use crate::{BatchItem, batch::DocSkip as Skip, format::doc::Settings};

/// Whether an item changed the document, the path of a new element and the
/// refusals of the properties that were skipped.
pub(crate) type Report<'a> =
    dyn FnMut(bool, Option<crate::path::Path<'static>>, Vec<crate::Error>) + 'a;

impl Edit {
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
        let definitions = if first.is_section_add() {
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
