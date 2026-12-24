//! Admit a run of DOC settings only after its native commit succeeds.
use super::{Edit, File, wrap_doc};
use crate::{BatchItem, format::doc::Settings};

impl Edit {
    /// Return the successfully staged prefix, or None to retry a failed
    /// publication with the ordinary item-by-item dispatcher.
    pub(crate) fn doc_settings(
        &mut self,
        items: &[BatchItem<'_>],
        report: &mut dyn FnMut(bool, Option<crate::path::Path<'static>>),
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
        if items.first()?.doc_style_assignment().is_some() {
            let (commit, count) = doc.style_group(items, &limits, report)?;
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
            report(changed, None);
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
