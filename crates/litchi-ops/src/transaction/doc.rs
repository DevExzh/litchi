//! Admit a run of DOC settings only after its native commit succeeds.
use super::{Edit, File, wrap_doc};
use crate::{BatchItem, batch::DocSkip as Skip, format::doc::Settings};

/// Whether an item changed the document, the path of a new element and the
/// refusals of the properties that were skipped.
pub(crate) type Report<'a> =
    dyn FnMut(bool, Option<crate::path::Path<'static>>, Vec<crate::Error>) + 'a;

impl Edit {
    /// Fold the ordinary saves into one charge for the patches at the ends.
    /// The first group and structural edits can require a complete retry. For
    /// later paragraph replacements each command already has its own rollback
    /// point. Keep the accepted prefix instead of pinning a second parsed DOC
    /// and its patches for the duration of the group.
    pub(crate) fn doc_history(
        &mut self,
        count: usize,
        replacements: bool,
        mut run: impl FnMut(&mut Self, usize) -> crate::Result<()>,
    ) -> crate::Result<usize> {
        let resume = replacements && self.steps.count != 0;
        let mut apply = |edit: &mut Self| {
            let committed = edit.steps.count;
            let start = edit.snapshot_bytes;
            let mut first = None;
            let mut done = 0;
            while done < count {
                if let Err(error) = run(edit, done) {
                    if resume && error.code() == crate::Code::LimitExceeded {
                        break;
                    }
                    return Err(error);
                }
                if edit.steps.count > committed {
                    first.get_or_insert(edit.snapshot_bytes - start);
                }
                done += 1;
            }
            // Steps::append has already dropped every intermediate save.
            if let Some(first) = first
                && edit.steps.count > committed + 1
                && let Some(last) = &edit.steps.last
            {
                edit.snapshot_bytes = start
                    .saturating_add(first)
                    .saturating_add(last.snapshot_bytes);
                edit.steps.count = committed + 1;
            }
            Ok(done)
        };
        if resume {
            if let Some(step) = &mut self.steps.last
                && let File::Doc(source) = &step.before
                && source.signature() == crate::format::signature::Signature::Unsigned
            {
                step.leaf = super::Leaf::DocEndpoints;
            }
            apply(self)
        } else {
            self.isolated(apply).map(|(done, _)| done)
        }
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

#[cfg(test)]
#[test]
fn later_text_groups_keep_the_file_endpoints_without_the_intermediate_patches() {
    use crate::Props;

    let source = crate::create(litchi_core::FileFormat::Doc).unwrap();
    let batch = source
        .edit(|edit| {
            edit.set("/body/p[1]", Props::from_wire([("text", "first")]))?;
            edit.flush_pending()?;
            edit.doc_history(3, true, |edit, index| {
                edit.isolated(|edit| {
                    edit.set(
                        "/body/p[1]",
                        Props::from_wire([("text", ["short", "longer", "last"][index])]),
                    )?;
                    Ok(())
                })?;
                Ok(())
            })?;
            assert!(!matches!(
                edit.steps.last.as_ref().map(|step| &step.leaf),
                Some(super::Leaf::Ends(_))
            ));
            assert!(edit.steps.changed()?);
            Ok(())
        })
        .unwrap();
    assert_eq!(batch.diagnostics().commits(), 2);
    assert_eq!(batch.file().text().unwrap().trim(), "last");
    let undo = batch.patch().inverse().apply(batch.file()).unwrap();
    assert!(undo.to_bytes().unwrap() == source.to_bytes().unwrap());
}
