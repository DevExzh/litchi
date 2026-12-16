//! Consecutive metadata commands need just the first and last snapshots.
//! Each write still uses its own native property editor and reports whether
//! it changed the immediately preceding state.

use super::{Edit, Error, File, Leaf, LimitKind, Result, RunState, Step};
use crate::format::signature::Signature;
use crate::{Props, TargetArg};

impl Edit {
    pub(super) fn metadata_run(
        &mut self,
        target: &TargetArg<'_>,
        props: &Props<'_>,
        index: usize,
    ) -> Result<Option<bool>> {
        let eligible = match &self.current {
            #[cfg(feature = "docx")]
            File::Docx(doc) => doc.signature() == Signature::Unsigned,
            #[cfg(feature = "xlsx")]
            File::Xlsx(book) => book.signature() == Signature::Unsigned,
            #[allow(unreachable_patterns)]
            _ => false,
        };
        if !eligible || !crate::format::metadata::is_target(target) || props.is_empty() {
            if matches!(self.pending, RunState::OoxmlMetadata(..)) {
                self.flush_pending()?;
            }
            return Ok(None);
        }
        if !matches!(self.pending, RunState::OoxmlMetadata(..)) {
            self.flush_pending()?;
        }
        if self.operations >= self.limits.max_operations() {
            return Err(Error::Limit {
                kind: LimitKind::Operations,
                observed: self.operations.saturating_add(1),
                maximum: self.limits.max_operations(),
            }
            .into());
        }
        let budget = self
            .limits
            .max_snapshot_bytes()
            .saturating_sub(self.snapshot_bytes);
        let limits = self.limits.with_snapshot_budget(budget);
        // The first DOCX command admitted and retained the unmodified
        // main-story patch. Later property writes keep exactly that story,
        // so use the same property writer without opening another editor.
        #[cfg(feature = "docx")]
        if let RunState::OoxmlMetadata(_, step) = &mut self.pending
            && let File::Docx(doc) = &step.after
        {
            let after = File::Docx(doc.set_file_with_limits(target, props.clone(), &limits)?);
            let changed = super::docx_metadata_changed(&step.after, &after)?;
            step.after = after;
            self.operations += 1;
            return Ok(Some(changed));
        }
        let current = match &self.pending {
            RunState::OoxmlMetadata(_, step) => &step.after,
            _ => &self.current,
        };
        let (next, ()) = match current {
            #[cfg(feature = "docx")]
            File::Docx(doc) => super::wrap(
                doc,
                doc.set_command_with_limits(target, props, &limits)?,
                (),
            ),
            #[cfg(feature = "xlsx")]
            File::Xlsx(book) => super::wrap_xlsx(
                book,
                book.set_with_limits(target.clone(), props, &limits)?,
                (),
            ),
            #[allow(unreachable_patterns)]
            _ => return Ok(None),
        }?;
        let changed = super::changed(std::slice::from_ref(&next))?;
        if let RunState::OoxmlMetadata(_, step) = &mut self.pending {
            step.extend_metadata(next, budget)?;
        } else {
            self.begin(RunState::OoxmlMetadata(index, Box::new(next)));
        }
        self.operations += 1;
        Ok(Some(changed))
    }
}

impl Step {
    fn extend_metadata(&mut self, next: Self, budget: usize) -> Result<()> {
        let bytes = self.snapshot_bytes.max(next.snapshot_bytes);
        let bytes = match (&mut self.leaf, next.leaf) {
            // Metadata changes no story bytes. Retain the original
            // main-part identity patch along with the new file endpoint.
            #[cfg(feature = "docx")]
            (Leaf::Docx(_), Leaf::Docx(_)) => bytes,
            // Both metadata steps carry an empty workbook patch. Charge
            // both retained endpoints even if the middle one was smaller.
            #[cfg(feature = "xlsx")]
            (Leaf::Xlsx(first), Leaf::Xlsx(last)) => {
                let bytes = bytes.max(
                    first
                        .source
                        .retained_bytes()
                        .saturating_add(last.target.retained_bytes()),
                );
                first.target = last.target;
                bytes
            },
            #[allow(unreachable_patterns)]
            _ => return Err(Error::PatchConflict.into()),
        };
        if bytes > budget {
            return Err(Error::Limit {
                kind: LimitKind::SnapshotBytes,
                observed: bytes,
                maximum: budget,
            }
            .into());
        }
        self.after = next.after;
        self.snapshot_bytes = bytes;
        self.leaf_operations = self.leaf_operations.saturating_add(next.leaf_operations);
        Ok(())
    }
}
