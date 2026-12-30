//! Replay worksheet-owned resources from the immutable patch endpoints.

use super::{Change, Error, OpcPackage, Patch, Result, Workbook, codec::same_part};
use litchi_opc::BrokenTarget;

impl Patch {
    pub(super) fn replay_sheet_parts(
        &self,
        source: &Workbook,
        next: &mut OpcPackage,
    ) -> Result<()> {
        let Some(names) = &self.sheet_parts else {
            return Ok(());
        };
        if self
            .changes
            .iter()
            .any(|change| matches!(change, Change::Remove { .. }))
        {
            // Another branch may have attached a second owner to one of the
            // descendants or released a previously shared part.
            let current = &source.inner.package;
            let previous = current.reachable_parts(BrokenTarget::Skip)?;
            let (_, removed) = next.remove_detached_parts(previous, BrokenTarget::Report)?;
            if removed.as_slice() != names.as_ref() {
                return Err(Error::PatchConflict {
                    part: source.inner.workbook_uri.to_string(),
                });
            }
            for name in names {
                if !same_part(
                    current.get_part(name)?,
                    self.source()?.inner.package.get_part(name)?,
                ) {
                    return Err(Error::PatchConflict {
                        part: name.to_string(),
                    });
                }
            }
        } else {
            for name in names {
                next.try_add_part(self.target()?.inner.package.get_part(name)?.clone_part())?;
            }
        }
        Ok(())
    }
}
