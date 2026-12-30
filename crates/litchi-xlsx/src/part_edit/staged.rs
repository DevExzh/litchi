//! Staged workbook operations and retained endpoint admission.

use super::{Error, OpcPackage, PackURI, Package, PartPatch, Result, invalid};
use crate::workbook::EditOptions;

/// A staged part-level edit of one [`Package`].
///
/// Starting one clones the package (a reference-count increment); the OPC
/// graph is copied on the first change only.
#[derive(Debug, Clone)]
pub(crate) struct Staged {
    operation: &'static str,
    source: Package,
    pub(crate) sort_keys: crate::workbook::edit::arrays::BatchKeys,
    staged: litchi_opc::patch::Staged,
    max_retained_bytes: Option<usize>,
    recount_strings: bool,
    removed_links: bool,
}

impl Staged {
    /// Start staging; refuses packages whose mutations are not allowed.
    pub(crate) fn new(package: &Package, operation: &'static str) -> Result<Self> {
        Self::new_with_options(package, operation, EditOptions::default())
    }

    /// Start staging with an explicit patch-retention ceiling.
    pub(crate) fn new_with_options(
        package: &Package,
        operation: &'static str,
        options: EditOptions,
    ) -> Result<Self> {
        package.workbook_ref().ensure_mutation_allowed(operation)?;
        Ok(Self {
            operation,
            source: package.clone(),
            sort_keys: package.workbook_ref().sort_keys.clone(),
            staged: Default::default(),
            recount_strings: false,
            removed_links: false,
            max_retained_bytes: options.max_retained_bytes_value(),
        })
    }

    pub(crate) fn source_workbook(&self) -> &crate::Workbook {
        self.source.workbook_ref()
    }

    /// The staged OPC graph.
    pub(crate) fn opc(&self) -> &OpcPackage {
        self.staged.opc(self.source.opc())
    }

    /// The staged OPC graph for a change: refuses a signed package first.
    /// The caller records every part it changes with [`Self::touch`].
    pub(crate) fn opc_mut(&mut self) -> Result<&mut OpcPackage> {
        self.staged
            .opc_mut(self.source.opc(), crate::signature_policy::ensure_unsigned)
    }

    pub(crate) fn touch(&mut self, name: &PackURI) {
        self.staged.touch(self.source.opc(), name);
    }

    /// Schedule one ownership check even if a later addition reuses a name.
    pub(crate) fn removed_links(&mut self) {
        self.removed_links = true;
    }

    /// Run one whole-graph operation on a copy of the staged graph; the copy
    /// replaces the staged graph only when the operation succeeds, so an
    /// error leaves the staging as it was. The commit compares every part.
    /// The operation itself refuses a changing operation on a signed graph.
    pub(crate) fn update<T>(
        &mut self,
        operation: impl FnOnce(&mut OpcPackage) -> Result<T>,
    ) -> Result<T> {
        self.staged.update(self.source.opc(), None, operation)
    }

    /// [`Self::update`] for the operations that share one compiled copy.
    #[cold]
    pub(crate) fn update_all(
        &mut self,
        operation: &mut dyn FnMut(&mut OpcPackage) -> Result<()>,
    ) -> Result<()> {
        self.update(operation)
    }

    /// Run one operation that changes at most the part `name` on a copy of
    /// the staged graph; the copy replaces the staged graph only when the
    /// operation succeeds. The commit compares only the touched parts.
    pub(crate) fn update_part<T>(
        &mut self,
        name: &PackURI,
        operation: impl FnOnce(&mut OpcPackage) -> Result<T>,
    ) -> Result<T> {
        self.staged.update(self.source.opc(), Some(name), operation)
    }

    /// Whether no change detached the staged graph yet.
    #[cfg(test)]
    pub(crate) const fn staged_is_shared(&self) -> bool {
        self.staged.is_shared()
    }

    /// Discard every staged change.
    pub(crate) fn reset(&mut self) {
        self.staged = Default::default();
        self.recount_strings = false;
        self.removed_links = false;
    }

    pub(crate) fn request_string_census(&mut self) {
        self.recount_strings = true;
    }

    /// The part name of the worksheet at catalog position `sheet`; refuses a
    /// missing sheet and a chart or dialog sheet.
    pub(crate) fn worksheet(&self, sheet: usize) -> Result<PackURI> {
        let worksheet = self
            .source
            .workbook_ref()
            .sheet(sheet)?
            .ok_or(Error::refused(
                litchi_core::edit::RefusalKind::NotFound,
                self.operation,
                "the worksheet does not exist",
            ))?;
        if worksheet.kind() != crate::workbook::WorksheetKind::Worksheet {
            return Err(Error::NotWorksheet {
                sheet: worksheet.name().to_owned(),
            });
        }
        Ok(worksheet.part_uri().clone())
    }

    /// The staged payload of `name`.
    pub(crate) fn blob(&self, name: &PackURI) -> Result<&[u8]> {
        Ok(self.opc().get_part(name)?.blob())
    }

    /// Replace the payload of an existing part; identical bytes are a no-op.
    pub(crate) fn replace_blob(&mut self, name: &PackURI, bytes: Vec<u8>) -> Result<bool> {
        if self.opc().get_part(name)?.blob() == bytes.as_slice() {
            return Ok(false);
        }
        self.opc_mut()?.get_part_mut(name)?.set_blob(bytes);
        self.touch(name);
        Ok(true)
    }

    /// The first free part name `{prefix}{N}{suffix}`.
    pub(crate) fn free_name(&self, prefix: &str, suffix: &str) -> Result<PackURI> {
        for index in 1_u32..=1_000_000 {
            let candidate = PackURI::new(format!("{prefix}{index}{suffix}"))
                .map_err(|error| invalid(error.to_string()))?;
            if self.opc().get_part(&candidate).is_err() {
                return Ok(candidate);
            }
        }
        Err(invalid("no free part name is left"))
    }

    /// The staged styles part, when the workbook has one.
    pub(crate) fn styles(&self) -> Option<PackURI> {
        self.source.workbook_ref().styles_part_uri().cloned()
    }

    /// Capture the patch and publish the staged package; an unchanged
    /// staging returns the source package. A changed staging of a signed
    /// package is refused with [`Error::Signed`].
    pub(crate) fn commit(mut self) -> Result<(Package, PartPatch)> {
        if self.recount_strings {
            self.source.workbook().reconcile_staged_strings(&mut self)?;
        }
        let Some((mut staged, names)) = self.staged.finish() else {
            return Ok((self.source, PartPatch::default()));
        };
        let source = self.source;
        let all = names.is_none();
        let mut touched = names.unwrap_or_default();
        // A removed object may own more than its direct targets. Collect
        // once after all links are final so a reused part stays in the file.
        if self.removed_links
            || (self.operation == "edit_attachment"
                && staged.part_count() < source.opc().part_count())
        {
            let before = source
                .opc()
                .reachable_parts(litchi_opc::BrokenTarget::Skip)?;
            let (_, removed) =
                staged.remove_detached_parts(before, litchi_opc::BrokenTarget::Skip)?;
            for name in removed {
                touched.insert(name.to_string());
            }
        }
        let mut endpoint_charge = None;
        let mut estimated_names = None;
        let target = if let Some(maximum) = self.max_retained_bytes {
            let estimate =
                PartPatch::estimate_retained_bytes(source.opc(), &staged, &touched, all)?;
            // Build the exact target owner once, before patch capture, so the
            // admission charge covers the real source and target endpoints
            // rather than assuming the edit preserves package size. A zero
            // retained-patch estimate is the no-op path: keep the original
            // owner so its retained source image is charged exactly as the
            // package returned below.
            let target = if estimate.bytes == 0 {
                source.clone()
            } else {
                source.derive(staged.clone())?
            };
            let source_bytes = source.retained_bytes();
            let target_bytes = target.retained_bytes();
            let observed = source_bytes
                .saturating_add(target_bytes)
                .saturating_add(estimate.bytes);
            if observed > maximum {
                return Err(Error::ResourceLimit(litchi_core::ResourceLimit {
                    resource: litchi_core::Resource::Memory,
                    observed: u64::try_from(observed).unwrap_or(u64::MAX),
                    limit: u64::try_from(maximum).unwrap_or(u64::MAX),
                    scope: "XLSX part edit retained package".into(),
                }));
            }
            endpoint_charge = Some((source_bytes, target_bytes));
            if all {
                estimated_names = Some(estimate.changed_names);
            }
            Some(target)
        } else {
            None
        };
        let patch = if let Some(names) = estimated_names {
            PartPatch::capture(source.opc(), &staged, &names)?
        } else if all {
            PartPatch::capture_all(source.opc(), &staged)?
        } else {
            PartPatch::capture(source.opc(), &staged, &touched)?
        };
        if patch.is_noop() {
            return Ok((source, patch));
        }
        crate::signature_policy::ensure_unsigned(&staged)?;
        let mut package = match target {
            Some(target) => target,
            None => source.derive(staged)?,
        };
        if let Some(maximum) = self.max_retained_bytes {
            let (source_bytes, target_bytes) =
                endpoint_charge.expect("retained endpoint charge established with the budget");
            let observed = source_bytes
                .saturating_add(target_bytes)
                .saturating_add(patch.retained_bytes());
            if observed > maximum {
                return Err(Error::ResourceLimit(litchi_core::ResourceLimit {
                    resource: litchi_core::Resource::Memory,
                    observed: u64::try_from(observed).unwrap_or(u64::MAX),
                    limit: u64::try_from(maximum).unwrap_or(u64::MAX),
                    scope: "XLSX part edit retained package".into(),
                }));
            }
        }
        package.workbook.sort_keys = self.sort_keys;
        Ok((package, patch))
    }
}
