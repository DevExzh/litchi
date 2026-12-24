//! Staged workbook operations and retained endpoint admission.

use super::{BTreeSet, Error, OpcPackage, PackURI, Package, PartPatch, Result, invalid};
use crate::workbook::EditOptions;

/// A staged part-level edit of one [`Package`].
///
/// Starting one clones the package (a reference-count increment); the OPC
/// graph is copied on the first change only.
#[derive(Debug, Clone)]
pub(crate) struct Staged {
    operation: &'static str,
    source: Package,
    staged: Option<OpcPackage>,
    touched: BTreeSet<String>,
    max_retained_bytes: Option<usize>,
    /// Whether a whole-graph operation ran, so the commit compares every
    /// part instead of the touched ones.
    all: bool,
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
            staged: None,
            touched: BTreeSet::new(),
            max_retained_bytes: options.max_retained_bytes_value(),
            all: false,
        })
    }

    /// The staged OPC graph.
    pub(crate) fn opc(&self) -> &OpcPackage {
        self.staged.as_ref().unwrap_or_else(|| self.source.opc())
    }

    fn detach(&mut self) -> &mut OpcPackage {
        let source = &self.source;
        self.staged.get_or_insert_with(|| source.opc().clone())
    }

    /// The staged OPC graph for a change: refuses a signed package first.
    /// The caller records every part it changes with [`Self::touch`].
    pub(crate) fn opc_mut(&mut self) -> Result<&mut OpcPackage> {
        crate::signature_policy::ensure_unsigned(self.opc())?;
        Ok(self.detach())
    }

    pub(crate) fn touch(&mut self, name: &PackURI) {
        // Record the physical member name for patch replay, even when a
        // relationship uses different case or the member was just removed.
        let stored = self
            .opc()
            .part_metadata(name)
            .or_else(|| self.source.opc().part_metadata(name))
            .map_or(name, |part| part.partname())
            .as_str()
            .to_owned();
        self.touched.insert(stored);
    }

    /// Run one whole-graph operation on a copy of the staged graph; the copy
    /// replaces the staged graph only when the operation succeeds, so an
    /// error leaves the staging as it was. The commit compares every part.
    /// The operation itself refuses a changing operation on a signed graph.
    pub(crate) fn update<T>(
        &mut self,
        operation: impl FnOnce(&mut OpcPackage) -> Result<T>,
    ) -> Result<T> {
        let mut candidate = self.opc().clone();
        let value = operation(&mut candidate)?;
        self.staged = Some(candidate);
        self.all = true;
        Ok(value)
    }

    /// Run one operation that changes at most the part `name` on a copy of
    /// the staged graph; the copy replaces the staged graph only when the
    /// operation succeeds. The commit compares only the touched parts.
    pub(crate) fn update_part<T>(
        &mut self,
        name: &PackURI,
        operation: impl FnOnce(&mut OpcPackage) -> Result<T>,
    ) -> Result<T> {
        let mut candidate = self.opc().clone();
        let value = operation(&mut candidate)?;
        self.staged = Some(candidate);
        self.touch(name);
        Ok(value)
    }

    /// Whether no change detached the staged graph yet.
    #[cfg(test)]
    pub(crate) const fn staged_is_shared(&self) -> bool {
        self.staged.is_none()
    }

    /// Discard every staged change.
    pub(crate) fn reset(&mut self) {
        self.staged = None;
        self.touched.clear();
        self.all = false;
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
    pub(crate) fn commit(self) -> Result<(Package, PartPatch)> {
        let Some(staged) = self.staged else {
            return Ok((self.source, PartPatch::default()));
        };
        let source = self.source;
        let mut endpoint_charge = None;
        let mut estimated_names = None;
        let target = if let Some(maximum) = self.max_retained_bytes {
            let estimate =
                PartPatch::estimate_retained_bytes(source.opc(), &staged, &self.touched, self.all)?;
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
            if self.all {
                estimated_names = Some(estimate.changed_names);
            }
            Some(target)
        } else {
            None
        };
        let patch = if let Some(names) = estimated_names {
            PartPatch::capture(source.opc(), &staged, &names)?
        } else if self.all {
            PartPatch::capture_all(source.opc(), &staged)?
        } else {
            PartPatch::capture(source.opc(), &staged, &self.touched)?
        };
        if patch.is_noop() {
            return Ok((source, patch));
        }
        crate::signature_policy::ensure_unsigned(&staged)?;
        let package = match target {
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
        Ok((package, patch))
    }
}
