//! Staging with the source workbook projection and publication policy.

use super::{
    Arc, BTreeSet, BlobPart, Error, OpcPackage, PackURI, Package, PartPatch, Result, Workbook,
    invalid,
};
use litchi_opc::Part;

/// How a changed commit publishes its staged graph.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub(crate) enum Publication {
    /// Validate the staged graph as a complete workbook and keep the new
    /// projection (every part the workbook projection reads).
    Reparse,
    /// Publish without validating the workbook graph again: the change
    /// touches only parts the projection never reads.
    Unparsed,
}

/// A staged part-level edit of one [`Package`].
///
/// Starting one clones only the package owner (a reference-count increment);
/// the workbook projection is borrowed from that owner on the first operation
/// that needs it, and the OPC graph is copied on the first change only.
#[derive(Debug, Clone)]
pub(crate) struct Staged {
    source: Package,
    staged: Option<OpcPackage>,
    touched: BTreeSet<String>,
    /// Whether a whole-graph operation ran, so the commit compares every
    /// part instead of the touched ones.
    all: bool,
    publication: Publication,
}

impl Staged {
    /// Start staging over `package` without materializing its projection.
    pub(crate) fn of_package(package: &Package) -> Result<Self> {
        Ok(Self {
            source: package.clone(),
            staged: None,
            touched: BTreeSet::new(),
            all: false,
            publication: Publication::Reparse,
        })
    }

    /// Start staging a change that touches only parts the workbook
    /// projection never reads; the commit publishes without a reparse.
    pub(crate) fn unparsed(package: &Package) -> Result<Self> {
        let mut staged = Self::of_package(package)?;
        staged.publication = Publication::Unparsed;
        Ok(staged)
    }

    /// The source workbook projection, materialized only when needed.
    pub(crate) fn workbook(&self) -> Result<Arc<Workbook>> {
        self.source.projection()
    }

    /// The raw BIFF12 policy retained by the package being edited.
    pub(crate) fn raw_limits(&self) -> crate::raw::Limits {
        self.source.raw_limits_value()
    }

    /// The staged OPC graph.
    pub(crate) fn opc(&self) -> &OpcPackage {
        self.staged
            .as_ref()
            .unwrap_or_else(|| self.source.opc_package())
    }

    fn detach(&mut self) -> &mut OpcPackage {
        let source = &self.source;
        self.staged
            .get_or_insert_with(|| source.opc_package().clone())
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
            .or_else(|| self.source.opc_package().part_metadata(name))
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

    /// Discard every staged change.
    pub(crate) fn reset(&mut self) {
        self.staged = None;
        self.touched.clear();
        self.all = false;
    }

    pub(crate) fn worksheet(&self, sheet: usize) -> Result<PackURI> {
        let workbook = self.workbook()?;
        worksheet_uri(&workbook, sheet)
    }

    pub(crate) fn blob(&self, name: &PackURI) -> Result<&[u8]> {
        Ok(self.opc().get_part(name)?.blob())
    }

    pub(crate) fn replace_blob(&mut self, name: &PackURI, bytes: Vec<u8>) -> Result<bool> {
        if self.opc().get_part(name)?.blob() == bytes.as_slice() {
            return Ok(false);
        }
        self.opc_mut()?.get_part_mut(name)?.set_blob(bytes);
        self.touch(name);
        Ok(true)
    }

    pub(crate) fn replace_worksheet(&mut self, name: &PackURI, bytes: Vec<u8>) -> Result<bool> {
        let original = self.opc().get_part(name)?.blob_arc();
        if original.as_slice() == bytes.as_slice() {
            return Ok(false);
        }
        let index = crate::worksheet_index::find_index_target(self.opc(), name)?;
        let package = self.opc_mut()?;
        crate::worksheet_index::maintain(package, name, &original, &bytes)?;
        package.get_part_mut(name)?.set_blob(bytes);
        self.touch(name);
        if let Some(index) = index {
            self.touch(&index);
        }
        Ok(true)
    }

    pub(crate) fn add_part(&mut self, part: BlobPart) -> Result<()> {
        let name = part.partname().clone();
        self.opc_mut()?.add_part(Box::new(part));
        self.touch(&name);
        Ok(())
    }

    pub(crate) fn remove_part(&mut self, name: &PackURI) -> Result<bool> {
        let Ok(part) = self.opc().get_part(name) else {
            return Ok(false);
        };
        let stored = part.partname().clone();
        let removed = self.opc_mut()?.remove_part(&stored);
        if removed {
            self.touch(name);
        }
        Ok(removed)
    }

    pub(crate) fn free_name(&self, prefix: &str, suffix: &str) -> Result<PackURI> {
        for index in 1_u32..=1_000_000 {
            let candidate = PackURI::new(format!("{prefix}{index}{suffix}"))?;
            if self.opc().get_part(&candidate).is_err() {
                return Ok(candidate);
            }
        }
        Err(invalid("no free part name is left"))
    }

    /// Capture the patch and publish the staged package; an unchanged
    /// staging returns the source package. A changed staging of a signed
    /// package is refused with [`Error::Signed`].
    pub(crate) fn commit(self) -> Result<(Package, PartPatch)> {
        self.commit_with_snapshot_limit(None)
    }

    /// Capture and publish with an exact native retained-payload ceiling.
    pub(crate) fn commit_with_snapshot_limit(
        self,
        max_snapshot_bytes: Option<usize>,
    ) -> Result<(Package, PartPatch)> {
        let Some(staged) = self.staged else {
            return Ok((self.source, PartPatch::default()));
        };
        let staged = Arc::new(staged);
        let patch = if self.all {
            PartPatch::capture_all(self.source.opc_shared(), &staged, max_snapshot_bytes)?
        } else {
            PartPatch::capture(
                self.source.opc_shared(),
                &staged,
                &self.touched,
                max_snapshot_bytes,
            )?
        };
        if patch.is_noop() {
            return Ok((self.source, patch));
        }
        crate::signature_policy::ensure_unsigned(&staged)?;
        let package = match self.publication {
            Publication::Reparse if patch.projection_unchanged(self.source.opc_package()) => {
                Workbook::validate_edit_candidate(&staged)?;
                self.source.with_unparsed(staged)
            },
            Publication::Reparse => self.source.reparse_candidate_retaining_projection(staged)?,
            Publication::Unparsed => self.source.with_unparsed(staged),
        };
        Ok((package, patch))
    }
}

pub(crate) fn worksheet_uri(workbook: &Workbook, sheet: usize) -> Result<PackURI> {
    let worksheet = workbook
        .worksheet_for_catalog_position(sheet)
        .ok_or_else(|| {
            if sheet < workbook.sheets().len() {
                Error::refused(
                    litchi_core::edit::RefusalKind::UnsupportedTarget,
                    "edit",
                    "worksheet features belong to worksheets",
                )
            } else {
                Error::WorksheetNotFound(Some(sheet))
            }
        })?;
    workbook.worksheet_uri(worksheet)
}

/// The semantic worksheet features one feature pass decodes: everything
/// the full worksheet reader decodes after the cell table, without decoding
/// the cells.
pub(crate) struct FeaturePass {
    pub(crate) validations: Vec<crate::package::data_validation::Validation>,
    pub(crate) formats: Vec<crate::conditional_formatting::Formatting>,
}

/// Run the full reader's feature decoding over a worksheet stream, with the
/// formula context of complete-catalog position `sheet`.
pub(crate) fn feature_pass(
    bytes: &[u8],
    context: &crate::package::formula::Context,
    sheet: usize,
    raw_limits: crate::raw::Limits,
    leniency: crate::leniency::Leniency,
) -> Result<FeaturePass> {
    let context = context.for_sheet(sheet);
    let stream = crate::package::records::Stream::new(std::io::Cursor::new(bytes), raw_limits);
    let mut reader = crate::package::cells_reader::CellsReader::new(
        stream,
        &[],
        &context,
        usize::MAX,
        raw_limits,
        leniency,
    )?;
    reader.skip_to_features()?;
    Ok(FeaturePass {
        validations: reader.data_validations,
        formats: reader.conditional_formattings,
    })
}

impl Staged {
    /// The feature pass of the staged worksheet `name` at catalog position
    /// `sheet`.
    pub(crate) fn feature_pass(&self, name: &PackURI, sheet: usize) -> Result<FeaturePass> {
        let workbook = self.workbook()?;
        feature_pass(
            self.blob(name)?,
            &workbook.formula_context,
            sheet,
            workbook.raw_limits_value(),
            workbook.leniency(),
        )
    }
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn staged_constructor_and_drop_do_not_materialize_cold_projection() {
        let cold = Package::from(Package::new().unwrap().into_opc());
        assert!(!cold.projection_cached());
        let staged = Staged::of_package(&cold).unwrap();
        drop(staged);
        assert!(!cold.projection_cached());
    }

    #[test]
    fn package_edit_constructors_and_drop_do_not_materialize_cold_projection() {
        let cold = Package::from(Package::new().unwrap().into_opc());
        assert!(!cold.projection_cached());

        drop(cold.edit_calculation_chain().unwrap());
        drop(cold.edit_volatile_dependencies().unwrap());
        drop(cold.edit_data_model().unwrap());
        drop(cold.edit_xml_maps().unwrap());
        drop(cold.edit_connections().unwrap());
        drop(cold.edit_shared_workbook().unwrap());
        drop(cold.edit_theme().unwrap());
        drop(cold.edit_custom_data().unwrap());
        drop(cold.edit_threaded_comments().unwrap());
        drop(cold.edit_task_panes().unwrap());
        drop(cold.edit_cell_values("missing").unwrap());

        assert!(!cold.projection_cached());
    }
}
