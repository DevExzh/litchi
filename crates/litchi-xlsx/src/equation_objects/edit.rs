//! Staged, failure-atomic edits of worksheet OLE equation objects.

use litchi_core::edit::RefusalKind;
use litchi_equation::{Limits, MtefTarget, PngOptions};
use litchi_opc::PackURI;

use super::{EquationObject, list};
use crate::Package;
use crate::error::{Result, invalid};
use crate::ole_objects::embedded::{
    add_object, markup::Grid, read_back, refused, remove_object, set_object,
};
use crate::part_edit::{Staged, family};

family!("equation object");

/// Where an equation's content comes from.
#[derive(Debug, Clone, Copy)]
pub enum Source<'a> {
    /// LaTeX math.
    Latex(&'a str),
    /// An OMML equation (`m:oMath` or `m:oMathPara`).
    Omml(&'a str),
    /// MTEF data: a complete `Equation Native` stream, or bare MTEF that is
    /// given the 28-byte `EQNOLEFILEHDR`.
    Mtef(&'a [u8]),
}

/// What [`Edit::add`] or [`Edit::set`] wrote.
#[derive(Debug, Clone, PartialEq, Eq)]
pub struct Written {
    shape_id: u32,
    losses: Vec<String>,
}

impl Written {
    /// The object's shape id.
    #[must_use]
    pub const fn shape_id(&self) -> u32 {
        self.shape_id
    }

    /// What the conversion to MTEF could not carry over; empty for MTEF
    /// input and for a lossless conversion.
    #[must_use]
    pub fn losses(&self) -> &[String] {
        &self.losses
    }
}

/// A staged equation-object edit of one [`Package`]. Dropping it discards
/// it.
#[derive(Debug)]
pub struct Edit {
    staged: Staged,
}

/// The part name of the worksheet at catalog position `sheet`.
pub(super) fn worksheet_part(package: &Package, sheet: usize) -> Result<PackURI> {
    let worksheet = package
        .workbook_ref()
        .sheet(sheet)?
        .ok_or_else(|| invalid(format!("worksheet {sheet} does not exist")))?;
    if worksheet.kind() != crate::workbook::WorksheetKind::Worksheet {
        return Err(Error::NotWorksheet {
            sheet: worksheet.name().to_owned(),
        });
    }
    Ok(worksheet.part_uri().clone())
}

impl Package {
    /// Start an equation-object edit.
    ///
    /// # Errors
    ///
    /// Returns the encryption-policy error for a package whose mutations are
    /// refused.
    pub fn edit_equation_objects(&self) -> Result<Edit> {
        self.edit_equation_objects_with_options(crate::EditOptions::default())
    }

    /// Start an equation-object edit with an explicit retained-patch budget.
    ///
    /// # Errors
    ///
    /// As [`Self::edit_equation_objects`].
    pub fn edit_equation_objects_with_options(&self, options: crate::EditOptions) -> Result<Edit> {
        Ok(Edit {
            staged: Staged::new_with_options(self, "edit_equation_objects", options)?,
        })
    }

    /// Apply an equation-object patch to a new package; this one is
    /// unchanged. An empty patch returns this package.
    ///
    /// # Errors
    ///
    /// Returns [`Error::PatchConflict`] when this package is not the patch's
    /// before state and [`Error::Signed`] for a changed patch of a signed
    /// workbook.
    pub fn apply_equation_objects(&self, patch: &Patch) -> Result<Commit> {
        Ok(Commit::new((
            patch.0.apply(self, "apply_equation_objects")?,
            patch.0.clone(),
        )))
    }
}

/// Bare MTEF data behind an `EQNOLEFILEHDR` (MTEF specification, "OLE
/// equation objects"): header size 28, version 0x00020000, clipboard
/// format 0xC295, the data length and 16 reserved bytes.
fn with_ole_header(mtef: &[u8]) -> Result<Vec<u8>> {
    let length = u32::try_from(mtef.len()).map_err(|_| {
        refused(
            RefusalKind::InvalidValue,
            "equation_object_source",
            "the MTEF data is too large",
        )
    })?;
    let mut out = Vec::with_capacity(28 + mtef.len());
    out.extend_from_slice(&28u16.to_le_bytes());
    out.extend_from_slice(&0x0002_0000u32.to_le_bytes());
    out.extend_from_slice(&0xC295u16.to_le_bytes());
    out.extend_from_slice(&length.to_le_bytes());
    out.extend_from_slice(&[0; 16]);
    out.extend_from_slice(mtef);
    Ok(out)
}

/// The `Equation Native` stream of a source written for `target`, the
/// kind of object it belongs in, and what the conversion lost. MTEF data
/// keeps its own kind (MTEF 3 is an Equation Editor 3.0 object).
fn native_of(
    source: Source<'_>,
    target: &MtefTarget,
    limits: &Limits,
) -> Result<(Vec<u8>, MtefTarget, Vec<String>)> {
    let native = match source {
        Source::Latex(latex) => litchi_equation::latex_to_equation_native(latex, target, limits)?,
        Source::Omml(omml) => litchi_equation::omml_to_equation_native(omml, target, limits)?,
        Source::Mtef(bytes) => {
            let read = litchi_equation::read_mtef(bytes, limits)?;
            let info = read.info().cloned().ok_or_else(|| {
                refused(
                    RefusalKind::InvalidValue,
                    "equation_object_source",
                    "the MTEF data is empty",
                )
            })?;
            let native = if info.ole_header.is_some() {
                bytes.to_vec()
            } else {
                with_ole_header(bytes)?
            };
            return Ok((native, MtefTarget::SameAs(info), Vec::new()));
        },
    };
    let losses = native.losses().to_vec();
    let kind = MtefTarget::SameAs(native.info().clone());
    Ok((native.into_bytes(), kind, losses))
}

/// The preview picture of an `Equation Native` stream, drawn at twice the
/// resolution it is shown at, and its size in points.
fn preview_of(native: &[u8], limits: &Limits) -> Result<(Vec<u8>, (f64, f64))> {
    let options = PngOptions::DEFAULT.with_scale(2.0)?;
    let png = litchi_equation::mtef_to_png(native, &options, limits)?;
    let size = png.size_pt();
    Ok((png.into_bytes(), size))
}

impl Edit {
    /// The staged equation objects of the worksheet at `sheet`.
    ///
    /// # Errors
    ///
    /// As [`Package::equation_objects`].
    pub fn equations(&self, sheet: usize) -> Result<Vec<EquationObject>> {
        let worksheet = self.staged.worksheet(sheet)?;
        list(self.staged.opc(), &worksheet)
    }

    fn equation(
        &self,
        sheet: usize,
        shape_id: u32,
        operation: &'static str,
    ) -> Result<EquationObject> {
        self.equations(sheet)?
            .into_iter()
            .find(|object| object.shape_id() == shape_id)
            .ok_or_else(|| {
                refused(
                    RefusalKind::NotFound,
                    operation,
                    "the worksheet has no equation object with this shape id",
                )
            })
    }

    /// Add an equation object whose top-left corner is the top-left corner
    /// of the zero-based cell (`row`, `column`), sized to its preview: a
    /// MathType object (`Equation.DSMT4`, MTEF 5) for LaTeX and OMML, and
    /// an object of the data's own kind for MTEF.
    ///
    /// # Errors
    ///
    /// Returns [`Error::Equation`] when the source does not convert or
    /// render, a refusal for a cell outside the grid, a Strict worksheet or
    /// a signed workbook, and the errors of malformed worksheet, VML or
    /// drawing markup.
    pub fn add(
        &mut self,
        sheet: usize,
        row: u32,
        column: u32,
        source: Source<'_>,
        limits: &Limits,
    ) -> Result<Written> {
        if row > 1_048_575 || column > 16_383 {
            return Err(refused(
                RefusalKind::InvalidValue,
                "add_equation_object",
                "the cell is outside the worksheet grid",
            ));
        }
        let worksheet = self.staged.worksheet(sheet)?;
        let (native, kind, losses) = native_of(source, &MtefTarget::MathType, limits)?;
        let object = litchi_equation::equation_object(&kind, &native)?;
        let (png, size) = preview_of(&native, limits)?;
        crate::signature_policy::ensure_unsigned(self.staged.opc())?;
        let shape_id = self.staged.update(|opc| {
            let frame = Grid::read(opc.get_part(&worksheet)?.blob(), row)?.frame(row, column, size);
            let file = litchi_ooxml_common::embedded::ObjectContent::compound_file(
                object,
                litchi_opc::constants::content_type::OFC_OLE_OBJECT,
                "bin",
            );
            let (id, _) = add_object(
                opc,
                &worksheet,
                sheet,
                frame,
                kind.prog_id(),
                &file,
                (png, litchi_opc::constants::content_type::PNG, "png"),
            )?;
            read_back(opc, &worksheet, id)?;
            Ok(id)
        })?;
        Ok(Written { shape_id, losses })
    }

    /// Replace the `Equation Native` stream of the object `shape_id`,
    /// keeping its kind (the MTEF version and product of its current
    /// stream, else its ProgID's kind), redraw its preview and resize it
    /// from its top-left corner. Other streams of the object are kept;
    /// cached presentations are dropped. An embedding that is not a
    /// readable compound file is replaced by a new object of the same kind.
    ///
    /// # Errors
    ///
    /// Returns a `NotFound` refusal when the worksheet has no such
    /// equation object, an `InvalidValue` refusal for MTEF data of the other
    /// kind, [`Error::Equation`] when the source does not convert or render,
    /// and the errors of malformed markup.
    pub fn set(
        &mut self,
        sheet: usize,
        shape_id: u32,
        source: Source<'_>,
        limits: &Limits,
    ) -> Result<Written> {
        let worksheet = self.staged.worksheet(sheet)?;
        let current = self.equation(sheet, shape_id, "set_equation_object")?;
        let embedding = current
            .embedding()
            .map(PackURI::new)
            .transpose()
            .map_err(|error| invalid(error.to_string()))?
            .ok_or_else(|| {
                refused(
                    RefusalKind::UnsupportedContent,
                    "set_equation_object",
                    "the equation object has no embedded part to replace",
                )
            })?;
        let target = current
            .native()
            .and_then(|native| litchi_equation::read_mtef(native, limits).ok())
            .and_then(|read| read.info().cloned())
            .map_or_else(|| current.kind().clone(), MtefTarget::SameAs);
        let (native, kind, losses) = native_of(source, &target, limits)?;
        if kind.prog_id() != target.prog_id() {
            return Err(refused(
                RefusalKind::InvalidValue,
                "set_equation_object",
                "the MTEF data is of another equation kind than the object",
            ));
        }
        let old = self.staged.opc().get_part(&embedding)?.blob().to_vec();
        let object = match litchi_equation::replace_equation_object_native(&old, &native) {
            Ok(object) => object,
            Err(litchi_equation::Error::Object(_)) => {
                litchi_equation::equation_object(&target, &native)?
            },
            Err(error) => return Err(error.into()),
        };
        let (png, size) = preview_of(&native, limits)?;
        crate::signature_policy::ensure_unsigned(self.staged.opc())?;
        self.staged
            .update(|opc| set_object(opc, &worksheet, shape_id, &embedding, object, png, size))?;
        Ok(Written { shape_id, losses })
    }

    /// Remove the object `shape_id`: its `<oleObjects>` entry, its VML and
    /// drawing shapes, its embedding and preview parts, and the
    /// relationships, the VML drawing, the drawing and the `<oleObjects>`
    /// element nothing else uses any more.
    ///
    /// # Errors
    ///
    /// Returns a `NotFound` refusal when the worksheet has no such
    /// equation object, and the errors of malformed markup.
    pub fn remove(&mut self, sheet: usize, shape_id: u32) -> Result<()> {
        let worksheet = self.staged.worksheet(sheet)?;
        self.equation(sheet, shape_id, "remove_equation_object")?;
        crate::signature_policy::ensure_unsigned(self.staged.opc())?;
        self.staged
            .update(|opc| remove_object(opc, &worksheet, shape_id))
    }

    /// Discard every staged change.
    pub fn reset(&mut self) {
        self.staged.reset();
    }

    /// Publish the staged package.
    ///
    /// # Errors
    ///
    /// Returns the errors of the retained-patch budget and of publication.
    pub fn commit(self) -> Result<Commit> {
        Ok(Commit::new(self.staged.commit()?))
    }
}
