//! Publish scene splices in a single content edit.
use super::{Edit, FamilyResult, PackageError};

impl Edit {
    /// As [`Self::splice_scene`], appending the page indices of ineffective
    /// [`crate::scene::Change::SetPageSettings`] requests in request order.
    /// Annotation edits use the XML policy of the opened document.
    /// The report is valid only on success.
    ///
    /// # Errors
    ///
    /// Returns the same errors as [`Self::splice_scene`].
    pub fn splice_scene_reporting(
        &mut self,
        changes: &[crate::scene::Change],
        unchanged: &mut Vec<usize>,
        annotation_limits: &litchi_odf_common::XmlStreamLimits,
    ) -> FamilyResult<bool> {
        self.splice_scene_with_notices(changes, unchanged, &mut Vec::new(), annotation_limits)
    }

    /// As [`Self::splice_scene_reporting`], recording repairs of references
    /// to deleted elements. The notices are valid only on success.
    ///
    /// # Errors
    /// Returns the same errors as [`Self::splice_scene`].
    pub fn splice_scene_with_notices(
        &mut self,
        changes: &[crate::scene::Change],
        unchanged: &mut Vec<usize>,
        notices: &mut Vec<&'static str>,
        annotation_limits: &litchi_odf_common::XmlStreamLimits,
    ) -> FamilyResult<bool> {
        self.ensure_entry().map_err(PackageError::from)?;
        if changes.is_empty() {
            return Ok(false);
        }
        self.check_no_slide_order_change("scene")?;
        let package = self.content_package()?;
        let Some(bytes) = crate::scene::apply_reporting(
            &package,
            changes,
            unchanged,
            notices,
            annotation_limits,
        )?
        else {
            return Ok(false);
        };
        self.publish_content(
            bytes,
            crate::content::Operation::SpliceScene {
                changes: changes.to_vec(),
            },
        )?;
        Ok(true)
    }
}
