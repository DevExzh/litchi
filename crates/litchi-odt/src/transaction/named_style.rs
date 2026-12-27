use super::{Edit, FamilyResult};

impl Edit {
    /// Append an automatic list style with independent label styles.
    ///
    /// # Errors
    ///
    /// Refuses invalid levels, invalid XML characters and unavailable styles.
    #[doc(hidden)]
    pub fn add_list_style(
        &mut self,
        index: usize,
        name: Option<&str>,
        levels: &[crate::body::ListLevelUpdate],
    ) -> FamilyResult<&mut Self> {
        self.stage_body(|edits, body| edits.add_list(body, index, name, levels))
    }

    /// Change a list level at the zero-based style and level positions.
    ///
    /// # Errors
    ///
    /// Refuses missing levels and invalid label settings.
    #[doc(hidden)]
    pub fn set_list_level(
        &mut self,
        list: usize,
        level: usize,
        update: &crate::body::ListLevelUpdate,
    ) -> FamilyResult<&mut Self> {
        self.stage_body(|edits, body| edits.set_level(body, list, level, update))
    }

    /// Edit one paragraph or text style in the common styles collection.
    /// References use the internal name in the same ODF family.
    ///
    /// # Errors
    ///
    /// Refuses invalid properties, unresolved or cyclic parents, deletion
    /// of a referenced style, and edits combined with other body edits.
    pub fn edit_named_style(
        &mut self,
        family: &str,
        name: &str,
        change: crate::body::NamedStyleEdit<'_>,
    ) -> FamilyResult<&mut Self> {
        if !self.operations.is_empty() {
            return Err(litchi_core::Error::InvalidFormat(
                "a named style edit requires a separate transaction".into(),
            )
            .into());
        }
        self.stage_body(|edits, body| {
            edits.edit_named_style(body, family, name, change)?;
            edits.named_style = true;
            Ok(())
        })
    }

    /// Stage independent style formatting or an insertion on the source tree.
    /// The caller groups distinct targets and flushes before dependent edits.
    ///
    /// # Errors
    ///
    /// Refuses the same invalid properties and references as a single edit.
    #[doc(hidden)]
    pub fn stage_named_style(
        &mut self,
        family: &str,
        name: &str,
        change: crate::body::NamedStyleEdit<'_>,
    ) -> FamilyResult<&mut Self> {
        self.stage_body(|edits, body| edits.edit_named_style(body, family, name, change))
    }
}
