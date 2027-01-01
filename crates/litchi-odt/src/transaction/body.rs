//! Stage body and style operations for a single publication.
use super::{
    CoreResult, Edit, FamilyResult, LimitKind, MAX_BODY_OPERATIONS, Operation, PackageError,
    SemanticLimitKind,
};

type BodyStage<'a> =
    dyn FnMut(&mut crate::body::BodyEdits, crate::body::Body<'_>) -> CoreResult<()> + 'a;

impl Edit {
    /// Change a Writer control or remove it with its drawing anchor.
    #[doc(hidden)]
    pub fn edit_control(
        &mut self,
        index: usize,
        update: Option<&crate::body::controls::Update>,
    ) -> FamilyResult<&mut Self> {
        self.stage_body(|edits, body| edits.edit_control(body, index, update))
    }

    /// Review the selected changed regions by their original ODT IDs.
    ///
    /// # Errors
    /// Returns an error for protected, missing or inseparable changes.
    pub fn review_changes(
        &mut self,
        ids: &[&str],
        action: crate::tracked_changes::Review,
    ) -> FamilyResult<&mut Self> {
        self.stage_body(|edits, body| {
            edits.review(
                body,
                Some(ids),
                action == crate::tracked_changes::Review::Reject,
            )
        })
    }

    /// Reject every body change, including insertions hidden by deletions.
    #[doc(hidden)]
    pub fn reject_all_changes(&mut self) -> FamilyResult<&mut Self> {
        self.stage_body(|edits, body| edits.review(body, None, true))
    }

    /// Edit one position in a Writer table or row.
    ///
    /// # Errors
    /// Fails for overlapping edits or a parent of the wrong kind.
    #[doc(hidden)]
    pub fn edit_grid(
        &mut self,
        parent: crate::body::NodeId,
        edit: crate::body::GridEdit,
    ) -> FamilyResult<&mut Self> {
        self.stage_body(|edits, body| edits.edit_grid(body, parent, edit))
    }

    /// Set a Writer cell value together with its displayed text and number format.
    ///
    /// # Errors
    /// Returns an error for an uneditable target or conflicting edits.
    pub fn set_cell_value(
        &mut self,
        node: crate::body::NodeId,
        value: &crate::body::CellValue,
    ) -> FamilyResult<&mut Self> {
        self.stage_body(|edits, body| edits.set_cell_value(body, node, value))
    }

    /// Insert an outline index and return its zero-based position. An explicit
    /// cache count wraps that many consecutive paragraphs at the insertion point.
    ///
    /// # Errors
    /// Fails on invalid settings, namespace conflicts or placement inside an index.
    pub fn insert_contents(
        &mut self,
        placement: crate::body::Placement,
        update: &crate::body::ContentsUpdate,
        cache: Option<usize>,
    ) -> FamilyResult<usize> {
        let mut index = 0;
        self.stage_body(|edits, body| {
            index = edits.add_contents(body, placement, update, cache)?;
            Ok(())
        })?;
        Ok(index)
    }

    /// Update an outline index, or remove it when no settings are supplied.
    /// Returns whether the cached result or its settings changed.
    ///
    /// # Errors
    /// Fails for an unknown index, invalid settings or uneditable content.
    pub fn edit_contents(
        &mut self,
        index: usize,
        update: Option<&crate::body::ContentsUpdate>,
        refresh: bool,
    ) -> FamilyResult<bool> {
        let mut changed = false;
        self.stage_body(|edits, body| {
            changed = edits.edit_contents(body, index, update, refresh)?;
            Ok(())
        })?;
        Ok(changed)
    }

    /// Entries awaiting layout in the most recent outline index edit.
    #[doc(hidden)]
    pub fn missing_index_pages(&self) -> usize {
        self.body
            .as_ref()
            .map_or(0, |body| body.missing_index_pages)
    }

    /// Whether an edited source needs its cached entries updated by Writer.
    #[doc(hidden)]
    pub fn kept_index_entries(&self) -> bool {
        self.body
            .as_ref()
            .is_some_and(|body| body.kept_index_entries)
    }

    /// Changes the author, date, initials or state of a comment.
    ///
    /// # Errors
    ///
    /// Returns an error for another node, an invalid value or overlapping edits.
    pub fn update_comment(
        &mut self,
        node: crate::body::NodeId,
        update: &crate::body::CommentUpdate,
    ) -> FamilyResult<&mut Self> {
        self.stage_body(|edits, body| edits.update_comment(body, node, update))
    }

    /// Format a master-page region by its index, or add one to the first
    /// master page when the index is absent.
    ///
    /// # Errors
    /// Returns an error if the region is missing, its variant is already
    /// in use, or the assignment would replace uneditable content.
    pub fn edit_region(
        &mut self,
        index: Option<usize>,
        update: &crate::body::RegionUpdate,
    ) -> FamilyResult<&mut Self> {
        self.stage_body(|edits, body| edits.edit_region(body, index, update))
    }

    /// Insert or update one picture or text box on the transaction's body.
    ///
    /// # Errors
    /// Refuses invalid frame targets, image sources and overlapping edits.
    #[doc(hidden)]
    pub fn update_frame(
        &mut self,
        target: crate::body::FrameTarget,
        update: crate::body::FrameUpdate,
    ) -> FamilyResult<&mut Self> {
        let source = self.source.package.clone();
        self.stage_body(|edits, body| edits.frame(body, target, update, &source))
    }

    pub(crate) fn set_defaults(
        &mut self,
        update: &crate::metadata::DefaultsUpdate,
    ) -> FamilyResult<&mut Self> {
        let doc = self.source.document()?;
        self.stage_body(|edits, body| {
            let held = doc
                .document_defaults()
                .ok_or_else(|| litchi_core::Error::Unsupported("ambiguous ODT defaults".into()))?;
            edits.set_defaults(body, held, doc.default_index(), update)
        })
    }

    pub(crate) fn set_page_properties(
        &mut self,
        changes: &[(crate::page_layout::Property, String)],
    ) -> FamilyResult<&mut Self> {
        let document = self.source.document()?;
        self.stage_body(|edits, body| {
            let page = document.page_geometry().ok_or_else(|| {
                litchi_core::Error::Unsupported(
                    "cannot resolve the first master page layout".into(),
                )
            })?;
            edits.set_page(body, page, changes)
        })
    }

    /// Stage one structural body edit against the source's body index.
    pub(super) fn stage_body(
        &mut self,
        stage: impl FnOnce(&mut crate::body::BodyEdits, crate::body::Body<'_>) -> CoreResult<()>,
    ) -> FamilyResult<&mut Self> {
        // Borrow the callback for this one invocation. Both owned payloads
        // and borrowed formatting edits use the same transaction machinery.
        let mut stage = Some(stage);
        self.stage_one(&mut |edits, body| {
            let apply = stage.take().ok_or_else(|| {
                litchi_core::Error::InvalidFormat("ODT edit already staged".into())
            })?;
            apply(edits, body)
        })
    }

    #[inline(never)]
    fn stage_one(&mut self, stage: &mut BodyStage<'_>) -> FamilyResult<&mut Self> {
        let staged = match self.operations.as_slice() {
            [] => 0,
            [Operation::Body { count }]
                if !self.body.as_ref().is_some_and(|edits| edits.named_style) =>
            {
                *count
            },
            _ => {
                return Err(PackageError::refused(
                    litchi_core::edit::RefusalKind::UnsupportedOperation,
                    "odt.edit.stage_body",
                    "body edits must precede other staged operations",
                ));
            },
        };
        if staged >= MAX_BODY_OPERATIONS {
            return Err(PackageError::Limit {
                kind: LimitKind::Semantic(SemanticLimitKind::Edits),
                observed: staged.saturating_add(1) as u64,
                maximum: MAX_BODY_OPERATIONS as u64,
            });
        }
        let document = self.source.document()?;
        let body = document.body()?;
        let edits = self.body.get_or_insert_with(Box::default);
        stage(edits, body)?;
        match self.operations.first_mut() {
            Some(Operation::Body { count }) => {
                *count += 1;
                Ok(self)
            },
            _ => self.push(Operation::Body { count: 1 }),
        }
    }
}
