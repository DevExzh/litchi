//! Field refresh primitives on the package-bound edit.

use crate::document::RunAnchor;
use litchi_core::Position;

use super::super::transaction::fields::{FieldOptions, Fields, Outcome, Update};
use super::super::{
    ElementPath, Result,
    marks::{self, Change, Kind, Properties},
};
use super::{Edit, NoteKind, StoryTarget, equation_object::Owner};
use crate::part_scan;

impl Edit<crate::Package> {
    /// Remove a field and any images, objects and notes used only by it.
    ///
    /// # Errors
    /// Returns an error for a stale index, an incomplete field or an
    /// unreadable document relationship or notes part.
    pub fn remove_field(&mut self, fields: &Fields, field: usize) -> Result<()> {
        let mut before = self.referenced_main_relationships()?;
        self.refresh_fields(fields, &[Update::RemoveField { field }])?;
        for kind in [NoteKind::Footnote, NoteKind::Endnote] {
            let ids = fields.released_notes(field, kind);
            if ids.is_empty() {
                continue;
            }
            let Some((part, rel)) = self.related_part(kind.relationship(self.is_strict()?))? else {
                continue;
            };
            let Some(xml) = self.part_payload(&part)? else {
                continue;
            };
            let tree = part_scan::scan(&xml, 1)?;
            let mut updated = Vec::new();
            let mut cursor = 0;
            let mut keep = false;
            for i in tree.children(0) {
                let note = &tree.elements[i];
                if note.is(kind.local_name().as_bytes()) {
                    if matches!(
                        note.attribute(b"type"),
                        Some("separator" | "continuationSeparator" | "continuationNotice")
                    ) {
                        continue;
                    }
                    if note
                        .attribute(b"id")
                        .and_then(|id| id.trim().parse().ok())
                        .is_some_and(|id| ids.binary_search(&id).is_ok())
                    {
                        updated.extend_from_slice(&xml[cursor..note.start]);
                        cursor = note.end;
                        continue;
                    }
                }
                keep = true;
            }
            if cursor == 0 {
                continue;
            }
            if keep {
                updated.extend_from_slice(&xml[cursor..]);
                let owner = Owner::Story {
                    target: StoryTarget::Part(&part),
                    part: part.clone(),
                };
                let referenced = self.owner_referenced(&owner)?;
                self.replace_part(&part, updated)?;
                self.drop_released(&owner, &referenced)?;
            } else {
                // Notes use implicit relationships. Release the part only
                // after its last ordinary note is gone.
                before.insert(rel);
            }
        }
        self.drop_released_relationships(&before)
    }

    /// Edit a main-story mark. Permission start ids must be unique across stories.
    /// Removing a boundary keeps its partner and all intervening text.
    ///
    /// # Errors
    /// As [`super::super::raw::Tree::edit_inline_mark`]. Also returns an error
    /// if the package cannot be checked for duplicate permission ids.
    pub fn edit_inline_mark(
        &mut self,
        paragraph: &ElementPath,
        kind: Kind,
        change: Change<'_>,
    ) -> Result<Position> {
        if let (Kind::PermStart, Change::Insert(_, props)) = (kind, change) {
            self.check_permission_start(paragraph, props)?;
        }
        self.inner_mut()?.edit_inline_mark(paragraph, kind, change)
    }

    /// Edit a mark in a header, footer or note. An end pairs only with an earlier
    /// start in this story. Removing a marker leaves its partner in place.
    ///
    /// # Errors
    /// As [`Self::edit_story`] and [`Self::edit_inline_mark`].
    pub fn edit_story_inline_mark(
        &mut self,
        target: StoryTarget<'_>,
        paragraph: &ElementPath,
        kind: Kind,
        change: Change<'_>,
    ) -> Result<Position> {
        if let (Kind::PermStart, Change::Insert(_, props)) = (kind, change) {
            self.check_permission_start(paragraph, props)?;
        }
        self.edit_story(target, |tree| {
            tree.edit_inline_mark(paragraph, kind, change)
        })
    }

    fn check_permission_start(&self, paragraph: &ElementPath, props: &Properties) -> Result<()> {
        use litchi_opc::constants::content_type as ct;
        let mut parts = self
            .story_parts()?
            .into_iter()
            .map(|p| p.name().to_owned())
            .collect::<Vec<_>>();
        self.inner_ref(|inner| {
            for (change, forward) in inner.staged_graph_changes() {
                if forward {
                    for part in change.parts.iter() {
                        if matches!(
                            part.content_type.as_str(),
                            ct::WML_HEADER
                                | ct::WML_FOOTER
                                | ct::WML_FOOTNOTES
                                | ct::WML_ENDNOTES
                                | ct::WML_COMMENTS
                        ) {
                            parts.push(part.name.clone());
                        }
                    }
                }
            }
            marks::check_part(inner.main_xml(), props, paragraph)
        })??;
        for name in parts {
            if let Some(xml) = self.part_payload(&name)? {
                marks::check_part(&xml, props, paragraph)?;
            }
        }
        Ok(())
    }
}

impl Edit<crate::source_backed::Package> {
    /// Edit a main-story mark. Removing a boundary leaves its partner in place.
    ///
    /// # Errors
    /// Returns an error for unreadable story parts or duplicate permission ids,
    /// or when the underlying [`super::super::raw::Tree::edit_inline_mark`] fails.
    pub fn edit_inline_mark(
        &mut self,
        paragraph: &ElementPath,
        kind: Kind,
        change: Change<'_>,
    ) -> Result<Position> {
        if let (Kind::PermStart, Change::Insert(_, props)) = (kind, change) {
            self.inner_ref(|inner| marks::check_part(inner.main_xml(), props, paragraph))??;
            for part in self.package.story_parts()? {
                if let Some(xml) = self.package.part_xml(part.name())? {
                    marks::check_part(&xml, props, paragraph)?;
                }
            }
        }
        self.inner_mut()?.edit_inline_mark(paragraph, kind, change)
    }
}

impl<P: Clone> Edit<P> {
    /// Index the paragraphs, fields and bookmarks of the staged main
    /// document.
    ///
    /// ```
    /// let mut builder = litchi_docx::Builder::new()?;
    /// builder.document()?.add_paragraph_with_text("Plain");
    /// let package = builder.build()?;
    /// let edit = package.edit()?;
    /// let fields = edit.fields()?;
    /// assert_eq!(fields.paragraphs()[0].text(), "Plain");
    /// assert!(fields.fields().is_empty());
    /// # Ok::<(), Box<dyn std::error::Error>>(())
    /// ```
    ///
    /// # Errors
    ///
    /// Returns an XML error for malformed markup.
    pub fn fields(&self) -> Result<Fields> {
        self.inner_ref(|inner| inner.fields())?
    }

    /// Apply `updates` planned over [`Self::fields`] of this edit; see
    /// [`crate::document::fields`].
    ///
    /// # Errors
    ///
    /// As [`super::super::raw::Tree::refresh_fields`]. Source-backed
    /// edits refuse it as an unmanaged-only operation.
    pub fn refresh_fields(&mut self, fields: &Fields, updates: &[Update]) -> Result<Outcome> {
        self.inner_mut()?.refresh_fields(fields, updates)
    }

    /// Insert a bookmark into the paragraph at `paragraph`; see
    /// [`super::super::raw::Tree::insert_bookmark_at`].
    ///
    /// ```
    /// use litchi_core::Position;
    /// use litchi_docx::document::{ElementPath, ElementStep};
    ///
    /// let mut builder = litchi_docx::Builder::new()?;
    /// builder.document()?.add_paragraph_with_text("Before");
    /// let package = builder.build()?;
    /// let mut edit = package.edit()?;
    /// let paragraph = ElementPath::new([ElementStep::Paragraph(Position::new(0))]);
    /// let id = edit.insert_bookmark_at(&paragraph, None, "Target", Some("here"))?;
    /// assert_eq!(edit.fields()?.bookmarks()[0].id(), Some(id));
    /// # Ok::<(), Box<dyn std::error::Error>>(())
    /// ```
    ///
    /// # Errors
    ///
    /// As [`super::super::raw::Tree::insert_bookmark_at`].
    pub fn insert_bookmark_at(
        &mut self,
        paragraph: &ElementPath,
        at: Option<Position>,
        name: &str,
        text: Option<&str>,
    ) -> Result<i64> {
        self.inner_mut()?
            .insert_bookmark_at(paragraph, at, name, text)
    }

    /// As [`Self::insert_bookmark_at`], with either side of a run as the anchor.
    ///
    /// # Errors
    /// Returns the same errors as [`Self::insert_bookmark_at`].
    #[doc(hidden)]
    pub fn insert_anchored_bookmark(
        &mut self,
        paragraph: &ElementPath,
        at: RunAnchor,
        name: &str,
        text: Option<&str>,
    ) -> Result<i64> {
        self.inner_mut()?
            .insert_anchored_bookmark(paragraph, at, name, text)
    }

    /// Change zero-based main-story form fields, or remove them and their
    /// visible results when `change` is `None`.
    ///
    /// # Errors
    /// Returns an error for an invalid ordinal, incompatible properties or
    /// a field whose surrounding content cannot be preserved.
    pub fn change_form_fields(
        &mut self,
        ordinals: &[usize],
        change: Option<&super::super::fields::FormChange>,
    ) -> Result<()> {
        self.inner_mut()?.change_form_fields(ordinals, change)
    }

    /// Insert a named legacy form field and return its bookmark name.
    ///
    /// # Errors
    /// Returns an error for an invalid name, value, or insertion point.
    pub fn insert_form_field_at(
        &mut self,
        paragraph: &ElementPath,
        at: Option<Position>,
        change: &super::super::fields::FormChange,
    ) -> Result<String> {
        self.inner_mut()?
            .insert_form_field_at(paragraph, at, change)
    }

    /// Insert a complex field into the paragraph at `paragraph`; see
    /// [`super::super::raw::Tree::insert_field_at`].
    ///
    /// # Errors
    ///
    /// As [`super::super::raw::Tree::insert_field_at`].
    pub fn insert_field_at(
        &mut self,
        paragraph: &ElementPath,
        at: Option<Position>,
        instruction: &str,
        result: Option<&str>,
    ) -> Result<Position> {
        self.inner_mut()?
            .insert_field_at(paragraph, at, instruction, result)
    }

    /// Insert a complex field with optional locking and vertical placement.
    ///
    /// # Errors
    /// As [`Self::insert_field_at`].
    pub fn insert_formatted_field_at(
        &mut self,
        paragraph: &ElementPath,
        at: Option<Position>,
        instruction: &str,
        result: Option<&str>,
        options: FieldOptions,
    ) -> Result<Position> {
        self.inner_mut()?
            .insert_formatted_field_at(paragraph, at, instruction, result, options)
    }

    /// As [`Self::insert_formatted_field_at`], with either side of a run as the anchor.
    ///
    /// # Errors
    /// Returns the same errors as [`Self::insert_formatted_field_at`].
    #[doc(hidden)]
    pub fn insert_anchored_field(
        &mut self,
        paragraph: &ElementPath,
        at: RunAnchor,
        instruction: &str,
        result: Option<&str>,
        options: FieldOptions,
    ) -> Result<Position> {
        self.inner_mut()?
            .insert_anchored_field(paragraph, at, instruction, result, options)
    }
}
