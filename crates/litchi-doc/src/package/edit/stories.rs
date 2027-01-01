//! Headers, footers and fields.

use super::{DeferredOpenState, Edit, Error, Result, body_text};
use crate::CpRange;
use crate::parts::headers::HeaderFooterType;
use body_text::{CharacterValue, FieldInsert, StoryParagraph};
use litchi_core::Position;

#[allow(private_bounds)]
impl<S: DeferredOpenState> Edit<'_, S> {
    /// Place a text watermark in the first section's three header slots
    /// and in each later header that does not inherit its contents.
    ///
    /// # Errors
    /// Returns an error for missing text, invalid properties or a drawing
    /// or story that cannot be changed independently.
    pub fn add_watermark(&mut self, mark: &crate::shape::WatermarkUpdate) -> Result<()> {
        self.inner_mut()?.add_watermark(mark).map_err(Error::from)
    }

    /// Apply an update to all named watermarks in the staged document.
    /// Passing `None` removes the watermarks and their anchor characters.
    ///
    /// # Errors
    /// Returns an error when a shape cannot be changed independently.
    pub fn change_watermarks(
        &mut self,
        update: Option<&crate::shape::WatermarkUpdate>,
    ) -> Result<()> {
        self.inner_mut()?
            .change_watermarks(update)
            .map_err(Error::from)
    }

    /// Remove a main-story OLE field and release its unshared preview and storage.
    ///
    /// # Errors
    /// Returns an error if the field no longer refers to this storage or
    /// its removal would disturb tracked text or another anchor.
    pub fn remove_object_field(&mut self, start_cp: u32, storage_id: u32) -> Result<()> {
        self.inner_mut()?
            .remove_object(start_cp, storage_id)
            .map_err(Error::from)
    }

    /// Remove an object field at a story-relative character position in the
    /// body, header document, footnotes, endnotes or comments.
    ///
    /// # Errors
    /// Returns an error for text boxes, a missing storage or field, or a
    /// field that cannot be removed without disturbing another anchor.
    pub fn remove_story_object(
        &mut self,
        story: crate::FieldStory,
        start_cp: u32,
        storage_id: u32,
    ) -> Result<()> {
        self.inner_mut()?
            .remove_story_object(story, start_cp, storage_id)
            .map_err(Error::from)
    }

    /// Restore ordered comment ranges together during replay of a fresh document.
    ///
    /// # Errors
    ///
    /// Fails if the marks require separate position updates.
    #[doc(hidden)]
    pub fn restore_comments(
        &mut self,
        comments: &[(CpRange, body_text::CommentUpdate<'_>)],
    ) -> Result<()> {
        self.inner_mut()?
            .restore_comments(comments)
            .map_err(Error::from)
    }

    /// Add a comment on a main-story range and return its position in
    /// reference order. An empty range creates a point comment.
    ///
    /// # Errors
    ///
    /// Returns an error for a missing author, an unrepresentable field or an
    /// anchor inside a field or a reply chain.
    pub fn insert_comment(
        &mut self,
        range: CpRange,
        fields: body_text::CommentUpdate<'_>,
    ) -> Result<Position> {
        self.inner_mut()?
            .insert_comment(range, fields)
            .map(Position::new)
            .map_err(Error::from)
    }

    /// Change selected fields of a comment in reference order.
    ///
    /// # Errors
    ///
    /// Returns an error if the comment is absent or a field cannot be stored.
    pub fn set_comment(
        &mut self,
        index: Position,
        fields: body_text::CommentUpdate<'_>,
    ) -> Result<()> {
        self.inner_mut()?
            .set_comment(index.get(), fields)
            .map_err(Error::from)
    }

    /// Remove one comment in reference order, or all comments for `None`.
    ///
    /// # Errors
    ///
    /// Returns an error for an absent comment or an unsafe reference to remove.
    pub fn remove_comment(&mut self, index: Option<Position>) -> Result<()> {
        self.inner_mut()?
            .remove_comment(index.map(Position::get))
            .map_err(Error::from)
    }

    /// Accept or reject a selection from [`crate::Document::all_story_revisions`]
    /// in document order. All ranges refer to the same staged document.
    ///
    /// # Errors
    ///
    /// Returns an error for stale ranges or edits that would
    /// split a structural element or discard another change.
    pub fn dispose_revision_ranges(
        &mut self,
        selected: &[crate::Revision],
        action: body_text::RevisionDisposition,
    ) -> Result<()> {
        self.inner_mut()?
            .dispose_revision_ranges(selected, action)
            .map_err(Error::from)
    }

    /// Give a section a header or footer of its own. A first-page or
    /// even-page one also turns on different first pages in the section, or
    /// different odd and even pages in the document. Undo restores the exact
    /// package snapshot, as for every edit here.
    ///
    /// # Errors
    ///
    /// Returns a typed refusal when the section does not exist or already
    /// has one of that kind, and for values that cannot be encoded.
    pub fn add_header_footer(
        &mut self,
        section: Position,
        kind: HeaderFooterType,
        content: &StoryParagraph<'_>,
    ) -> Result<()> {
        self.inner_mut()?
            .add_header_footer(section, kind, content)
            .map_err(Error::from)
    }

    /// Remove a section's own header or footer. The section then shows the
    /// one of the section before it, if any.
    ///
    /// # Errors
    ///
    /// Returns a typed refusal when the section has none of its own, or
    /// when it holds a drawing or the end of an anchored range.
    pub fn remove_header_footer(
        &mut self,
        section: Position,
        kind: HeaderFooterType,
    ) -> Result<()> {
        self.inner_mut()?
            .remove_header_footer(section, kind)
            .map_err(Error::from)
    }

    /// Show a section's own header or footer on the pages of another kind.
    ///
    /// # Errors
    ///
    /// Returns a typed refusal when the section has none of its own, or has
    /// one of the new kind already.
    pub fn set_header_footer_kind(
        &mut self,
        section: Position,
        kind: HeaderFooterType,
        to: HeaderFooterType,
    ) -> Result<()> {
        self.inner_mut()?
            .set_header_footer_kind(section, kind, to)
            .map_err(Error::from)
    }

    /// Replace text inside one paragraph of the main story, a note, a
    /// header or a footer, given by its document character positions.
    ///
    /// # Errors
    ///
    /// Returns a typed refusal for another story, tracked text, part of a
    /// field, and text that anchors a note, a drawing or another range.
    pub fn replace_story_text(&mut self, range: CpRange, text: &str) -> Result<()> {
        self.inner_mut()?
            .replace_story_text(range.start(), range.end(), text)
            .map_err(Error::from)
    }

    /// Add a paragraph before or after the paragraph `beside` (text and
    /// mark) of a note, a header or a footer.
    ///
    /// # Errors
    ///
    /// Returns a typed refusal for another story, for a place after the mark
    /// that ends a header, and for values that cannot be encoded.
    pub fn insert_story_paragraph(
        &mut self,
        beside: CpRange,
        after: bool,
        content: &StoryParagraph<'_>,
    ) -> Result<()> {
        self.inner_mut()?
            .insert_story_paragraph((beside.start(), beside.end()), after, content)
            .map_err(Error::from)
    }

    /// Remove whole paragraphs of a note, a header or a footer.
    ///
    /// # Errors
    ///
    /// Returns a typed refusal for the only paragraph of the story, and for
    /// paragraphs with tracked text or an anchored note or drawing.
    pub fn remove_story_paragraphs(&mut self, range: CpRange) -> Result<()> {
        self.inner_mut()?
            .remove_story_paragraphs(range.start(), range.end())
            .map_err(Error::from)
    }

    /// Stage one direct character property on text of a header, a footer or
    /// a note, or on a body paragraph mark.
    ///
    /// # Errors
    ///
    /// Returns a typed refusal for another story, tracked text, stored text
    /// that other characters share, and a value that cannot be encoded.
    pub fn format_story_text(&mut self, range: CpRange, value: CharacterValue<'_>) -> Result<()> {
        self.inner_mut()?
            .format_story_text(range.start(), range.end(), value)
            .map_err(Error::from)
    }

    /// Set direct formatting of the paragraph whose text and mark `range`
    /// covers, in any story that this editor can change. A new style
    /// removes the previous direct formatting first.
    ///
    /// # Errors
    ///
    /// Returns a typed refusal for tracked text and for formatting that the
    /// paragraph shares with other text or cannot store.
    pub fn set_story_layout(
        &mut self,
        range: CpRange,
        style: Option<u16>,
        values: &[body_text::ParagraphValue],
    ) -> Result<()> {
        self.inner_mut()?
            .set_story_layout(range.start(), range.end().saturating_sub(1), style, values)
            .map_err(Error::from)
    }

    /// Insert a field before a character of the main story, a note, a
    /// header or a footer. It continues the formatting there, with `values`
    /// on top.
    ///
    /// # Errors
    ///
    /// Returns a typed refusal inside another field, beside tracked text,
    /// and for an empty instruction.
    pub fn insert_field(
        &mut self,
        at: u32,
        field: &FieldInsert,
        values: &[CharacterValue<'_>],
    ) -> Result<()> {
        self.inner_mut()?
            .insert_field(at, field, values)
            .map_err(Error::from)
    }

    /// Change the instruction, the result or both of the main-story field
    /// whose begin mark is at CP `start`. The new text has the formatting of
    /// the old one.
    ///
    /// # Errors
    ///
    /// Returns a typed refusal when no field begins there, when the changed
    /// part holds another field, and for tracked or structural text.
    pub fn set_field(
        &mut self,
        start: u32,
        instruction: Option<&str>,
        result: Option<&str>,
    ) -> Result<()> {
        self.inner_mut()?
            .set_field(start, instruction, result)
            .map_err(Error::from)
    }

    /// The document character positions of the text of an ordinary body
    /// paragraph, with the changes staged so far.
    ///
    /// # Errors
    ///
    /// Returns a typed refusal when the body has no such paragraph.
    pub fn body_paragraph_range(&mut self, position: Position) -> Result<CpRange> {
        let (start, end) = self.inner_mut()?.body_paragraph_range(position)?;
        Ok(CpRange { start, end })
    }

    /// Replace the entries of the main-story table of contents whose field
    /// begins at the document character position `start`.
    ///
    /// # Errors
    ///
    /// Returns a typed refusal when no field begins there, when the table is
    /// in a table cell or crosses a section, and when its result holds
    /// tracked text or the end of another range.
    pub fn set_contents(&mut self, start: u32, contents: &body_text::Contents<'_>) -> Result<()> {
        self.inner_mut()?
            .set_contents(start, contents)
            .map_err(Error::from)
    }

    /// Remove the paragraphs of the main-story table of contents whose field
    /// begins at the document character position `start`, and its title: a
    /// paragraph above it in the style `TOC Heading`.
    ///
    /// # Errors
    ///
    /// As for [`set_contents`](Self::set_contents).
    pub fn remove_contents(&mut self, start: u32) -> Result<()> {
        self.inner_mut()?
            .remove_contents(start)
            .map_err(Error::from)
    }

    /// Insert a picture before a document character position of the body,
    /// a cell, a header, a footer or a note. Crop edges are signed 16.16
    /// fractions of the source in left, top, right, bottom order.
    ///
    /// # Errors
    ///
    /// Returns a refusal when the insertion would split a field or an
    /// anchored range, or when the picture cannot be encoded.
    pub fn insert_inline_picture(
        &mut self,
        at: u32,
        picture: &crate::writer::Picture,
        alt: &str,
        crop: [i32; 4],
    ) -> Result<()> {
        self.inner_mut()?
            .insert_inline_picture(at, picture, alt, crop)
            .map_err(Error::from)
    }

    /// Change an inline picture at a document character position. Each
    /// dimension is in twips. Crop fractions are signed 16.16 values in
    /// left, top, right, bottom order. Omitted values stay unchanged.
    /// For a floating picture supply its shape ID and only alternative text.
    ///
    /// # Errors
    ///
    /// Refuses an object preview, a dependent drawing or invalid dimensions.
    pub fn update_picture(
        &mut self,
        cp: u32,
        shape_id: Option<u32>,
        extent: [Option<u16>; 2],
        alt: Option<&str>,
        crop: Option<[i32; 4]>,
        source: Option<&crate::writer::Picture>,
    ) -> Result<()> {
        self.inner_mut()?
            .update_picture(cp, shape_id, extent, alt, crop, source)
            .map_err(Error::from)
    }

    /// Move or copy an inline picture to another character position.
    /// Both positions address the text before the edit.
    ///
    /// # Errors
    ///
    /// Refuses a field, a tracked range or an object preview.
    pub fn place_inline_picture(&mut self, cp: u32, at: u32, copy: bool) -> Result<()> {
        self.inner_mut()?
            .transfer_picture(cp, None, Some(at), copy)
            .map_err(Error::from)
    }

    /// Remove one picture and its marker. Supply its shape ID for a
    /// floating picture.
    ///
    /// # Errors
    ///
    /// Refuses a dependent shape, field or tracked range.
    pub fn remove_picture(&mut self, cp: u32, shape_id: Option<u32>) -> Result<()> {
        self.inner_mut()?
            .transfer_picture(cp, shape_id, None, false)
            .map_err(Error::from)
    }

    /// Insert a manual break before the document character position `at` of
    /// the main story, a note, a header or a footer.
    ///
    /// # Errors
    ///
    /// Returns a typed refusal for a page or column break outside the body
    /// text and in a table.
    pub fn insert_break(&mut self, at: u32, kind: body_text::BreakKind) -> Result<()> {
        self.inner_mut()?
            .insert_break(at, kind)
            .map_err(Error::from)
    }

    /// Change the kind of the manual break at the document character position
    /// `at`.
    ///
    /// # Errors
    ///
    /// Returns a typed refusal when no manual break is there, and as for
    /// [`insert_break`](Self::insert_break).
    pub fn set_break(&mut self, at: u32, kind: body_text::BreakKind) -> Result<()> {
        self.inner_mut()?.set_break(at, kind).map_err(Error::from)
    }

    /// Remove the manual break at the document character position `at`.
    ///
    /// # Errors
    ///
    /// Returns a typed refusal when no manual break is there.
    pub fn remove_break(&mut self, at: u32) -> Result<()> {
        self.inner_mut()?.remove_break(at).map_err(Error::from)
    }

    /// Insert a footnote or an endnote, whose reference goes before the
    /// document character position `at` of the main story. Returns its place
    /// among the notes of its kind.
    ///
    /// # Errors
    ///
    /// Returns a typed refusal inside a field, at tracked text and for
    /// values that cannot be encoded.
    pub fn insert_note(
        &mut self,
        at: u32,
        endnote: bool,
        content: &StoryParagraph<'_>,
    ) -> Result<usize> {
        self.inner_mut()?
            .insert_note(at, endnote, content)
            .map_err(Error::from)
    }

    /// Remove a footnote or an endnote with its reference.
    ///
    /// # Errors
    ///
    /// Returns a typed refusal when there is no such note or its reference
    /// cannot be removed safely.
    pub fn remove_note(&mut self, index: Position, endnote: bool) -> Result<()> {
        self.inner_mut()?
            .remove_note(index.get(), endnote)
            .map_err(Error::from)
    }
}
