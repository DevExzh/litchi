//! The place of a body paragraph in the native editor.
//!
//! `/body/p[N]` counts a section break that stands alone before a table. The
//! native editor counts only paragraphs that end in a paragraph mark, so the
//! two numbers differ behind such a break. A [`Slot`] is the native number.
//! It comes from [`Doc::slot`] or [`Doc::new_paragraph`] alone, and
//! [`BodyEdit`] takes no other number for a body paragraph.

use super::super::{Doc, Nav};
use crate::error::{Code, Error, Result};
use crate::placement::Placement;
use litchi_core::{FileFormat, Position};
use litchi_doc::body_text::{
    self, CharacterProperty, CharacterValue, HyperlinkInsert, ParagraphValue, SectionValue,
};
use litchi_doc::package::edit::Result as NativeResult;
use litchi_doc::parts::pap::TabStop;
use std::ops::{Deref, DerefMut};

#[derive(Debug, Clone, Copy, PartialEq, Eq, PartialOrd, Ord)]
pub(in crate::format::doc) struct Slot(Position);

impl Slot {
    /// The whole paragraph.
    pub(in crate::format::doc) const fn text(self) -> TextTarget {
        TextTarget(body_text::TextTarget::body_paragraph(self.0))
    }

    /// A UTF-16 range of the paragraph.
    pub(in crate::format::doc) const fn span(self, start: u32, end: u32) -> TextTarget {
        TextTarget(body_text::TextTarget::BodySpan {
            paragraph: self.0,
            start,
            end,
        })
    }

    /// A bookmark on the paragraph, as a table of contents takes it.
    pub(in crate::format::doc) const fn bookmark(self, name: String) -> (Position, String) {
        (self.0, name)
    }

    /// The paragraph behind this one, after an insertion at this place.
    pub(in crate::format::doc) const fn next(self) -> Self {
        Self(Position::new(self.0.get() + 1))
    }
}

/// Text that the native editor changes: of a [`Slot`], or of a field.
#[derive(Debug, Clone, Copy)]
pub(in crate::format::doc) struct TextTarget(body_text::TextTarget);

impl TextTarget {
    pub(in crate::format::doc) const fn field(start: u32, part: body_text::FieldPart) -> Self {
        Self(body_text::TextTarget::Field { start, part })
    }

    /// The result of the field with the number `index`.
    pub(in crate::format::doc) const fn field_result(index: usize) -> Self {
        Self(body_text::TextTarget::FieldResult(Position::new(index)))
    }
}

/// Where a paragraph moves: beside another one that stays in its place.
#[derive(Clone, Copy)]
pub(in crate::format::doc) enum Beside {
    Before(Slot),
    Behind(Slot),
}

/// Where new body paragraphs go.
#[derive(Clone, Copy)]
pub(in crate::format::doc) struct NewParagraph {
    /// The number of the first new paragraph in the view.
    pub(in crate::format::doc) view: Position,
    /// The first new paragraph, once it is inserted.
    pub(in crate::format::doc) slot: Slot,
    /// It takes the empty paragraph that a section break leaves at the end.
    fills: bool,
}

impl Doc {
    /// The place of the paragraph with the number `view`. A section break
    /// that stands alone before a table has none.
    pub(in crate::format::doc) fn slot(&self, view: Position) -> Result<Slot> {
        self.reader()?
            .body_edit_position(view)?
            .map(Slot)
            .ok_or_else(|| {
                Error::new(
                    Code::UnsupportedCapability,
                    "a section break directly before a table is a DOC paragraph that cannot be edited",
                )
                .with_format(FileFormat::Doc)
            })
    }

    /// The place of new paragraphs, the first of which begins with `text`.
    pub(in crate::format::doc) fn new_paragraph(
        &self,
        placement: Option<&Placement<'_>>,
        text: &str,
    ) -> Result<NewParagraph> {
        let count = self.body_paragraph_count()?;
        let view = super::add_position(&Nav::new(self), count, placement)?;
        self.new_paragraph_at(view, count, text)
    }

    pub(in crate::format::doc) fn new_paragraph_at(
        &self,
        view: usize,
        count: usize,
        text: &str,
    ) -> Result<NewParagraph> {
        if view != count || count == 0 {
            let view = Position::new(view);
            return Ok(NewParagraph {
                view,
                slot: if count == 0 {
                    Slot(view)
                } else {
                    self.slot(view)?
                },
                fills: false,
            });
        }
        let last = Position::new(view - 1);
        let slot = self.slot(last)?;
        Ok(if self.fills_section(text)? {
            NewParagraph {
                view: last,
                slot,
                fills: true,
            }
        } else {
            NewParagraph {
                view: Position::new(view),
                slot: slot.next(),
                fills: false,
            }
        })
    }
}

/// A native edit that addresses body paragraphs by [`Slot`].
pub(in crate::format::doc) struct BodyEdit(litchi_doc::Edit<'static>);

impl Deref for BodyEdit {
    type Target = litchi_doc::Edit<'static>;

    fn deref(&self) -> &Self::Target {
        &self.0
    }
}

impl DerefMut for BodyEdit {
    fn deref_mut(&mut self) -> &mut Self::Target {
        &mut self.0
    }
}

// Each method hides the native one of its name, which takes a bare number.
impl BodyEdit {
    pub(in crate::format::doc) const fn new(edit: litchi_doc::Edit<'static>) -> Self {
        Self(edit)
    }

    pub(in crate::format::doc) fn into_native(self) -> litchi_doc::Edit<'static> {
        self.0
    }

    /// Insert consecutive paragraphs. All of them are staged or none.
    pub(in crate::format::doc) fn insert_paragraphs(
        &mut self,
        place: NewParagraph,
        paragraphs: &[impl AsRef<str>],
    ) -> NativeResult<()> {
        let at = if place.fills {
            place.slot.next()
        } else {
            place.slot
        };
        self.0.insert_paragraphs(at.0, paragraphs)?;
        if place.fills {
            self.0.remove_paragraph(place.slot.0)?;
        }
        Ok(())
    }

    pub(in crate::format::doc) fn insert_paragraph(
        &mut self,
        place: NewParagraph,
        text: &str,
    ) -> NativeResult<()> {
        self.insert_paragraphs(place, &[text])
    }

    pub(in crate::format::doc) fn insert_table(
        &mut self,
        before: Option<Slot>,
        rows: usize,
        columns: usize,
        data: &[Vec<&str>],
        values: &[body_text::TableValue],
    ) -> NativeResult<()> {
        self.0
            .insert_table(before.map(|slot| slot.0), rows, columns, data, values)
    }

    pub(in crate::format::doc) fn remove_paragraph(&mut self, slot: Slot) -> NativeResult<()> {
        self.0.remove_paragraph(slot.0)
    }

    pub(in crate::format::doc) fn move_paragraph(
        &mut self,
        from: Slot,
        to: Beside,
    ) -> NativeResult<()> {
        let (anchor, behind) = match to {
            Beside::Before(anchor) => (anchor, false),
            Beside::Behind(anchor) => (anchor, true),
        };
        self.0.move_paragraph_beside(from.0, anchor.0, behind)
    }

    pub(in crate::format::doc) fn swap_paragraphs(
        &mut self,
        first: Slot,
        second: Slot,
    ) -> NativeResult<()> {
        self.0.swap_paragraphs(first.0, second.0)
    }

    pub(in crate::format::doc) fn replace_displayed_paragraph(
        &mut self,
        slot: Slot,
        text: &str,
    ) -> NativeResult<()> {
        self.0.replace_displayed_paragraph(slot.0, text)
    }

    pub(in crate::format::doc) fn replace_text(
        &mut self,
        target: TextTarget,
        text: &str,
    ) -> NativeResult<()> {
        self.0.replace_text(target.0, text)
    }

    pub(in crate::format::doc) fn insert_run(
        &mut self,
        slot: Slot,
        offset: u32,
        text: &str,
    ) -> NativeResult<()> {
        self.0.insert_run(slot.0, offset, text)
    }

    pub(in crate::format::doc) fn set_character_property(
        &mut self,
        target: TextTarget,
        property: CharacterProperty,
        enabled: bool,
    ) -> NativeResult<()> {
        self.0.set_character_property(target.0, property, enabled)
    }

    pub(in crate::format::doc) fn set_character_value(
        &mut self,
        target: TextTarget,
        value: CharacterValue<'_>,
    ) -> NativeResult<()> {
        self.0.set_character_value(target.0, value)
    }

    pub(in crate::format::doc) fn stage_character_value(
        &mut self,
        target: TextTarget,
        value: CharacterValue<'_>,
    ) -> NativeResult<()> {
        self.0.stage_character_value(target.0, value)
    }

    pub(in crate::format::doc) fn stage_explicit_run_effect(
        &mut self,
        target: TextTarget,
        value: CharacterValue<'_>,
    ) -> NativeResult<()> {
        self.0.stage_explicit_run_effect(target.0, value)
    }

    pub(in crate::format::doc) fn set_paragraph_style(
        &mut self,
        slot: Slot,
        istd: u16,
    ) -> NativeResult<()> {
        self.0.set_paragraph_style(slot.0, istd)
    }

    pub(in crate::format::doc) fn set_paragraph_values(
        &mut self,
        slot: Slot,
        values: &[ParagraphValue],
    ) -> NativeResult<()> {
        self.0.set_paragraph_values(slot.0, values)
    }

    pub(in crate::format::doc) fn set_paragraph_values_with_style(
        &mut self,
        slot: Slot,
        istd: u16,
        values: &[ParagraphValue],
    ) -> NativeResult<()> {
        self.0.set_paragraph_values_with_style(slot.0, istd, values)
    }

    pub(in crate::format::doc) fn paragraph_tabs(
        &mut self,
        slot: Slot,
    ) -> NativeResult<Vec<TabStop>> {
        self.0.paragraph_tabs(slot.0)
    }

    pub(in crate::format::doc) fn set_paragraph_tabs(
        &mut self,
        slot: Slot,
        stops: &[TabStop],
    ) -> NativeResult<()> {
        self.0.set_paragraph_tabs(slot.0, stops)
    }

    pub(in crate::format::doc) fn insert_hyperlink(
        &mut self,
        slot: Slot,
        offset: u32,
        link: &HyperlinkInsert,
    ) -> NativeResult<()> {
        self.0.insert_hyperlink(slot.0, offset, link)
    }

    #[cfg(feature = "equation")]
    pub(in crate::format::doc) fn insert_equation(
        &mut self,
        slot: Slot,
        offset: u32,
        kind: litchi_doc::EquationKind,
        content: &litchi_doc::EquationContent,
    ) -> NativeResult<u32> {
        self.0.insert_equation(slot.0, offset, kind, content)
    }

    pub(in crate::format::doc) fn add_bookmark(
        &mut self,
        name: &str,
        slot: Slot,
        start: u32,
        end: u32,
    ) -> NativeResult<()> {
        self.0.add_bookmark(name, slot.0, start, end)
    }

    pub(in crate::format::doc) fn split_section(
        &mut self,
        slot: Slot,
        values: &[SectionValue],
    ) -> NativeResult<Position> {
        self.0.split_section(slot.0, values)
    }

    pub(in crate::format::doc) fn body_paragraph_range(
        &mut self,
        slot: Slot,
    ) -> NativeResult<litchi_doc::CpRange> {
        self.0.body_paragraph_range(slot.0)
    }
}

/// [`litchi_doc::package::edit::ParagraphLayouts`] addressed by [`Slot`].
pub(in crate::format::doc) struct ParagraphLayouts {
    layouts: litchi_doc::package::edit::ParagraphLayouts,
}

impl ParagraphLayouts {
    pub(in crate::format::doc) fn new(edit: BodyEdit) -> Self {
        Self {
            layouts: litchi_doc::package::edit::ParagraphLayouts::new(edit.0),
        }
    }

    pub(in crate::format::doc) fn source_len(&mut self) -> NativeResult<usize> {
        self.layouts.source_len()
    }

    pub(in crate::format::doc) fn set(
        &mut self,
        slot: Slot,
        style: Option<u16>,
        values: &[ParagraphValue],
    ) -> NativeResult<bool> {
        match style {
            Some(_) => self.layouts.set_with_style(slot.0, style, values),
            None => self.layouts.set(slot.0, values),
        }
    }

    pub(in crate::format::doc) fn replace_displayed_paragraph(
        &mut self,
        slot: Slot,
        text: &str,
    ) -> NativeResult<()> {
        self.layouts
            .edit_mut()?
            .replace_displayed_paragraph(slot.0, text)
    }

    pub(in crate::format::doc) fn set_character_property(
        &mut self,
        target: TextTarget,
        property: CharacterProperty,
        enabled: bool,
    ) -> NativeResult<()> {
        self.layouts
            .edit_mut()?
            .set_character_property(target.0, property, enabled)
    }

    pub(in crate::format::doc) fn finish(self) -> NativeResult<litchi_doc::Edit<'static>> {
        self.layouts.finish()
    }
}
