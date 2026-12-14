//! A title placeholder is a view over several independent records. Check
//! those records on the current persisted slide before editing its text.
use std::collections::BTreeMap;

use super::{
    DrawingShape, Error, Geometry, P, PlaceholderContext, Position, RecordType as T, Refusal,
    Result, Transaction, drawing, master_field, master_record, wire,
};
use crate::slide_order::{Snapshot, blank::find_nested, persisted_record, read_payload_u32};
use crate::text_edit::{Target, native_shape_id};

fn ambiguous() -> Error {
    Error::Refused(Refusal::UnsupportedElement {
        element: "slide title",
        reason: "the slide needs one editable title with a matching layout slot, master shape and exclusive text body",
    })
}

fn title_flags(shape: &DrawingShape<'_>) -> Result<u32> {
    let sp = find_nested(shape.bytes, &[0xf00a])?.ok_or_else(ambiguous)?;
    let flags = read_payload_u32(sp, 12)?;
    // Reject deleted shapes, groups, their members, the patriarch and
    // the background. Only direct siblings of the patriarch are eligible.
    if shape.depth != 2 || wire::record_version(sp)? != 2 || flags & (1 | 2 | 4 | 8 | 0x400) != 0 {
        return Err(ambiguous());
    }
    Ok(flags)
}

fn check_master(snapshot: &Snapshot, layout: super::SlideLayout, reference: u32) -> Result<()> {
    let (bytes, context) = master_record(
        snapshot,
        layout.master_id,
        layout.geometry == Geometry::TitleSlide,
    )?;
    let atom = find_nested(&bytes, &[T::SlideAtom.as_u16()])?.ok_or_else(ambiguous)?;
    let role = if context == PlaceholderContext::TitleMaster {
        // A title master itself has a main master. Do not accept a
        // dangling or circular master chain.
        master_record(snapshot, read_payload_u32(atom, 20)?, false)?;
        P::MasterCenterTitle
    } else {
        P::MasterTitle
    };
    if atom[12] != role as u8 {
        return Err(ambiguous());
    }
    let master = drawing(&bytes, context, snapshot.limits, |shape| {
        if shape.id == reference {
            title_flags(&shape)?;
            let ph = shape.placeholder.ok_or_else(ambiguous)?;
            if ph.kind != role || ph.position != 0 {
                return Err(ambiguous());
            }
        } else if shape.placeholder.is_some_and(|p| {
            // A footer, date or page number can use zero independently
            // of the layout's title and body slots.
            p.position == 0
                && matches!(
                    p.kind,
                    P::MasterTitle | P::MasterCenterTitle | P::MasterBody | P::MasterSubTitle
                )
        }) {
            return Err(ambiguous());
        }
        Ok(())
    })?;
    if master.roles[role as usize] != Some(reference) {
        return Err(ambiguous());
    }
    Ok(())
}

#[derive(Default)]
struct TextOwner {
    inline: Option<u32>,
    outline: Option<usize>,
    references: BTreeMap<usize, usize>,
}

impl TextOwner {
    fn inspect(&mut self, shape: &DrawingShape<'_>, selected: bool) -> Result<()> {
        // A group member can refer to the same outline body as a top-level
        // placeholder. Count references in every physical ClientTextbox.
        let Some(textbox) = find_nested(shape.bytes, &[0xf00d])? else {
            return if selected { Err(ambiguous()) } else { Ok(()) };
        };
        let mut inline = false;
        for record in wire::children(textbox)? {
            let record = record?;
            let kind = T::from(wire::record_type(record)?);
            if kind == T::OutlineTextRefAtom {
                if record.len() != 12 || record[..2] != [0, 0] {
                    return Err(ambiguous());
                }
                let index = read_payload_u32(record, 8)? as usize;
                *self.references.entry(index).or_default() += 1;
                if selected && self.outline.replace(index).is_some() {
                    return Err(ambiguous());
                }
            } else if selected && kind != T::TextRulerAtom {
                inline = true;
                if kind == T::TextHeaderAtom
                    && (record.len() != 12
                        || record[..2] != [0, 0]
                        || self.inline.replace(read_payload_u32(record, 8)?).is_some())
                {
                    return Err(ambiguous());
                }
            }
        }
        if selected && inline && self.outline.is_some() {
            return Err(ambiguous());
        }
        Ok(())
    }

    fn verify(&self, slide: &crate::Slide<'_>, kind: P) -> Result<()> {
        let role = match (self.inline, self.outline) {
            (Some(role), None) => role,
            (None, Some(index)) if self.references.get(&index) == Some(&1) => {
                let body = slide
                    .outline_text_bodies()
                    .get(index)
                    .ok_or_else(ambiguous)?;
                if body.text_header_instance() != 0 {
                    return Err(ambiguous());
                }
                body.text_type().value()
            },
            _ => return Err(ambiguous()),
        };
        let expected = if kind == P::CenterTitle {
            crate::text_interaction::TextType::CenterTitle
        } else {
            crate::text_interaction::TextType::Title
        };
        if expected.value() != role {
            return Err(ambiguous());
        }
        Ok(())
    }
}

fn check_owner(snapshot: &Snapshot, slide: &crate::Slide<'_>, id: u32) -> Result<()> {
    let layout = slide.layout().ok_or_else(ambiguous)?;
    // Some producers pair a normal title with a subtitle, or put inline
    // placeholders on a blank layout with no assigned slots. A missing
    // slot is only consistent in the latter case and never for an outline.
    let unslotted = layout.geometry == Geometry::Blank && layout.placeholders == [0; 8];
    let title_and_subtitle = layout.geometry == Geometry::TitleSlide
        && layout.placeholders == [P::Title as u8, P::SubTitle as u8, 0, 0, 0, 0, 0, 0];
    if !(layout
        .geometry
        .accepts_slide_placeholders(&layout.placeholders)
        || title_and_subtitle)
        || !slide.tolerance_report()?.is_clean()
    {
        return Err(ambiguous());
    }
    let bytes = persisted_record(snapshot, slide.persist_id())?;
    let mut text = TextOwner::default();
    let mut title = None;
    let placeholders = drawing(
        &bytes,
        PlaceholderContext::PresentationSlide,
        snapshot.limits,
        |shape| {
            text.inspect(&shape, shape.id == id)?;
            let Some(placeholder) = shape.placeholder else {
                return Ok(());
            };
            if matches!(
                placeholder.kind,
                P::Title | P::CenterTitle | P::VerticalTitle
            ) {
                let matches_slot = if unslotted {
                    placeholder.position == -1 && text.outline.is_none()
                } else {
                    placeholder.position == 0 && layout.placeholders[0] == placeholder.kind as u8
                };
                if shape.id != id || !matches_slot || title.is_some() {
                    return Err(ambiguous());
                }
                let flags = title_flags(&shape)?;
                let (_, reference) = master_field(shape.bytes)?.ok_or_else(ambiguous)?;
                if flags & 0x20 == 0 || reference == 0 {
                    return Err(ambiguous());
                }
                title = Some((placeholder.kind, reference));
            }
            Ok(())
        },
    )?;
    if unslotted && placeholders.occupied != [0; 8] {
        return Err(ambiguous());
    }
    let (kind, reference) = title.ok_or_else(ambiguous)?;
    text.verify(slide, kind)?;
    check_master(snapshot, layout, reference)
}

impl Transaction {
    pub(crate) fn set_slide_title(&mut self, position: Position, title: &str) -> Result<()> {
        self.require_position(position)?;
        let persist = self.document.slides()?[position.get()].persist_id();
        let original = self
            .working
            .document
            .slides()
            .iter()
            .position(|s| s.persist_id() == persist)
            .ok_or(Error::Refused(Refusal::UncommittedSlideDependency))?;
        let reader = self.working_presentation()?;
        let slide = reader.slide_at(original)?.ok_or_else(ambiguous)?;
        let (index, shape) = slide.title_placeholder()?.ok_or_else(ambiguous)?;
        let id = native_shape_id(shape);
        if slide.persist_id() != persist || shape.source_index() != Some(index) {
            return Err(ambiguous());
        }
        check_owner(&self.working, &slide, id)?;
        reader.shared_shape_text_runs(original, id)?;
        if shape.text()? == title {
            return Ok(());
        }
        if title.trim() != title || title.is_empty() || title.chars().any(char::is_control) {
            return Err(Error::Refused(Refusal::InvalidElementValue {
                element: "slide title",
                reason: "use a nonempty single line without surrounding whitespace",
            }));
        }
        self.set_shape_text(Target::new(position, Position::new(index)), title)?;
        let updated = self.working_presentation()?;
        let page = updated.slide_at(original)?.ok_or_else(ambiguous)?;
        let changed = page.shapes()?.get(index).ok_or_else(ambiguous)?;
        if page.persist_id() != persist
            || native_shape_id(changed) != id
            || changed.text()? != title
        {
            return Err(ambiguous());
        }
        Ok(())
    }
}
