//! A title placeholder is a view over several independent records. Check
//! those records on the current persisted slide before editing its text.
use std::collections::{BTreeMap, BTreeSet};

use super::{
    DrawingShape, Error, Geometry, P, PlaceholderContext, Position, RecordType as T, Refusal,
    Result, Transaction, drawing, master_field, master_record, wire,
};
use crate::slide_order::{Snapshot, blank::find_nested, order, persisted_record, read_payload_u32};
use crate::text_edit::{Target, native_shape_id};
use crate::text_interaction::TextType;

impl crate::Slide<'_> {
    /// Whether the unique title stores its text directly in its textbox.
    ///
    /// An inline title has its own text without an outline reference.
    /// A missing or unresolved outline reference must still go through the
    /// native ownership checks when a write is requested.
    ///
    /// # Errors
    ///
    /// Returns the slide's shape or textbox parsing error.
    pub fn has_inline_title(&self) -> crate::package::Result<bool> {
        let Some((_, title)) = self.title_placeholder()? else {
            return Ok(false);
        };
        let Some(drawing) = self.officeart_drawing()? else {
            return Ok(false);
        };
        let id = native_shape_id(title);
        let mut matches = drawing.shapes().iter().filter(|shape| shape.id() == id);
        let Some(shape) = matches.next() else {
            return Ok(false);
        };
        if matches.next().is_some() {
            return Ok(false);
        }
        let Some(textbox) = crate::odraw::textbox(shape)? else {
            return Ok(false);
        };
        Ok(matches!(
            crate::odraw::textbox_text_records(
                textbox.data(),
                self.outline_text_bodies(),
                textbox.limits().max_records,
            )?,
            crate::odraw::TextRecords::Inline(_)
        ))
    }
}

fn ambiguous() -> Error {
    Error::Refused(Refusal::UnsupportedElement {
        element: "slide title",
        reason: "the title, master and text records do not identify one editable title. Repair the placeholders in PowerPoint",
    })
}

fn title_flags(shape: &DrawingShape<'_>) -> Result<u32> {
    order::placeholder(shape.bytes)?;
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
        if layout.placeholders[0] != P::CenterTitle as u8 {
            return Err(ambiguous());
        }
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
    let master = drawing(&bytes, context, snapshot.limits, &mut |shape| {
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
struct TextOwners {
    // cTexts is at most eight. Each index is a physical TextHeaderAtom
    // ordinal within this slide's SlideListWithText group.
    slots: [Option<P>; 8],
    inline_title: Option<TextType>,
    master_claims: BTreeMap<u32, usize>,
    text_ids: BTreeSet<u32>,
}

impl TextOwners {
    fn inspect(
        &mut self,
        shape: &DrawingShape<'_>,
        selected: bool,
        layout: &super::SlideLayout,
    ) -> Result<()> {
        if let Some((_, reference)) = master_field(shape.bytes)? {
            *self.master_claims.entry(reference).or_default() += 1;
        }
        // An ordinary shape can also carry a text ID or refer to the
        // title's master placeholder, even without a placeholder atom.
        match super::scalar_field(shape.bytes, 0x0080)? {
            None | Some((_, 0)) if selected => return Err(ambiguous()),
            Some((_, id)) if id != 0 && !self.text_ids.insert(id) => return Err(ambiguous()),
            _ => {},
        }
        let Some(textbox) = find_nested(shape.bytes, &[0xf00d])? else {
            return if selected { Err(ambiguous()) } else { Ok(()) };
        };
        if selected {
            order::text(wire::payload(textbox)?)?;
        }
        let mut reference = None;
        let mut inline = false;
        for record in wire::children(textbox)? {
            let record = record?;
            match T::from(wire::record_type(record)?) {
                T::OutlineTextRefAtom => {
                    if record.len() != 12 || record[..2] != [0, 0] || reference.is_some() {
                        return Err(ambiguous());
                    }
                    reference = Some(read_payload_u32(record, 8)? as usize);
                },
                T::TextRulerAtom => {},
                T::TextHeaderAtom => {
                    inline = true;
                    if record.len() != 12 || wire::record_version(record)? != 0 {
                        return Err(ambiguous());
                    }
                    let role =
                        TextType::parse(read_payload_u32(record, 8)?).map_err(|_| ambiguous())?;
                    if selected {
                        self.inline_title = Some(role);
                    } else if matches!(role, TextType::Title | TextType::CenterTitle) {
                        return Err(ambiguous());
                    }
                },
                _ => inline = true,
            }
        }
        if let Some(index) = reference {
            let placeholder = shape.placeholder.ok_or_else(ambiguous)?;
            let owner = self.slots.get_mut(index).ok_or_else(ambiguous)?;
            let pos = if index == 1
                && matches!(
                    layout.geometry,
                    Geometry::TwoRowsColumn | Geometry::TwoColumnsRow
                ) {
                3
            } else {
                index
            };
            // Even two different references can be swapped. Bind each one
            // to its physical placeholder slot, regardless of drawing order.
            if inline
                || selected != (index == 0)
                || shape.depth != 2
                || if layout.placeholders[pos] == placeholder.kind as u8 {
                    usize::try_from(placeholder.position).ok() != Some(pos)
                } else {
                    placeholder.position != -1
                }
                || owner.replace(placeholder.kind).is_some()
            {
                return Err(ambiguous());
            }
        } else if selected && self.inline_title.is_none() {
            return Err(ambiguous());
        }
        Ok(())
    }

    fn verify(&self, slide: &crate::Slide<'_>, declared: u32, kind: P, master: u32) -> Result<()> {
        let expected = super::outline::title_role(kind);
        // The slide reader retains these in physical header order, not in
        // recInstance order. Check the entire group against cTexts.
        let bodies = slide.outline_text_bodies();
        if self.master_claims.get(&master) != Some(&1)
            || !slide.outline_text_refs().is_empty()
            || bodies.len() != declared as usize
            || bodies.len() > self.slots.len()
            || self.slots[bodies.len()..].iter().any(Option::is_some)
        {
            return Err(ambiguous());
        }
        if let Some(role) = self.inline_title {
            return if role == expected && bodies.is_empty() {
                Ok(())
            } else {
                Err(ambiguous())
            };
        }
        if self.slots[0] != Some(kind) {
            return Err(ambiguous());
        }
        for (ordinal, body) in bodies.iter().enumerate() {
            if usize::from(body.text_header_instance()) != ordinal {
                return Err(ambiguous());
            }
            let role = body.text_type();
            let agrees = match (ordinal, self.slots[ordinal]) {
                (0, Some(_)) => role == expected,
                (_, Some(P::SubTitle)) => role == TextType::CenterBody,
                (_, Some(P::Body | P::VerticalBody)) => matches!(
                    role,
                    TextType::Body | TextType::HalfBody | TextType::QuarterBody
                ),
                // A deleted body or an object can leave an empty header.
                // The title edit preserves every later outline record.
                (_, None) if role == TextType::Body => body.text()?.is_empty(),
                // Deleting the subtitle can leave its empty header and formatting.
                (1, None) if kind == P::CenterTitle => {
                    role == TextType::CenterBody && vacant(body)?
                },
                _ => false,
            };
            if !agrees {
                return Err(ambiguous());
            }
        }
        Ok(())
    }
}

pub(super) fn vacant(body: &crate::OutlineTextBody) -> Result<bool> {
    for record in wire::sequence(body.records())? {
        if matches!(
            T::from(wire::record_type(record)?),
            T::TextBytesAtom | T::TextCharsAtom
        ) && !wire::payload(record)?.is_empty()
        {
            return Ok(false);
        }
    }
    Ok(true)
}

// Some writers leave all hints empty on a slide with no outline.
// Use the layout's default slots for placement without changing its SlideAtom.
fn title_layout(slide: &crate::Slide<'_>) -> Result<super::SlideLayout> {
    let mut layout = slide.layout().ok_or_else(ambiguous)?;
    if layout.placeholders == [0; 8] && slide.outline_text_bodies().is_empty() {
        layout.placeholders = super::hints(layout.geometry, &[0; 8])?;
    }
    Ok(layout)
}

fn check_owner(
    snapshot: &Snapshot,
    slide: &crate::Slide<'_>,
    id: u32,
    declared: u32,
    unchanged: bool,
) -> Result<()> {
    let layout = title_layout(slide)?;
    // Some producers pair a normal title with a subtitle.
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
    if wire::record_type(wire::payload(&bytes)?)? != T::SlideAtom.as_u16() {
        return Err(ambiguous());
    }
    let mut text = TextOwners::default();
    let mut title = None;
    drawing(
        &bytes,
        PlaceholderContext::PresentationSlide,
        snapshot.limits,
        &mut |shape| {
            text.inspect(&shape, shape.id == id, &layout)?;
            let Some(placeholder) = shape.placeholder else {
                return Ok(());
            };
            if matches!(
                placeholder.kind,
                P::Title | P::CenterTitle | P::VerticalTitle
            ) {
                let slot = layout.placeholders[0];
                let positioned = if text.inline_title.is_some() || slot != placeholder.kind as u8 {
                    placeholder.position == -1
                } else {
                    placeholder.position == 0
                };
                if shape.id != id || !positioned || title.is_some() {
                    return Err(ambiguous());
                }
                let flags = title_flags(&shape)?;
                let (_, reference) = master_field(shape.bytes)?.ok_or_else(ambiguous)?;
                if flags & 0x20 == 0 || reference == 0 {
                    return Err(ambiguous());
                }
                if !unchanged {
                    // Only a visible, anchored rectangle or text box can
                    // be treated as the slide's displayed title.
                    let sp = find_nested(shape.bytes, &[0xf00a])?.ok_or_else(ambiguous)?;
                    if !matches!(wire::record_instance(sp)?, 1 | 202)
                        || flags & 0x200 == 0
                        || find_nested(shape.bytes, &[0xf010])?.is_none()
                        || super::scalar_field(shape.bytes, 0x03bf)?
                            .is_some_and(|(_, v)| v & 0x20002 == 0x20002)
                    {
                        return Err(ambiguous());
                    }
                }
                title = Some((placeholder.kind, reference));
            }
            Ok(())
        },
    )?;
    let (kind, reference) = title.ok_or_else(ambiguous)?;
    text.verify(slide, declared, kind, reference)?;
    check_master(snapshot, layout, reference)
}

fn exact_text<'a>(shape: &'a crate::shapes::ShapeEnum<'_>) -> Option<&'a str> {
    match shape {
        crate::shapes::ShapeEnum::Placeholder(p) => Some(p.untrimmed_text()),
        _ => None,
    }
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
        order::outline(&self.working, original)?;
        let mut reader = self.working_presentation()?;
        let mut slide = reader.slide_at(original)?.ok_or_else(ambiguous)?;
        let existing = slide.title_placeholder()?;
        // PowerPoint saves line breaks in a title as vertical tabs. Preserve
        // the original encoding when reapplying an existing title.
        let original_text = existing.and_then(|(_, shape)| exact_text(shape));
        let title = if original_text == Some(title) {
            std::borrow::Cow::Borrowed(title)
        } else {
            super::outline::breaks(title, '\u{b}')
        };
        if original_text != Some(title.as_ref())
            && (title.is_empty()
                || title
                    .chars()
                    .any(|c| c.is_control() && !matches!(c, '\r' | '\t' | '\u{b}')))
        {
            return Err(Error::Refused(Refusal::InvalidElementValue {
                element: "title",
                reason: "use a nonempty title with line breaks or tabs and no other control characters. To clear the title, set text= on its shape",
            }));
        }
        if existing.is_none() {
            if self.dual_text_only {
                return Err(Error::Refused(Refusal::DualFormatSource));
            }
            let layout = title_layout(&slide)?;
            let inline = match slide.outline_text_bodies().first() {
                Some(body) => {
                    let kind = P::try_from(layout.placeholders[0]).map_err(|_| ambiguous())?;
                    if !matches!(kind, P::Title | P::CenterTitle | P::VerticalTitle)
                        || body.text_type() != super::outline::title_role(kind)
                        || !vacant(body)?
                    {
                        return Err(ambiguous());
                    }
                    None
                },
                None => Some(title.as_ref()),
            };
            super::outline::restore_title(self, position, layout, inline)?;
            drop(slide);
            reader = self.working_presentation()?;
            slide = reader.slide_at(original)?.ok_or_else(ambiguous)?;
        }
        let (index, shape) = slide.title_placeholder()?.ok_or_else(ambiguous)?;
        let id = native_shape_id(shape);
        if slide.persist_id() != persist || shape.source_index() != Some(index) {
            return Err(ambiguous());
        }
        let entry = self.working.document.slides()[original];
        if entry.slide_id() != slide.slide_id() {
            return Err(ambiguous());
        }
        let unchanged = exact_text(shape) == Some(title.as_ref());
        check_owner(&self.working, &slide, id, entry.text_count(), unchanged)?;
        if let Some(body) = slide.outline_text_bodies().first() {
            crate::text_edit::check_title_size(body, &title)?;
        }
        reader.shared_shape_text_runs(original, id)?;
        if unchanged {
            return Ok(());
        }
        self.set_shape_text(Target::new(position, Position::new(index)), title.as_ref())?;
        let updated = self.working_presentation()?;
        let page = updated.slide_at(original)?.ok_or_else(ambiguous)?;
        let changed = page.shapes()?.get(index).ok_or_else(ambiguous)?;
        if page.persist_id() != persist
            || native_shape_id(changed) != id
            || exact_text(changed) != Some(title.as_ref())
            || page.outline_text_bodies().get(1..) != slide.outline_text_bodies().get(1..)
        {
            return Err(ambiguous());
        }
        Ok(())
    }
}
