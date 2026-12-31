//! Insertion of consecutive slides. The shared identifiers, the masters and
//! the slide list are read and written once for all of them.
use super::{
    Error, ListChange, PackageError, Position, Refusal, Result, SlidePayload, StructuralChange,
    Transaction, blank, digest_slide_ids, layout, next_persist_id, next_slide_id, persisted_record,
    read_payload_u32, require_master, rewrite_slide_persist,
};
use crate::writer::spec::SlideLayoutType as Geometry;

/// A slide to insert with a native layout. Newlines separate paragraphs.
#[derive(Clone, Copy, Debug)]
pub struct NewSlide<'a> {
    /// The layout of the slide. A title slide uses a centered title and a
    /// subtitle.
    pub layout: Geometry,
    /// The native slide name, independent of the title.
    pub name: Option<&'a str>,
    /// Text of the title placeholder.
    pub title: Option<&'a str>,
    /// Text of the first body placeholder.
    pub body: Option<&'a str>,
    /// Whether the slide show skips the slide.
    pub hidden: bool,
}

/// Optional timing and local background of a newly inserted slide.
#[derive(Debug, Default, Clone, Copy)]
pub struct SlideSettings<'a> {
    /// Click and automatic advance. The default is click only.
    pub advance: Option<super::SlideAdvance>,
    /// Native transition effect and speed.
    pub transition: Option<super::SlideTransitionVisual>,
    /// Local solid, pattern or gradient fill.
    pub background: Option<&'a super::BackgroundEdit>,
}

impl Transaction {
    /// Insert slides one after the other from `position`. The slide that is
    /// refused is the last one taken from the iterator, unless all of them
    /// were accepted.
    pub(crate) fn insert_slides(
        &mut self,
        position: Position,
        slides: &mut dyn Iterator<Item = (NewSlide<'_>, SlideSettings<'_>)>,
    ) -> Result<()> {
        self.require_change_allowed()?;
        let count = self.slide_count();
        if position.get() > count {
            return Err(Error::Refused(Refusal::SlideNotFound { position }));
        }
        let present = self.document.slides()?;
        let neighbor = position
            .get()
            .checked_sub(1)
            .or_else(|| (count > 0).then_some(0))
            .map(|index| present[index].persist_id());
        let (mut master_id, mut scheme) = match neighbor {
            Some(persist_id) => match self.inserted_records.get(&persist_id) {
                Some(record) => blank::master_and_scheme(record)?,
                None => blank::master_and_scheme(&persisted_record(&self.working, persist_id)?)?,
            },
            None => {
                let master = self
                    .document
                    .masters()?
                    .first()
                    .copied()
                    .ok_or(Error::Refused(Refusal::MissingMasterDependency {
                        master_id: 0,
                    }))?;
                (master.master_id(), None)
            },
        };
        require_master(&self.document, master_id)?;
        let mut shapes = blank::Allocator::new(&self.working, &self.inserted_records)?;
        let mut templates = layout::outline::Templates::default();
        let mut payloads = Vec::new();
        for (slide, settings) in slides {
            let allocation = shapes.next()?;
            let mut record = blank::slide_record(master_id, scheme.clone(), allocation)?;
            if let Some(name) = slide.name {
                record = layout::named_slide(&record, name)?;
            }
            let mut payload = SlidePayload {
                group: blank::slide_list_group(),
                record,
                master_id,
                pictures: Vec::new(),
            };
            if slide.layout != Geometry::Blank || slide.title.is_some() || slide.body.is_some() {
                templates.populate(&self.working, &mut payload, allocation.spid_base, &slide)?;
            }
            if let Some(background) = settings.background {
                payload.record = background.on_new_slide(&payload.record, self.working.limits)?;
            }
            if slide.hidden || settings.advance.is_some() || settings.transition.is_some() {
                // A new slide starts with its 32-byte SlideAtom.
                let advance = settings
                    .advance
                    .unwrap_or_else(super::SlideAdvance::on_click);
                payload.record = super::elements::timed_slide(
                    &payload.record,
                    32,
                    advance,
                    settings.transition,
                    slide.hidden,
                )?;
            }
            // The next slide follows this one.
            (master_id, scheme) = blank::master_and_scheme(&payload.record)?;
            payloads.push(payload);
        }
        self.insert_payloads(position, payloads)
    }

    pub(super) fn insert_payloads(
        &mut self,
        position: Position,
        mut payloads: Vec<SlidePayload>,
    ) -> Result<()> {
        if payloads.is_empty() {
            return Ok(());
        }
        let mut first_persist =
            next_persist_id(&self.allocation_base, &self.working, &self.inserted_records)?;
        let last = u32::try_from(payloads.len() - 1).unwrap_or(u32::MAX);
        let mut next = next_slide_id(&self.document)?;
        let mut reserved = self.reserved_slide_ids(next)?;
        if let [payload] = payloads.as_slice()
            && !self
                .source
                .artifact
                .same_allocation(&self.allocation_base.artifact)
            && let Some(atom) = payload.group.first()
        {
            let persist = read_payload_u32(&atom.data, 0)?;
            if persist != 0 {
                let assigned = read_payload_u32(&atom.data, 12)?;
                if assigned < next
                    || self.inserted_records.contains_key(&persist)
                    || persist
                        < next_persist_id(
                            &self.allocation_base,
                            &self.allocation_base,
                            &self.inserted_records,
                        )?
                {
                    return Err(super::invalid_durable_patch(
                        "the copied slide IDs are already in use",
                    ));
                }
                first_persist = persist;
                next = assigned;
                // The copy's own notes page already points back to it.
                reserved.remove(&next);
            }
        }
        if first_persist.saturating_add(last) > 0x000f_ffff {
            return Err(PackageError::ResourceLimit("PPT slide IDs are exhausted".into()).into());
        }
        // A notes entry can survive deletion of its persisted page. Never
        // let an inserted slide take that reference, even transiently.
        let doc = &self.working.document;
        if let Some(index) = doc.structure().notes_list_child_index() {
            for entry in &doc.record().children[index].children {
                if (first_persist..=first_persist + last)
                    .contains(&read_payload_u32(&entry.data, 0)?)
                {
                    return Err(Error::Refused(Refusal::UnsupportedElement {
                        element: "drawing",
                        reason: "the new slide would reuse a persist ID referenced by a notes page",
                    }));
                }
            }
        }
        for (offset, payload) in (0..).zip(&mut payloads) {
            while reserved.contains(&next) {
                next += 1;
            }
            if next > 0x7fff_ffff {
                return Err(
                    PackageError::ResourceLimit("PPT slide IDs are exhausted".into()).into(),
                );
            }
            rewrite_slide_persist(&mut payload.group, first_persist + offset, next)?;
            next += 1;
        }
        let mut order = self
            .document
            .slides()?
            .iter()
            .map(|slide| slide.slide_id())
            .collect::<Vec<_>>();
        self.document.insert_slide_groups(
            position.get(),
            payloads
                .iter()
                .map(|payload| payload.group.clone())
                .collect(),
        )?;
        let mut before_order = digest_slide_ids(order.iter().copied());
        for (offset, payload) in (0..).zip(payloads) {
            let at = position.get() + offset as usize;
            order.insert(at, read_payload_u32(&payload.group[0].data, 12)?);
            let after_order = digest_slide_ids(order.iter().copied());
            self.inserted_records
                .insert(first_persist + offset, payload.record.clone());
            self.structural.push(StructuralChange::Insert(ListChange {
                position: Position::new(at),
                before_order,
                after_order,
                payload,
            }));
            before_order = after_order;
        }
        Ok(())
    }
}
