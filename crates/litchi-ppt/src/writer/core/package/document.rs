//! Document container, persist IDs and drawing resources for the PPT writer.

use super::super::codec::build_writer_sound_collection;
use super::super::model::WritableSlide;
use super::{Builder, PersistPtrBuilder, RecordBuilder, WriteError, record_type, wire_index};
use crate::writer::records::{
    create_document_atom_with_font_embedding, create_end_document,
    create_slide_list_with_text_master, wrap_dgg_into_ppdrawing_group,
};

pub(super) struct Plan<'a> {
    pub(super) doc_container: RecordBuilder,
    pub(super) persist_builder: PersistPtrBuilder,
    pub(super) doc_persist_id: u32,
    pub(super) master_persist_ids: Vec<u32>,
    pub(super) slide_persist_ids: Vec<u32>,
    pub(super) notes_persist_ids: Vec<Option<u32>>,
    pub(super) vba_persist_id: Option<u32>,
    pub(super) slide_count: u32,
    pub(super) chart_plans: Vec<crate::writer::chart::ChartPlan>,
    pub(super) ole_plans: Vec<crate::writer::chart::OlePlan>,
    pub(super) media_plans: Vec<super::super::model::MediaPlan>,
    pub(super) sound_id_mapping: std::collections::HashMap<u32, u32>,
    pub(super) picture_store: Option<litchi_odraw::image::builder::StoreBuilder<'a>>,
    pub(super) header_footers: super::super::model::SerializedHeaderFooters,
}

impl Builder {
    pub(super) fn document_plan(&self) -> Result<Plan<'_>, WriteError> {
        let font_plan = self.font_publication_plan()?;
        let modify_password_atom = self.build_modify_password_atom()?;
        let header_footers = self.serialize_header_footers()?;
        let mut persist_builder = PersistPtrBuilder::new();

        let doc_persist_id = persist_builder.allocate_id();
        persist_builder.set_offset(doc_persist_id, 0);
        let master_count = self.master_count.max(1);
        let master_persist_ids: Vec<u32> = (0..master_count)
            .map(|_| persist_builder.allocate_id())
            .collect();
        let vba_persist_id = self
            .vba_project
            .as_ref()
            .map(|_| persist_builder.allocate_id());

        let mut doc_container = RecordBuilder::new(0x0F, 0, record_type::DOCUMENT);

        let slide_count = wire_index(self.slides.len())?;
        let doc_atom = create_document_atom_with_font_embedding(
            self.slide_width.cast_unsigned(),
            self.slide_height.cast_unsigned(),
            slide_count,
            0,
            0,
            font_plan.save_with_fonts,
        )?;
        doc_container.write_child(&doc_atom);
        // Reserve slide and notes IDs before chart and OLE storage IDs, even
        // though PowerPoint places ExObjList before the text environment.
        let mut slide_persist_ids = Vec::with_capacity(self.slides.len());
        let mut slwt_entries = Vec::with_capacity(self.slides.len());
        for (i, _slide) in self.slides.iter().enumerate() {
            let pid = persist_builder.allocate_id();
            slide_persist_ids.push(pid);
            let slide_identifier = wire_index(256 + i)?;
            slwt_entries.push((pid, slide_identifier));
        }
        let mut notes_persist_ids: Vec<Option<u32>> = vec![None; self.slides.len()];
        let mut notes_slwt_entries = Vec::new();
        for (i, slide) in self.slides.iter().enumerate() {
            let has_notes = slide.notes.as_ref().is_some_and(|notes| !notes.is_empty())
                || slide.notes_page.is_some();
            if has_notes {
                let notes_pid = persist_builder.allocate_id();
                notes_persist_ids[i] = Some(notes_pid);
                let slide_identifier = wire_index(256 + i)?;
                notes_slwt_entries.push((notes_pid, slide_identifier));
            }
        }

        let (sound_collection, sound_id_mapping) =
            build_writer_sound_collection(&self.slides, &self.sound_resources)?;
        // ExObjList for hyperlinks, charts, OLE objects and media.
        let chart_plans = self.plan_charts(&mut persist_builder)?;
        let ole_plans = self.plan_ole_objects(&mut persist_builder, chart_plans.len())?;
        let media_plans = Self::plan_media_objects(
            &self.slides,
            self.hyperlinks.id_seed(),
            chart_plans.len(),
            &ole_plans,
        )?;
        let mut ole_records: Vec<Vec<u8>> = ole_plans
            .iter()
            .map(|plan| {
                plan.embed_container_bytes(&self.slides[plan.slide].ole_objects[plan.object])
            })
            .collect::<Result<Vec<_>, _>>()?;
        for plan in &media_plans {
            ole_records.push(plan.record(&self.slides, &sound_id_mapping)?);
        }
        let ex_obj_list = crate::writer::chart::build_ex_obj_list_with_ole(
            &self.hyperlinks,
            &chart_plans,
            &ole_records,
            media_plans
                .last()
                .map(|plan| plan.ex_obj_id)
                .or_else(|| ole_plans.last().map(|plan| plan.ex_obj_id)),
        )?;
        if !ex_obj_list.is_empty() {
            doc_container.write_child(&ex_obj_list);
        }

        // 2.2) Environment (with FontCollection)
        doc_container.write_child(&font_plan.environment);

        // Animation, shape and text actions and embedded WAV media refer to this
        // table. PowerPoint refuses the file unless it follows the environment.
        if !sound_collection.is_empty() {
            doc_container.write_child(&sound_collection);
        }

        // 2.3) PPDrawingGroup wrapping Dgg Escher
        // Calculate per-slide shape counts (group + background + user shapes)
        let master_shape_counts: Vec<u32> = (0..master_count)
            .map(|index| {
                self.master_shapes[index]
                    .as_ref()
                    .map_or(6, |shapes| 1 + shapes.len() as u32)
                    .saturating_add(
                        u32::try_from(self.master_content.get(index).map_or(0, Vec::len))
                            .unwrap_or(u32::MAX),
                    )
            })
            .collect();
        let slide_shape_counts: Vec<u32> = self
            .slides
            .iter()
            .map(WritableSlide::escher_shape_count)
            .collect();
        // Build DggContainer with BStore if pictures are present
        let picture_store = if self.blip_store.is_empty() {
            None
        } else {
            Some(self.blip_store.builder()?)
        };
        let mut bstore = Vec::new();
        if let Some(store) = &picture_store {
            store.write_store(&mut bstore, Default::default())?;
        }
        let dgg = crate::writer::escher::build_dgg_container(
            &master_shape_counts,
            &slide_shape_counts,
            self.master_drawings
                .iter()
                .copied()
                .chain(self.slides.iter().map(|s| s.drawing_id)),
            Some(&bstore),
        )?;
        drop(bstore);
        let pp_dgg = wrap_dgg_into_ppdrawing_group(&dgg)?;
        doc_container.write_child(&pp_dgg);

        // 2.3.1) SlideListWithText for masters (instance=1)
        let master_entries: Vec<_> = master_persist_ids
            .iter()
            .enumerate()
            .map(|(index, persist_id)| (*persist_id, 0x8000_0000u32.saturating_add(index as u32)))
            .collect();
        let slwt_master = create_slide_list_with_text_master(&master_entries)?;
        doc_container.write_child(&slwt_master);

        // DocInfo List before SlideListWithText (slides), matching POI empty_textbox.ppt
        let docinfo = self.build_docinfo_list(
            vba_persist_id,
            &font_plan.powerpoint10_records,
            modify_password_atom.as_deref(),
        )?;
        doc_container.write_child(&docinfo);

        if let Some(value) = &header_footers.presentation_slides {
            doc_container.write_child(value);
        }
        if let Some(value) = &header_footers.notes_and_handouts {
            doc_container.write_child(value);
        }

        if !slwt_entries.is_empty() {
            use crate::writer::records::create_slide_list_with_text_slides;
            let slwt = create_slide_list_with_text_slides(&slwt_entries)?;
            doc_container.write_child(&slwt);
        }

        if !notes_slwt_entries.is_empty() {
            use crate::writer::records::create_slide_list_with_text_notes;
            let slwt_notes = create_slide_list_with_text_notes(&notes_slwt_entries)?;
            doc_container.write_child(&slwt_notes);
        }

        // NamedShows (custom slide shows) in Document container
        if !self.custom_shows.is_empty() {
            let named_shows = crate::writer::custom_shows::build_named_shows(&self.custom_shows)?;
            if !named_shows.is_empty() {
                doc_container.write_child(&named_shows);
            }
        }

        let end_doc = create_end_document()?;
        doc_container.write_child(&end_doc);

        Ok(Plan {
            doc_container,
            persist_builder,
            doc_persist_id,
            master_persist_ids,
            slide_persist_ids,
            notes_persist_ids,
            vba_persist_id,
            slide_count,
            chart_plans,
            ole_plans,
            media_plans,
            sound_id_mapping,
            picture_store,
            header_footers,
        })
    }
}

impl Builder {
    /// Count the prefix of new WAV resources that fits a presentation before
    /// any sounds are registered. Each pair gives the encoded bytes and the
    /// number of external media frames sharing that part. The writer uses
    /// the name `media.wav` for these resources.
    ///
    /// # Errors
    ///
    /// Returns an error for an invalid document or an existing sound collection.
    pub fn fitting_waves(&self, waves: &[(usize, usize)]) -> Result<usize, WriteError> {
        if waves.is_empty() {
            return Ok(0);
        }
        let plan = self.document_plan()?;
        if !plan.sound_id_mapping.is_empty() {
            return Err(WriteError::InvalidData(
                "plan WAV parts before registering sounds".into(),
            ));
        }
        // Both SoundCollection and ExObjList have an eight-byte header
        // and a twelve-byte seed atom. Frame anchors live in Slide records.
        let mut bytes = plan.doc_container.len() as usize + 20;
        let mut have_objects = !self.hyperlinks.is_empty()
            || !plan.chart_plans.is_empty()
            || !plan.ole_plans.is_empty()
            || !plan.media_plans.is_empty();
        let limits = crate::writer::sound_collection::SoundCollectionLimits::default();
        let mut total = 0usize;
        let mut objects = plan.media_plans.len();
        for (index, &(size, frames)) in waves.iter().enumerate() {
            if frames != 0 && !have_objects {
                bytes += 20;
                have_objects = true;
            }
            // Sound, three CString atoms and SoundData, including the UTF-16
            // name, ".WAV" and decimal ID. Each ExWAVAudioEmbedded is 40 bytes.
            let overhead = 5 * 8 + 2 * (9 + 4 + 1 + (index + 1).ilog10() as usize);
            bytes = bytes
                .saturating_add(overhead)
                .saturating_add(size)
                .saturating_add(frames.saturating_mul(40));
            total = total.saturating_add(size);
            objects = objects.saturating_add(frames);
            if index >= limits.max_sounds
                || objects > crate::external_media::MAX_EXTERNAL_MEDIA_OBJECTS
                || size > limits.max_sound_bytes
                || total > limits.max_aggregate_sound_bytes
                || bytes > crate::SourceLimits::DEFAULT_MAX_RECORD_BYTES
            {
                return Ok(index);
            }
        }
        Ok(waves.len())
    }
}
