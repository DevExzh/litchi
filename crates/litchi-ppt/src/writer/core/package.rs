//! PPT OLE2 package and stream assembly.

use super::super::escher::{
    ChildAnchor, GroupShape, UserShapeData, append_dg_container_with_charts_and_groups,
};
use super::super::master_drawing::build_master_ppdrawing_with_ordered_content;
use super::super::notes::{NotesContainerBuilder, NotesPage};
use super::super::persist::{PersistPtrBuilder, UserEditAtom};
use super::super::records::{
    InPlaceRecord, RecordBuilder, create_document_atom_with_font_embedding, create_end_document,
    create_environment_minimal, create_environment_with_font_collection,
    create_main_master_container, create_slide_list_with_text_master, record_type,
    wrap_dgg_into_ppdrawing_group,
};
use super::super::spec::{BinaryTagData, ColorScheme, SlideLayoutType, Tag10, slide_flags};
use super::codec::{
    append_child_to_built_container, build_writer_sound_collection,
    convert_shape_to_escher_with_sound_mapping,
};
use super::model::{Builder, WritableGroup, WritableGroupChild, WritableSlide, WriteError};
#[cfg(feature = "encryption")]
use crate::encryption::{encrypt_pictures_for_write, encrypt_powerpoint_document_for_write};
use litchi_cfb::writer::OleWriter;
use litchi_core::unit::emu_i32_to_ppt_master_i16_round;

pub(in crate::writer::core) struct FontPublicationPlan {
    pub(in crate::writer::core) environment: Vec<u8>,
    pub(in crate::writer::core) powerpoint10_records: Vec<Vec<u8>>,
    pub(in crate::writer::core) save_with_fonts: bool,
}

/// The OfficeArt group for `group`. Its anchor is in EMU; a slide-level
/// group's `ClientAnchor` takes master units, and a nested group's
/// `ChildAnchor` stays in the EMU of its parent's child coordinate space,
/// as its sibling shapes' anchors do.
fn group_shape(
    group: &WritableGroup,
    nested: bool,
    hyperlinks: &super::super::hyperlink::HyperlinkCollection,
    sound_ids: &std::collections::HashMap<u32, u32>,
) -> GroupShape {
    let anchor = if nested {
        group.anchor
    } else {
        ChildAnchor {
            left: i32::from(emu_i32_to_ppt_master_i16_round(group.anchor.left)),
            top: i32::from(emu_i32_to_ppt_master_i16_round(group.anchor.top)),
            right: i32::from(emu_i32_to_ppt_master_i16_round(group.anchor.right)),
            bottom: i32::from(emu_i32_to_ppt_master_i16_round(group.anchor.bottom)),
        }
    };
    let mut result = GroupShape::nested(0, anchor, group.coordinate_space);
    for child in &group.children {
        match child {
            WritableGroupChild::Shape(shape) => {
                let data = convert_shape_to_escher_with_sound_mapping(shape, hyperlinks, sound_ids);
                let anchor = ChildAnchor {
                    left: shape.properties.x,
                    top: shape.properties.y,
                    right: shape.properties.x.saturating_add(shape.properties.width),
                    bottom: shape.properties.y.saturating_add(shape.properties.height),
                };
                result.push_shape(0, anchor, data);
            },
            WritableGroupChild::Group(nested) => {
                result.push_group(group_shape(nested, true, hyperlinks, sound_ids));
            },
        }
    }
    result
}

impl Builder {
    pub(in crate::writer::core) fn font_publication_plan(
        &self,
    ) -> Result<FontPublicationPlan, WriteError> {
        let base_record = self
            .fonts
            .base_record_bytes()
            .map_err(|error| WriteError::InvalidData(error.to_string()))?
            .ok_or_else(|| {
                WriteError::InvalidData("PowerPoint base font collection is absent".to_string())
            })?;
        let environment = if self.has_historical_default_font_catalog() {
            create_environment_minimal()?
        } else {
            create_environment_with_font_collection(&base_record)?
        };
        let powerpoint10_records = self
            .fonts
            .powerpoint10_records()
            .map_err(|error| WriteError::InvalidData(error.to_string()))?;
        Ok(FontPublicationPlan {
            environment,
            powerpoint10_records,
            save_with_fonts: self.fonts.has_embedded_fonts(),
        })
    }

    fn has_historical_default_font_catalog(&self) -> bool {
        if self.fonts.international.is_some() || self.fonts.embedding_flags.is_some() {
            return false;
        }
        let Some(base) = self.fonts.base.as_ref() else {
            return false;
        };
        let [font] = base.fonts.as_slice() else {
            return false;
        };
        font.index == 0
            && font.raw_instance == 0
            && font.name == "Arial"
            && font.charset == 0
            && font.font_flags == 0
            && !font.embedded_subset
            && font.font_type_flags == 0x04
            && !font.raster
            && !font.device
            && font.truetype
            && !font.no_substitution
            && font.pitch_and_family == 0x22
            && font.embedded_fonts.is_empty()
    }
}

/// Build a minimal, valid Current User stream referencing the given `UserEditAtom` offset.
fn build_current_user_stream(offset_to_current_edit: u32, encrypted: bool) -> Vec<u8> {
    // Build per Apache POI CurrentUserAtom:
    // [0..3]   atomHeader = {0x00,0x00,0xF6,0x0F}
    // [4..7]   atomSize = 20 + 4 + lenAsciiUser (we use 0) => 24
    // [8..11]  details size = 20
    // [12..15] headerToken (unencrypted) = 0xE391C05F (bytes {95,-64,-111,-29})
    // [16..19] offsetToCurrentEdit
    // [20..21] lenUserName (ANSI) = 0
    // [22..23] docFinalVersion = 0x03F4
    // [24]     docMajorNo = 3
    // [25]     docMinorNo = 0
    // [26..27] reserved = 0
    // [28..31] releaseVersion = 8
    // [32..]   unicode username (2*len) (none)
    let mut s = Vec::with_capacity(32);
    // atomHeader
    s.extend_from_slice(&[0x00, 0x00, 0xF6, 0x0F]);
    // atomSize (20 + 4 + lenAsciiUsername)
    s.extend_from_slice(&24u32.to_le_bytes());
    // details size (20)
    s.extend_from_slice(&20u32.to_le_bytes());
    // headerToken
    let token: u32 = if encrypted { 0xF3D1_C4DF } else { 0xE391_C05F };
    s.extend_from_slice(&token.to_le_bytes());
    // current edit offset
    s.extend_from_slice(&offset_to_current_edit.to_le_bytes());
    // username length (ANSI)
    s.extend_from_slice(&0u16.to_le_bytes());
    // doc final version
    s.extend_from_slice(&0x03F4u16.to_le_bytes());
    // major/minor
    s.push(3u8);
    s.push(0u8);
    // reserved
    s.extend_from_slice(&[0u8; 2]);
    // release version
    s.extend_from_slice(&8u32.to_le_bytes());
    // no username
    s
}

fn build_summary_information_stream() -> Vec<u8> {
    let mut s = Vec::new();
    s.extend_from_slice(&0xFFFEu16.to_le_bytes());
    s.extend_from_slice(&0u16.to_le_bytes());
    s.extend_from_slice(&0u32.to_le_bytes());
    s.extend_from_slice(&[0u8; 16]);
    s.extend_from_slice(&1u32.to_le_bytes());
    let fmtid: [u8; 16] = [
        0xE0, 0x85, 0x9F, 0xF2, 0xF9, 0x4F, 0x68, 0x10, 0xAB, 0x91, 0x08, 0x00, 0x2B, 0x27, 0xB3,
        0xD9,
    ];
    s.extend_from_slice(&fmtid);
    let section_offset = 48u32;
    s.extend_from_slice(&section_offset.to_le_bytes());
    let mut section = Vec::new();
    section.extend_from_slice(&0u32.to_le_bytes());
    section.extend_from_slice(&1u32.to_le_bytes());
    section.extend_from_slice(&1u32.to_le_bytes());
    section.extend_from_slice(&16u32.to_le_bytes());
    section.extend_from_slice(&2u16.to_le_bytes());
    section.extend_from_slice(&0u16.to_le_bytes());
    section.extend_from_slice(&(1252i16).to_le_bytes());
    section.extend_from_slice(&0i16.to_le_bytes());
    let size = section.len() as u32;
    section[0..4].copy_from_slice(&size.to_le_bytes());
    s.extend_from_slice(&section);
    s
}

fn build_document_summary_information_stream() -> Vec<u8> {
    let mut s = Vec::new();
    s.extend_from_slice(&0xFFFEu16.to_le_bytes());
    s.extend_from_slice(&0u16.to_le_bytes());
    s.extend_from_slice(&0u32.to_le_bytes());
    s.extend_from_slice(&[0u8; 16]);
    s.extend_from_slice(&1u32.to_le_bytes());
    let fmtid: [u8; 16] = [
        0x02, 0xD5, 0xCD, 0xD5, 0x9C, 0x2E, 0x1B, 0x10, 0x93, 0x97, 0x08, 0x00, 0x2B, 0x2C, 0xF9,
        0xAE,
    ];
    s.extend_from_slice(&fmtid);
    let section_offset = 48u32;
    s.extend_from_slice(&section_offset.to_le_bytes());
    let mut section = Vec::new();
    section.extend_from_slice(&0u32.to_le_bytes());
    section.extend_from_slice(&0u32.to_le_bytes());
    let size = section.len() as u32;
    section[0..4].copy_from_slice(&size.to_le_bytes());
    s.extend_from_slice(&section);
    s
}

/// The largest up-front reservation of the `PowerPoint Document` stream: the
/// 4 GiB its 32-bit record offsets address. A larger estimate only belongs to
/// a presentation whose stream grows past the reservation, as streams always
/// could, or that its offset checks refuse.
const MAX_DOCUMENT_STREAM_RESERVATION: usize = u32::MAX as usize;

/// A new buffer with room for exactly `bytes`, or a typed refusal when that
/// much cannot be reserved.
fn reserved_bytes(bytes: usize) -> Result<Vec<u8>, WriteError> {
    let mut buffer = Vec::new();
    buffer.try_reserve_exact(bytes).map_err(|_error| {
        WriteError::InvalidData("PPT document stream allocation is too large".to_string())
    })?;
    Ok(buffer)
}

/// Convert an in-memory element count or index to its bounded wire value.
fn wire_index(value: usize) -> Result<u32, WriteError> {
    u32::try_from(value).map_err(|_err| {
        WriteError::InvalidData("presentation element count exceeds the PPT limit".to_string())
    })
}

/// Current offset of the next top-level record in the PPT document stream.
fn stream_offset(ppt_stream: &[u8]) -> Result<u32, WriteError> {
    u32::try_from(ppt_stream.len())
        .map_err(|_err| WriteError::InvalidData("PPT document stream exceeds 4 GiB".to_string()))
}

/// Build the slide's optional `SSSlideInfoAtom` (MS-PPT 2.6.6).
///
/// A transition owns this record when set; per-slide timing is emitted only
/// when the slide has no transition. The hidden flag from the timing model is
/// preserved in either case.
fn build_slide_info_atom(slide: &WritableSlide) -> Result<Option<Vec<u8>>, WriteError> {
    if let Some(ref transition) = slide.transition {
        // A valid transition is an 8-byte header plus a 16-byte payload.
        let mut record = crate::transition::writer::write_transition(transition)
            .map_err(|error| WriteError::InvalidData(error.to_string()))?;
        if slide.timing.as_ref().is_some_and(|timing| timing.hidden) {
            // fHidden is bit 2 of effectTransitionFlags (payload offset 10)
            let flags = u16::from_le_bytes([record[18], record[19]]) | (1 << 2);
            record[18..20].copy_from_slice(&flags.to_le_bytes());
        }
        Ok(Some(record))
    } else if let Some(ref timing) = slide.timing {
        Ok(Some(super::super::slide_timing::build_slide_timing(
            timing,
        )?))
    } else {
        Ok(None)
    }
}

impl Builder {
    /// Build the staged authoring state into an immutable [`crate::Package`].
    ///
    /// Encoding and package admission are separate phases: native codec
    /// failures are preserved as [`crate::package::Error::Authoring`], while
    /// source-policy and parser failures retain their ordinary package error
    /// variants. Repeated builds retain the staged authoring state.
    pub fn build(&mut self) -> crate::package::Result<crate::Package> {
        self.build_with_options(crate::OpenOptions::default())
    }

    /// Build with explicit package-admission options.
    pub fn build_with_options(
        &mut self,
        options: crate::OpenOptions<'_>,
    ) -> crate::package::Result<crate::Package> {
        let mut output = std::io::Cursor::new(Vec::new());
        self.encode(&mut output)
            .map_err(crate::package::Error::Authoring)?;
        #[cfg(feature = "encryption")]
        let options = if let Some(password) = self.encryption_password() {
            let options = crate::OpenOptions::new()
                .source_limits(options.source_limits_value())
                .leniency(options.leniency_value());
            #[cfg(feature = "vba-inspection")]
            let options = options.vba_project_limits(options.vba_project_limits_value());
            options.password(Some(password))
        } else {
            options
        };
        crate::Package::from_owned_bytes_for_builder(output.into_inner(), options)
    }

    /// Capacity for the `PowerPoint Document` stream, used only to allocate it
    /// once instead of growing it by doubling when its text is large.
    ///
    /// Plain text boxes carry the bulk of a presentation's text. Their UTF-8
    /// length is exactly the size of an ASCII text's `TextBytesAtom` and is read
    /// without scanning the text; other text may need up to twice as much. A
    /// presentation with less than 32 KiB of such text reserves nothing and
    /// grows as it always did; a larger one also gets an allowance per shape and
    /// per slide for their other records and a fixed one for the document,
    /// master and persist records. A short estimate only means the stream grows
    /// as it always did.
    fn document_stream_capacity_hint(&self) -> usize {
        let (text, shapes) = self.slides.iter().flat_map(|slide| &slide.shapes).fold(
            (0usize, 0usize),
            |(text, shapes), shape| {
                let bytes = shape.properties.text.as_deref().map_or(0, str::len);
                (text.saturating_add(bytes), shapes.saturating_add(1))
            },
        );
        if text < 32 * 1024 {
            return 0;
        }
        text.saturating_add(shapes.saturating_mul(256))
            .saturating_add(self.slides.len().saturating_mul(1024))
            .saturating_add(16 * 1024)
    }

    /// The empty `PowerPoint Document` stream, reserved to
    /// [`Self::document_stream_capacity_hint`] once the presentation-wide
    /// checks have passed.
    ///
    /// The reservation is capped at [`MAX_DOCUMENT_STREAM_RESERVATION`] and is
    /// fallible: a reservation that cannot be made is a typed error rather
    /// than an abort.
    fn reserved_document_stream(&self) -> Result<Vec<u8>, WriteError> {
        reserved_bytes(
            self.document_stream_capacity_hint()
                .min(MAX_DOCUMENT_STREAM_RESERVATION),
        )
    }

    /// Write presentation to an in-memory buffer
    ///
    /// # Arguments
    ///
    /// * `writer` - Output writer (must support Write + Seek)
    ///
    /// # Returns
    ///
    /// * `Result<(), WriteError>` - Success or error
    ///
    /// # Errors
    ///
    /// Returns an error if serialization fails or the underlying writer reports an error.
    pub(crate) fn encode<W: std::io::Write + std::io::Seek>(
        &mut self,
        writer: &mut W,
    ) -> Result<(), WriteError> {
        #[cfg(feature = "encryption")]
        let encryption_entropy = self.take_encryption_entropy()?;
        self.validate_encryption()?;
        self.validate_references()?;
        let font_plan = self.font_publication_plan()?;
        let modify_password_atom = self.build_modify_password_atom()?;
        let header_footers = self.serialize_header_footers()?;
        // Encode the complete staged state into the caller-owned sink.
        let mut ppt_stream = self.reserved_document_stream()?;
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
        // 2.2) Environment (with FontCollection)
        doc_container.write_child(&font_plan.environment);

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
        let dgg = if let Some(store) = &picture_store {
            let mut bstore = Vec::new();
            store.write_store(&mut bstore, Default::default())?;
            super::super::escher::create_dgg_container_with_master_shape_counts_and_blips(
                &master_shape_counts,
                &slide_shape_counts,
                &bstore,
            )?
        } else {
            super::super::escher::create_dgg_container_with_master_shape_counts(
                &master_shape_counts,
                &slide_shape_counts,
            )?
        };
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

        // SlideListWithText (SLIDES) for non-empty presentations
        let mut slide_persist_ids = Vec::with_capacity(self.slides.len());
        let mut slwt_entries = Vec::with_capacity(self.slides.len());
        for (i, _slide) in self.slides.iter().enumerate() {
            let pid = persist_builder.allocate_id();
            slide_persist_ids.push(pid);
            let slide_identifier = wire_index(256 + i)?;
            slwt_entries.push((pid, slide_identifier));
        }
        if !slwt_entries.is_empty() {
            use super::super::records::create_slide_list_with_text_slides;
            let slwt = create_slide_list_with_text_slides(&slwt_entries)?;
            doc_container.write_child(&slwt);
        }

        // Pre-allocate notes persist IDs and advertise notes through the
        // instance=2 SlideListWithText. The notes and their owning slides use
        // the same slide identifier, which is how PowerPoint and the reader
        // associate a NotesAtom with its slide.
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
        if !notes_slwt_entries.is_empty() {
            use super::super::records::create_slide_list_with_text_notes;
            let slwt_notes = create_slide_list_with_text_notes(&notes_slwt_entries)?;
            doc_container.write_child(&slwt_notes);
        }

        // SoundCollection IDs are resolved before external-media records are
        // serialized because embedded WAV containers refer to this table.
        let (sound_collection, sound_id_mapping) =
            build_writer_sound_collection(&self.slides, &self.sound_resources)?;

        // ExObjList for hyperlinks, charts, OLE objects and media.
        let chart_plans = self.plan_charts(&mut persist_builder)?;
        let ole_plans = self.plan_ole_objects(&mut persist_builder, chart_plans.len())?;
        let media_plans = Self::plan_media_objects(
            &mut self.slides,
            self.hyperlinks.id_seed(),
            chart_plans.len(),
            &ole_plans,
            &sound_id_mapping,
        )?;
        let mut ole_records: Vec<Vec<u8>> = ole_plans
            .iter()
            .map(|plan| {
                plan.embed_container_bytes(&self.slides[plan.slide].ole_objects[plan.object])
            })
            .collect::<Result<Vec<_>, _>>()?;
        ole_records.extend(
            media_plans
                .iter()
                .map(|plan| {
                    self.slides[plan.slide].media_objects[plan.object]
                        .object
                        .to_record_bytes()
                        .map_err(|error| WriteError::InvalidData(error.to_string()))
                })
                .collect::<Result<Vec<_>, _>>()?,
        );
        let ex_obj_list = super::super::chart::build_ex_obj_list_with_ole(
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

        // SoundCollection for animation, shape, and text-action references.
        if !sound_collection.is_empty() {
            doc_container.write_child(&sound_collection);
        }

        // NamedShows (custom slide shows) in Document container
        if !self.custom_shows.is_empty() {
            let named_shows = super::super::custom_shows::build_named_shows(&self.custom_shows)?;
            if !named_shows.is_empty() {
                doc_container.write_child(&named_shows);
            }
        }

        let end_doc = create_end_document()?;
        doc_container.write_child(&end_doc);

        // Write finalized DocumentContainer
        let doc_bytes = doc_container.build()?;
        ppt_stream.extend_from_slice(&doc_bytes);

        // Then write MainMaster records and slides as top-level records.
        for (master_index, persist_id) in master_persist_ids.iter().enumerate() {
            let drawing_id = wire_index(master_index + 1)?;
            let content = &self.master_content[master_index];
            let master_ppdrawing = if let Some(shapes) = &self.master_shapes[master_index] {
                let shapes: Vec<_> = shapes
                    .iter()
                    .map(|s| {
                        convert_shape_to_escher_with_sound_mapping(
                            s,
                            &self.hyperlinks,
                            &sound_id_mapping,
                        )
                    })
                    .collect();
                super::super::master_drawing::build_authored_master(drawing_id, content, &shapes)?
            } else {
                build_master_ppdrawing_with_ordered_content(drawing_id, content)
            };
            let mut master_container = if let Some(parent) = self.title_parents[master_index] {
                let mut title = RecordBuilder::new(0x0f, 0, record_type::SLIDE);
                let mut atom = [0u8; 24];
                atom[..4].copy_from_slice(&(SlideLayoutType::MasterTitle as u32).to_le_bytes());
                // Preferred title-master placeholder list ([MS-PPT] 2.5.10).
                atom[4..9].copy_from_slice(&[3, 4, 7, 9, 8]);
                atom[12..16].copy_from_slice(&(0x8000_0000 + wire_index(parent)?).to_le_bytes());
                atom[20..22].copy_from_slice(
                    &(slide_flags::DEFAULT & !slide_flags::MASTER_OBJECTS).to_le_bytes(),
                );
                let mut slide_atom = RecordBuilder::new(2, 0, record_type::SLIDE_ATOM);
                slide_atom.write_data(&atom);
                title.write_child(&slide_atom.build()?);
                title.write_child(&master_ppdrawing);
                let mut scheme = RecordBuilder::new(0, 1, record_type::COLOR_SCHEME_ATOM);
                scheme.write_data(&ColorScheme::POI_DEFAULT.to_bytes());
                title.write_child(&scheme.build()?);
                title.build()?
            } else {
                create_main_master_container(&master_ppdrawing)?
            };
            if master_index == 0 {
                if let Some(value) = &header_footers.main_master {
                    append_child_to_built_container(&mut master_container, value)?;
                } else if let Some(value) =
                    self.master_header_footers.first().and_then(Option::as_ref)
                {
                    let bytes = value
                        .to_record_bytes()
                        .map_err(|error| WriteError::InvalidData(error.to_string()))?;
                    append_child_to_built_container(&mut master_container, &bytes)?;
                }
            } else if let Some(value) = self
                .master_header_footers
                .get(master_index)
                .and_then(Option::as_ref)
            {
                let bytes = value
                    .to_record_bytes()
                    .map_err(|error| WriteError::InvalidData(error.to_string()))?;
                append_child_to_built_container(&mut master_container, &bytes)?;
            }
            let master_offset = stream_offset(&ppt_stream)?;
            persist_builder.set_offset(*persist_id, master_offset);
            ppt_stream.extend_from_slice(&master_container);
        }

        // Slides
        for (i, slide) in self.slides.iter().enumerate() {
            let drawing_id = wire_index(master_count + i + 1)?;
            let slide_identifier = wire_index(256 + i)?;

            // Build the Slide container in place: its children are appended
            // straight into the stream and its length is patched at the end.
            let slide_start = ppt_stream.len();
            InPlaceRecord::write(&mut ppt_stream, 0x0F, 0, record_type::SLIDE, |ppt_stream| {
                // SlideAtom (MS-PPT 2.4.7)
                let mut slide_atom = RecordBuilder::new(0x02, 0, record_type::SLIDE_ATOM);
                let mut atom_data = Vec::with_capacity(24);
                atom_data.extend_from_slice(&(slide.layout as u32).to_le_bytes());
                atom_data.extend_from_slice(&slide.layout_placeholders);
                let master_id = 0x8000_0000u32.saturating_add(slide.master_index as u32);
                atom_data.extend_from_slice(&master_id.to_le_bytes());
                let notes_id_ref = if notes_persist_ids[i].is_some() {
                    slide_identifier
                } else {
                    0
                };
                atom_data.extend_from_slice(&notes_id_ref.to_le_bytes());
                let flags = if slide.background.is_some() {
                    slide_flags::DEFAULT & !slide_flags::MASTER_BACKGROUND
                } else {
                    slide_flags::DEFAULT
                };
                let flags = if slide.show_master_shapes {
                    flags
                } else {
                    flags & !slide_flags::MASTER_OBJECTS
                };
                atom_data.extend_from_slice(&flags.to_le_bytes());
                atom_data.extend_from_slice(&0u16.to_le_bytes()); // reserved
                slide_atom.write_data(&atom_data);
                ppt_stream.extend_from_slice(&slide_atom.build()?);

                // PPDrawing with Escher DgContainer (including user shapes)
                let escher_shapes: Vec<UserShapeData> = slide
                    .shapes
                    .iter()
                    .map(|s| {
                        convert_shape_to_escher_with_sound_mapping(
                            s,
                            &self.hyperlinks,
                            &sound_id_mapping,
                        )
                    })
                    .collect();
                let escher_groups: Vec<GroupShape> = slide
                    .groups
                    .iter()
                    .map(|group| group_shape(group, false, &self.hyperlinks, &sound_id_mapping))
                    .collect();
                // Chart frames referencing this slide's embedded chart objects
                let chart_frames: Vec<super::super::chart::ChartFrame> = chart_plans
                    .iter()
                    .filter(|plan| plan.slide == i)
                    .map(|plan| {
                        let chart = &slide.charts[plan.chart];
                        let mut frame = super::super::chart::ChartFrame::new(
                            chart.x,
                            chart.y,
                            chart.width,
                            chart.height,
                            plan.ex_obj_id,
                        )?;
                        frame.preview = chart.preview;
                        Ok::<_, std::io::Error>(frame)
                    })
                    .collect::<Result<Vec<_>, _>>()?;
                let mut ole_frames = Vec::new();
                for plan in ole_plans.iter().filter(|plan| plan.slide == i) {
                    let object = &slide.ole_objects[plan.object];
                    ole_frames.push(super::super::chart::ChartFrame::new(
                        object.x,
                        object.y,
                        object.width,
                        object.height,
                        plan.ex_obj_id,
                    )?);
                }
                let mut object_frames = chart_frames;
                object_frames.extend(ole_frames);
                for plan in media_plans.iter().filter(|plan| plan.slide == i) {
                    let object = &slide.media_objects[plan.object];
                    object_frames.push(super::super::chart::ChartFrame::new(
                        object.x,
                        object.y,
                        object.width,
                        object.height,
                        plan.ex_obj_id,
                    )?);
                }
                InPlaceRecord::write(ppt_stream, 0x0F, 0, record_type::PP_DRAWING, |ppt_stream| {
                    append_dg_container_with_charts_and_groups(
                        ppt_stream,
                        drawing_id,
                        &escher_shapes,
                        &slide.tables,
                        &object_frames,
                        &escher_groups,
                        slide.background.as_ref(),
                    )
                })?;

                // ColorSchemeAtom (MS-PPT 2.4.17)
                let mut color = RecordBuilder::new(0x00, 1, record_type::COLOR_SCHEME_ATOM);
                color.write_data(&ColorScheme::POI_DEFAULT.to_bytes());
                ppt_stream.extend_from_slice(&color.build()?);

                // SSSlideInfoAtom (MS-PPT 2.6.6) for the transition and/or per-slide timing
                if let Some(record) = build_slide_info_atom(slide)? {
                    ppt_stream.extend_from_slice(&record);
                }

                if let Some(value) = &header_footers.slides[i] {
                    ppt_stream.extend_from_slice(value);
                }

                // ProgTags with PPT10 binary tag
                let mut prog_tags = RecordBuilder::new(0x0F, 0, record_type::PROG_TAGS);
                let mut prog_bin = RecordBuilder::new(0x0F, 0, record_type::PROG_BINARY_TAG);
                let mut cstr = RecordBuilder::new(0x00, 0, record_type::CSTRING);
                cstr.write_data(&Tag10::to_bytes());
                prog_bin.write_child(&cstr.build()?);
                // BinaryTagData: slide defaults + comments
                let comment_bytes = super::super::comments::build_slide_comments(&slide.comments)?;
                let mut tag_data = BinaryTagData::SLIDE.to_bytes().to_vec();
                tag_data.extend_from_slice(&comment_bytes);
                if !slide.animation_tree.is_empty() {
                    let mut hash = crate::animation::hash::Hash10::default();
                    for (spid, shape) in ((drawing_id << 10) + 2..).zip(&escher_shapes) {
                        if let Some(info) = &shape.animation_info {
                            hash.include(spid, info)
                                .map_err(|e| WriteError::InvalidData(e.to_string()))?;
                        }
                    }
                    tag_data.extend_from_slice(&hash.to_bytes());
                }
                tag_data.extend_from_slice(&slide.animation_tree);
                tag_data.extend_from_slice(&slide.animation_builds);
                let mut bin = RecordBuilder::new(0x00, 0, record_type::BINARY_TAG_DATA);
                bin.write_data(&tag_data);
                prog_bin.write_child(&bin.build()?);
                prog_tags.write_child(&prog_bin.build()?);
                ppt_stream.extend_from_slice(&prog_tags.build()?);

                let slide_offset = stream_offset(&ppt_stream[..slide_start])?;
                let persist_id = slide_persist_ids[i];
                persist_builder.set_offset(persist_id, slide_offset);

                Ok::<_, WriteError>(())
            })?;
        }

        // Notes containers for slides with notes. The persist entries were
        // advertised in the document's notes SlideListWithText above.
        for (i, slide) in self.slides.iter().enumerate() {
            if let Some(notes_pid) = notes_persist_ids[i] {
                let notes_offset = stream_offset(&ppt_stream)?;
                persist_builder.set_offset(notes_pid, notes_offset);

                let slide_identifier = wire_index(256 + i)?;
                let notes_page = if let Some(page) = &slide.notes_page {
                    let mut notes = page.clone();
                    notes.slide_id_ref = slide_identifier;
                    notes
                } else if let Some(text) = &slide.notes {
                    NotesPage::simple(slide_identifier, text)
                } else {
                    continue;
                };
                let notes_drawing_id = wire_index(master_count + self.slides.len() + 1 + i)?;
                let notes_builder = NotesContainerBuilder::new(notes_page, notes_drawing_id);
                let notes_bytes = notes_builder.build().map_err(std::io::Error::other)?;
                ppt_stream.extend_from_slice(&notes_bytes);
            }
        }

        // 3.4) ExOleObjStg persisted storages for embedded chart objects
        for plan in &chart_plans {
            let offset = u32::try_from(ppt_stream.len()).map_err(|_err| {
                WriteError::InvalidData("PPT document stream exceeds 4 GiB".to_string())
            })?;
            persist_builder.set_offset(plan.persist_id, offset);
            let storage = super::super::chart::chart_storage_record(
                &self.slides[plan.slide].charts[plan.chart].workbook,
                self.slides[plan.slide].charts[plan.chart].preview.is_some(),
            )?;
            ppt_stream.extend_from_slice(&storage);
        }
        for plan in &ole_plans {
            let offset = u32::try_from(ppt_stream.len()).map_err(|_err| {
                WriteError::InvalidData("PPT document stream exceeds 4 GiB".to_string())
            })?;
            persist_builder.set_offset(plan.persist_id, offset);
            let storage = super::super::chart::ole_storage_record(
                &self.slides[plan.slide].ole_objects[plan.object],
            )?;
            ppt_stream.extend_from_slice(&storage);
        }

        if let (Some(persist_id), Some(storage)) = (vba_persist_id, &self.vba_project) {
            let offset = u32::try_from(ppt_stream.len()).map_err(|_err| {
                WriteError::InvalidData("PPT document stream exceeds 4 GiB".to_string())
            })?;
            persist_builder.set_offset(persist_id, offset);
            let record = storage
                .to_record_bytes()
                .map_err(|error| WriteError::InvalidData(error.to_string()))?;
            ppt_stream.extend_from_slice(&record);
        }

        #[cfg_attr(
            not(feature = "encryption"),
            allow(
                unused_mut,
                reason = "the pictures stream is only rewritten when the encryption feature is enabled"
            )
        )]
        let mut pictures_stream = if let Some(store) = picture_store {
            let mut bytes = Vec::new();
            store.write_delay(&mut bytes, Default::default())?;
            Some(bytes)
        } else {
            None
        };
        #[cfg(feature = "encryption")]
        let encryption = self.prepare_encryption(encryption_entropy.as_ref())?;
        #[cfg(feature = "encryption")]
        let encryption_session_id = if let Some(material) = &encryption {
            let persist_id = persist_builder.allocate_id();
            let offset = u32::try_from(ppt_stream.len()).map_err(|_err| {
                WriteError::InvalidData("PPT document stream exceeds 4 GiB".to_string())
            })?;
            persist_builder.set_offset(persist_id, offset);
            ppt_stream.extend_from_slice(&material.session_record);
            Some(persist_id)
        } else {
            None
        };

        // PersistPtrHolder and UserEditAtom
        let persist_dir_offset = stream_offset(&ppt_stream)?;
        let persist_dir_block = persist_builder.generate_record();
        ppt_stream.extend_from_slice(&persist_dir_block);

        #[cfg_attr(
            not(feature = "encryption"),
            allow(
                unused_mut,
                reason = "the binding is only mutated when the encryption feature sets a session"
            )
        )]
        let mut user_edit = UserEditAtom::new_minimal(
            persist_dir_offset,
            doc_persist_id,
            persist_builder.persist_id_seed(),
            slide_count,
        );
        #[cfg(feature = "encryption")]
        if let Some(session_id) = encryption_session_id {
            user_edit = user_edit.with_encryption_session(session_id);
        }
        let user_edit_offset = stream_offset(&ppt_stream)?;
        let user_edit_record = user_edit.generate_record();
        ppt_stream.extend_from_slice(&user_edit_record);

        #[cfg(feature = "encryption")]
        let encrypted = encryption.is_some();
        #[cfg(not(feature = "encryption"))]
        let encrypted = false;
        let current_user = build_current_user_stream(user_edit_offset, encrypted);
        // The property streams name litchi as the application unless the
        // caller set one. An encrypted presentation without properties keeps
        // the fixed blank streams byte for byte, so nothing is added in
        // plaintext beside the encrypted document.
        // A container failure stays an OLE error; a stream that would not
        // read back as written keeps its typed property-set refusal.
        let streams = if encrypted {
            self.properties.to_streams()
        } else {
            self.properties.to_authored_streams()
        };
        let streams = streams.map_err(|error| match error {
            litchi_ole_common::Error::Cfb(error) => WriteError::Ole(error),
            error => WriteError::Properties(error),
        })?;
        let (summary_info, doc_summary) = match streams {
            Some(streams) => streams.into_parts(),
            None => (
                build_summary_information_stream(),
                build_document_summary_information_stream(),
            ),
        };

        #[cfg(feature = "encryption")]
        if let (Some(material), Some(session_id)) = (&encryption, encryption_session_id) {
            encrypt_powerpoint_document_for_write(
                &mut ppt_stream,
                persist_dir_offset as usize,
                user_edit_offset as usize,
                session_id,
                &material.crypto,
            )
            .map_err(WriteError::InvalidData)?;
            if let Some(pictures) = &mut pictures_stream {
                encrypt_pictures_for_write(pictures, &material.crypto)
                    .map_err(WriteError::InvalidData)?;
            }
        }

        let mut ole_writer = OleWriter::new();
        ole_writer.set_root_clsid([
            0x10, 0x8D, 0x81, 0x64, 0x9B, 0x4F, 0xCF, 0x11, 0x86, 0xEA, 0x00, 0xAA, 0x00, 0xB9,
            0x29, 0xE8,
        ]);
        ole_writer.create_stream_owned(&["PowerPoint Document"], ppt_stream)?;
        ole_writer.create_stream_owned(&["Current User"], current_user)?;
        ole_writer.create_stream_owned(&["\u{0005}SummaryInformation"], summary_info)?;
        ole_writer.create_stream_owned(&["\u{0005}DocumentSummaryInformation"], doc_summary)?;

        // Pictures stream (per POI: separate stream for BLIP data)
        if let Some(pictures) = pictures_stream {
            ole_writer.create_stream_owned(&["Pictures"], pictures)?;
        }

        ole_writer.write_to(writer)?;

        Ok(())
    }

    // Helper methods for PPT writer:
    // The following are implemented via the modular components:
    // - Generating PPT record headers and containers
    // - Building Escher drawing records (DggContainer, DgContainer, etc.)
    // - Creating shape records (ClientData, ClientAnchor, etc.)
    // - Building text run records (TextCharsAtom, TextBytesAtom)
    // - Generating PersistPtr directory
    // - Creating CurrentUser stream
    // - Building SlideAtom and NotesAtom structures
    // - Managing master slides and layouts
    //
    // For production use, the PPTX writer is fully implemented and recommended.
}

#[cfg(test)]
mod font_plan_tests {
    use super::*;

    #[test]
    fn a_document_stream_reservation_that_cannot_be_made_is_refused_not_aborted() {
        assert!(matches!(
            reserved_bytes(usize::MAX),
            Err(WriteError::InvalidData(message)) if message.contains("allocation is too large")
        ));
        assert!(reserved_bytes(0).unwrap().is_empty());
        assert!(reserved_bytes(4_096).unwrap().capacity() >= 4_096);
        // A presentation with little text reserves nothing up front.
        assert_eq!(
            Builder::new()
                .reserved_document_stream()
                .unwrap()
                .capacity(),
            0
        );
    }

    #[test]
    fn default_catalog_preserves_the_historical_environment_bytes() {
        let writer = Builder::new();
        let plan = writer.font_publication_plan().unwrap();
        assert_eq!(plan.environment, create_environment_minimal().unwrap());
        assert!(plan.powerpoint10_records.is_empty());
        assert!(!plan.save_with_fonts);
    }

    #[test]
    fn built_in_master_style_font_zero_is_validated_before_destinations_change() {
        let mut writer = Builder::new();
        writer.fonts.base = Some(crate::FontCollection::new(crate::FontScope::Base));

        let mut output = std::io::Cursor::new(Vec::new());
        assert!(writer.encode(&mut output).is_err());
        assert!(output.get_ref().is_empty());
    }
}
