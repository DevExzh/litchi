//! Read-side speaker-notes support for binary `PowerPoint` files.

use super::types::Slide;
use crate::consts::RecordType;
use crate::odraw::ShapeExt as _;
use crate::package::{Error, Result, SourceLimitKind, SourceLimits};
use crate::persist::PersistMapping;
use crate::records::{PayloadStore, Record};
use crate::shapes::ShapeEnum;
use once_cell::unsync::OnceCell;
use std::collections::HashMap;

const NOTES_LIST_INSTANCE: u16 = 2;
const SLIDE_ATOM_SIZE: usize = 24;
const NOTES_PERSIST_ATOM_SIZE: usize = 20;
const NOTES_ATOM_SIZE: usize = 8;

#[derive(Debug, Clone, Copy)]
pub(crate) struct NoteDescriptor {
    pub notes_id: u32,
    pub persist_id: u32,
    pub offset: usize,
    pub expected_slide_id: Option<u32>,
}

#[derive(Debug, Clone)]
pub(crate) enum NoteReferenceError {
    MissingId(u32),
    Invalid(String),
}

impl From<String> for NoteReferenceError {
    fn from(value: String) -> Self {
        Self::Invalid(value)
    }
}

/// The presentation's notes pages by `NotesId`, read once per presentation
/// from the `NotesListWithTextContainer`.
///
/// The slide directory builds it at open from the `DocumentContainer` it has
/// already parsed, so selecting a slide never parses the document again. A
/// notes list that cannot be read does not fail the open: the error is kept
/// and returned by [`Self::descriptor`] for each slide that names a notes
/// page.
#[derive(Debug, Clone, Default)]
pub(crate) struct NotesIndex {
    notes: HashMap<u32, u32>,
    error: Option<String>,
}

impl NotesIndex {
    /// Indexes the notes list of the live `DocumentContainer`, keeping a
    /// malformed list as the deferred error.
    pub(crate) fn from_document(document: &Record) -> Self {
        match Self::try_from_document(document) {
            Ok(index) => index,
            Err(error) => Self {
                error: Some(error.to_string()),
                ..Self::default()
            },
        }
    }

    fn try_from_document(document: &Record) -> Result<Self> {
        if document.record_type != RecordType::Document {
            return Err(Error::Corrupted(
                "live document persist object is not a DocumentContainer".to_string(),
            ));
        }
        let mut index = Self::default();
        let mut saw_notes_list = false;

        for list in document.extract_slide_list_with_texts() {
            let is_notes = list.get_instance() == NOTES_LIST_INSTANCE;
            if !is_notes {
                continue;
            }
            if saw_notes_list {
                return Err(Error::Corrupted(
                    "duplicate NotesListWithTextContainer".to_string(),
                ));
            }
            saw_notes_list = true;
            index
                .notes
                .try_reserve(list.children.len())
                .map_err(|_err| Error::AllocationFailed("PPT notes index"))?;

            for atom in &list.children {
                if atom.record_type != RecordType::SlidePersistAtom {
                    continue;
                }
                Self::validate_persist_atom(atom)?;
                let persist_id = read_u32(&atom.data, 0, "persistIdRef")?;
                let identifier = read_u32(&atom.data, 12, "slide/notes identifier")?;

                if persist_id == 0 {
                    return Err(Error::Corrupted(
                        "SlidePersistAtom has a null persistIdRef".to_string(),
                    ));
                }
                if !(0x100..=0x7fff_ffff).contains(&identifier) {
                    return Err(Error::Corrupted(format!(
                        "invalid NotesId {identifier:#010x}"
                    )));
                }
                if index.notes.insert(identifier, persist_id).is_some() {
                    return Err(Error::Corrupted(format!(
                        "duplicate NotesId {identifier:#010x}"
                    )));
                }
            }
        }

        Ok(index)
    }

    fn validate_persist_atom(atom: &Record) -> Result<()> {
        if atom.version != 0 || atom.instance != 0 || atom.data.len() != NOTES_PERSIST_ATOM_SIZE {
            return Err(Error::Corrupted(format!(
                "invalid SlidePersistAtom header or length: version={}, instance={}, length={}",
                atom.version,
                atom.instance,
                atom.data.len()
            )));
        }
        Ok(())
    }

    /// Locates the notes page of `slide`, whose directory entry names
    /// `slide_id`, which the notes page's `NotesAtom.slideIdRef` must match.
    pub(crate) fn descriptor(
        &self,
        slide: &Record,
        slide_id: u32,
        persist_mapping: &PersistMapping,
    ) -> std::result::Result<Option<NoteDescriptor>, NoteReferenceError> {
        let Some(slide_atom) = slide.find_child(RecordType::SlideAtom) else {
            return Err(NoteReferenceError::Invalid(
                "SlideContainer is missing SlideAtom".into(),
            ));
        };
        if slide_atom.data.len() != SLIDE_ATOM_SIZE {
            return Err(format!(
                "invalid SlideAtom length {}; expected {SLIDE_ATOM_SIZE}",
                slide_atom.data.len()
            )
            .into());
        }
        let notes_id = u32::from_le_bytes([
            slide_atom.data[16],
            slide_atom.data[17],
            slide_atom.data[18],
            slide_atom.data[19],
        ]);
        if notes_id == 0 {
            return Ok(None);
        }
        if let Some(error) = &self.error {
            return Err(error.clone().into());
        }
        let persist_id = self
            .notes
            .get(&notes_id)
            .copied()
            .ok_or(NoteReferenceError::MissingId(notes_id))?;
        let offset = persist_mapping
            .get_offset(persist_id)
            .ok_or_else(|| format!("notes persist ID {persist_id} has no directory entry"))?;
        let offset_usize = usize::try_from(offset)
            .map_err(|_err| format!("notes persist offset does not fit usize: {offset}"))?;

        Ok(Some(NoteDescriptor {
            notes_id,
            persist_id,
            offset: offset_usize,
            expected_slide_id: Some(slide_id),
        }))
    }
}

/// A notes page associated with a presentation slide.
pub struct SpeakerNotes {
    notes_id: u32,
    persist_id: u32,
    slide_id_ref: u32,
    record: Record,
    source_limits: SourceLimits,
    /// Lazily parsed shapes, together with the non-structural defects
    /// repaired while they were parsed.
    shapes: OnceCell<(Vec<ShapeEnum<'static>>, crate::leniency::ToleranceReport)>,
    text: OnceCell<String>,
}

impl SpeakerNotes {
    pub(crate) fn parse_with_limits(
        descriptor: NoteDescriptor,
        source: PayloadStore<'_>,
        limits: SourceLimits,
    ) -> Result<Self> {
        if descriptor
            .offset
            .checked_add(8)
            .is_none_or(|end| end > source.bytes().len())
        {
            return Err(Error::Corrupted(format!(
                "notes persist offset {} is outside the PowerPoint Document stream",
                descriptor.offset
            )));
        }
        let (record, _) = Record::parse_from_store_with_limits(source, descriptor.offset, limits)?;
        if record.record_type != RecordType::Notes || record.version != 0x0f || record.instance != 0
        {
            return Err(Error::Corrupted(format!(
                "persist ID {} does not resolve to a valid NotesContainer",
                descriptor.persist_id
            )));
        }
        let notes_atom = record
            .find_child(RecordType::NotesAtom)
            .ok_or_else(|| Error::Corrupted("NotesContainer is missing NotesAtom".to_string()))?;
        if notes_atom.version != 1
            || notes_atom.instance != 0
            || notes_atom.data.len() != NOTES_ATOM_SIZE
        {
            return Err(Error::Corrupted(format!(
                "invalid NotesAtom header or length: version={}, instance={}, length={}",
                notes_atom.version,
                notes_atom.instance,
                notes_atom.data.len()
            )));
        }
        let slide_id_ref = read_u32(&notes_atom.data, 0, "NotesAtom.slideIdRef")?;
        if slide_id_ref == 0 {
            return Err(Error::Corrupted(
                "notes slide has a null NotesAtom.slideIdRef".to_string(),
            ));
        }
        if descriptor
            .expected_slide_id
            .is_some_and(|expected| expected != slide_id_ref)
        {
            return Err(Error::Corrupted(format!(
                "NotesAtom.slideIdRef {slide_id_ref:#010x} does not match its slide"
            )));
        }

        Ok(Self {
            notes_id: descriptor.notes_id,
            persist_id: descriptor.persist_id,
            slide_id_ref,
            record,
            source_limits: limits,
            shapes: OnceCell::new(),
            text: OnceCell::new(),
        })
    }

    pub fn notes_id(&self) -> u32 {
        self.notes_id
    }

    pub fn persist_id(&self) -> u32 {
        self.persist_id
    }

    pub fn slide_id_ref(&self) -> u32 {
        self.slide_id_ref
    }

    /// Return this notes page's typed slide-level programmable tags (MS-PPT
    /// 2.5.19), when the `NotesContainer` carries a `SlideProgTagsContainer`.
    ///
    /// Tag payloads are inert: they are parsed and preserved, never executed,
    /// loaded, or resolved. Use
    /// [`crate::ProgTags::slide_extensions`] to decode the
    /// versioned binary-tag payloads into typed extension structs.
    ///
    /// # Errors
    ///
    /// Returns an error if the operation fails.
    pub fn programmable_tags(&self) -> Result<Option<crate::ProgTags>> {
        self.programmable_tags_with_limits(crate::ProgTagLimits::default())
    }

    /// Return notes programmable tags with caller-supplied resource limits.
    ///
    /// # Errors
    ///
    /// Returns an error if the operation fails.
    pub(crate) fn programmable_tags_with_limits(
        &self,
        limits: crate::ProgTagLimits,
    ) -> Result<Option<crate::ProgTags>> {
        crate::ProgTags::parse_slide(&self.record, limits)
    }

    /// Return the shapes drawn on this notes page.
    ///
    /// Shapes are parsed lazily on first access and then cached. Each
    /// returned shape is bound to its parsed source and refuses public
    /// mutation.
    ///
    /// Non-structural text-style defects repaired while the shapes are
    /// parsed (see [`crate::TextPropDefect`]) are recorded alongside the
    /// cached shapes; enumerate them with [`Self::tolerance_report`] or
    /// thread a report through [`Self::shapes_with_report`].
    ///
    /// # Errors
    ///
    /// Returns an error if the `PPDrawing` payload is malformed or a shape
    /// fails to decode.
    pub fn shapes(&self) -> Result<&[ShapeEnum<'static>]> {
        self.parsed_shapes().map(|(shapes, _)| shapes.as_slice())
    }

    /// Return the shapes drawn on this notes page, appending every
    /// non-structural defect repaired while they were parsed to `report`.
    ///
    /// Records the [`crate::TextPropDefect`] classes repaired while shape
    /// text is parsed, each located by this notes page's persist
    /// ID and the text box's shape ID. The shapes and their repairs are
    /// parsed once and cached together, so every call appends the same
    /// entries.
    ///
    /// # Errors
    ///
    /// Returns an error if the `PPDrawing` payload is malformed or a shape
    /// fails to decode.
    pub fn shapes_with_report(
        &self,
        report: &mut crate::leniency::ToleranceReport,
    ) -> Result<&[ShapeEnum<'static>]> {
        let (shapes, tolerance) = self.parsed_shapes()?;
        report.append(tolerance);
        Ok(shapes.as_slice())
    }

    /// Every non-structural defect repaired while this notes page's shapes
    /// were parsed (triggers parsing if not yet loaded).
    ///
    /// # Errors
    ///
    /// Returns an error if the `PPDrawing` payload is malformed or a shape
    /// fails to decode.
    pub fn tolerance_report(&self) -> Result<&crate::leniency::ToleranceReport> {
        self.parsed_shapes().map(|(_, tolerance)| tolerance)
    }

    fn parsed_shapes(
        &self,
    ) -> Result<&(Vec<ShapeEnum<'static>>, crate::leniency::ToleranceReport)> {
        self.shapes.get_or_try_init(|| self.parse_shapes())
    }

    /// Return the body text of this notes page.
    ///
    /// The text is extracted lazily on first access and then cached.
    ///
    /// # Errors
    ///
    /// Returns an error if the `PPDrawing` payload is malformed or the notes
    /// shape tree cannot be traversed.
    pub fn text(&self) -> Result<&str> {
        self.text
            .get_or_try_init(|| self.extract_notes_body_text())
            .map(String::as_str)
    }

    fn parse_shapes(&self) -> Result<(Vec<ShapeEnum<'static>>, crate::leniency::ToleranceReport)> {
        let mut report = crate::leniency::ToleranceReport::default();
        let Some(drawing) = self.record.find_child(RecordType::PPDrawing) else {
            return Ok((Vec::new(), report));
        };
        let drawing = crate::odraw::parse_drawing(
            &drawing.data,
            &crate::odraw::limits_for_source(self.source_limits),
        )?;
        report.append(drawing.tolerance_report());
        let parsed = drawing.into_shapes();
        let mut shapes = Vec::with_capacity(parsed.len());
        for (index, shape) in parsed.iter().enumerate() {
            if let Some(mut converted_shape) = Slide::<'static>::convert_odraw_to_shape_enum(
                shape,
                index,
                &[],
                self.source_limits,
                &mut report,
            )? {
                converted_shape.mark_source_bound_recursive();
                shapes.push(converted_shape);
            }
        }
        report.locate_from(
            0,
            crate::leniency::DefectLocation {
                persist_id: Some(self.persist_id),
                shape_id: None,
            },
        );
        Ok((shapes, report))
    }

    /// The `OfficeArt` shape identifiers of this notes page's body
    /// placeholders (`PlaceholderKind::NotesBody`), in drawing order: the
    /// shapes whose text [`Self::text`] joins.
    pub(crate) fn body_shape_ids(&self) -> Result<Vec<u32>> {
        let Some(drawing) = self.record.find_child(RecordType::PPDrawing) else {
            return Ok(Vec::new());
        };
        let shapes = crate::odraw::parse(
            &drawing.data,
            &crate::odraw::limits_for_source(self.source_limits),
        )?;
        let mut ids = Vec::new();
        let mut pending = shapes.iter().rev().collect::<Vec<_>>();
        let mut visited = 0usize;
        while let Some(current) = pending.pop() {
            visited = visited.checked_add(1).ok_or(Error::Limit {
                kind: SourceLimitKind::Events,
                observed: usize::MAX,
                maximum: self.source_limits.max_events(),
            })?;
            if visited > self.source_limits.max_events() {
                return Err(Error::Limit {
                    kind: SourceLimitKind::Events,
                    observed: visited,
                    maximum: self.source_limits.max_events(),
                });
            }
            if current
                .placeholder()?
                .is_some_and(|placeholder| placeholder.kind == crate::PlaceholderKind::NotesBody)
            {
                ids.push(current.id());
            }
            pending.extend(current.children().iter().rev());
        }
        Ok(ids)
    }

    fn extract_notes_body_text(&self) -> Result<String> {
        let Some(drawing) = self.record.find_child(RecordType::PPDrawing) else {
            return Ok(String::new());
        };
        let shapes = crate::odraw::parse(
            &drawing.data,
            &crate::odraw::limits_for_source(self.source_limits),
        )?;
        let mut text = Vec::new();
        let mut visited = 0usize;
        for shape in &shapes {
            collect_notes_body_text(
                shape,
                &mut text,
                &mut visited,
                self.source_limits.max_events(),
                self.source_limits.max_events().min(u32::MAX as usize) as u32,
                self.source_limits.max_depth(),
            )?;
        }
        Ok(text.join("\n"))
    }
}

fn collect_notes_body_text(
    shape: &litchi_odraw::shape::Shape<'_>,
    text: &mut Vec<String>,
    visited: &mut usize,
    max_shapes: usize,
    max_records: u32,
    max_depth: usize,
) -> Result<()> {
    let mut pending = vec![shape];
    while let Some(current) = pending.pop() {
        *visited = (*visited).checked_add(1).ok_or(Error::Limit {
            kind: SourceLimitKind::Events,
            observed: usize::MAX,
            maximum: max_shapes,
        })?;
        if *visited > max_shapes {
            return Err(Error::Limit {
                kind: SourceLimitKind::Events,
                observed: *visited,
                maximum: max_shapes,
            });
        }
        if current
            .placeholder()?
            .is_some_and(|placeholder| placeholder.kind == crate::PlaceholderKind::NotesBody)
            && let Some(textbox) = crate::odraw::textbox(current)?
            && let Some(value) = crate::odraw::text_from_textbox_payload_bounded(
                textbox.data(),
                max_records,
                max_depth,
            )?
            && !value.is_empty()
        {
            text.push(value);
        }
        pending.extend(current.children().iter().rev());
    }
    Ok(())
}

fn read_u32(data: &[u8], offset: usize, field: &str) -> Result<u32> {
    let end = offset
        .checked_add(4)
        .ok_or_else(|| Error::Corrupted(format!("{field} offset overflow")))?;
    let bytes = data
        .get(offset..end)
        .ok_or_else(|| Error::Corrupted(format!("truncated {field}")))?;
    Ok(u32::from_le_bytes([bytes[0], bytes[1], bytes[2], bytes[3]]))
}

#[cfg(test)]
mod tests {
    use super::*;
    use crate::raw::Reader;

    fn record(version: u16, instance: u16, record_type: u16, data: &[u8]) -> Vec<u8> {
        let mut bytes = Vec::with_capacity(8 + data.len());
        bytes.extend_from_slice(&(version | (instance << 4)).to_le_bytes());
        bytes.extend_from_slice(&record_type.to_le_bytes());
        bytes.extend_from_slice(&u32::try_from(data.len()).unwrap().to_le_bytes());
        bytes.extend_from_slice(data);
        bytes
    }

    fn persist_atom(persist_id: u32, identifier: u32) -> Vec<u8> {
        let mut data = Vec::with_capacity(20);
        data.extend_from_slice(&persist_id.to_le_bytes());
        data.extend_from_slice(&0u32.to_le_bytes());
        data.extend_from_slice(&0u32.to_le_bytes());
        data.extend_from_slice(&identifier.to_le_bytes());
        data.extend_from_slice(&0u32.to_le_bytes());
        record(0, 0, 0x03f3, &data)
    }

    fn document_with_notes(entries: &[(u32, u32)]) -> Vec<u8> {
        let children: Vec<u8> = entries
            .iter()
            .flat_map(|&(persist_id, notes_id)| persist_atom(persist_id, notes_id))
            .collect();
        let notes_list = record(0x0f, 2, 0x0ff0, &children);
        record(0x0f, 0, 0x03e8, &notes_list)
    }

    fn build(document: &[u8]) -> Result<NotesIndex> {
        let (document, _) =
            Record::parse(document, 0, &SourceLimits::default()).expect("parse synthetic document");
        NotesIndex::try_from_document(&document)
    }

    #[test]
    fn notes_repeats_report_the_persist_shape_and_property() {
        let drawing = include_bytes!("../../../../test-data/ole/officeart/repeated-fill.bin");
        let mut children = record(1, 0, 0x03f1, &[0, 1, 0, 0, 0, 0, 0, 0]);
        children.extend(record(15, 0, 0x040c, drawing));
        let notes = record(15, 0, 0x03f0, &children);
        let notes = SpeakerNotes::parse_with_limits(
            NoteDescriptor {
                notes_id: 257,
                persist_id: 3,
                offset: 0,
                expected_slide_id: Some(256),
            },
            PayloadStore::Owned(&notes),
            Default::default(),
        )
        .unwrap();
        let report = notes.tolerance_report().unwrap();
        let d = report.defects();
        assert_eq!(d.len(), 1);
        assert_eq!(
            d[0].defect,
            crate::Defect::Shape(crate::ShapeDefect::DuplicateProperty)
        );
        assert_eq!(
            (
                d[0].location.persist_id,
                d[0].location.shape_id,
                d[0].context
            ),
            (Some(3), Some(1026), 0x181)
        );
    }

    #[test]
    fn notes_index_uses_ids_not_list_order() {
        let index =
            build(&document_with_notes(&[(9, 0x345), (7, 0x123)])).expect("valid notes index");
        assert_eq!(index.notes.get(&0x123), Some(&7));
        assert_eq!(index.notes.get(&0x345), Some(&9));
    }

    #[test]
    fn notes_index_rejects_duplicate_and_malformed_atoms() {
        let duplicate = document_with_notes(&[(7, 0x123), (9, 0x123)]);
        assert!(build(&duplicate).is_err());

        let malformed = record(0, 0, 0x03f3, &[0; 16]);
        let notes_list = record(0x0f, 2, 0x0ff0, &malformed);
        let document = record(0x0f, 0, 0x03e8, &notes_list);
        assert!(build(&document).is_err());

        // A malformed list is kept as the error of every slide with notes,
        // and slides without notes are unaffected.
        let (document, _) = Record::parse(&document, 0, &SourceLimits::default()).unwrap();
        let deferred = NotesIndex::from_document(&document);
        let mut slide_atom_data = [0u8; SLIDE_ATOM_SIZE];
        let without_notes = record(0x0f, 0, 0x03ee, &record(2, 0, 0x03ef, &slide_atom_data));
        let (without_notes, _) =
            Record::parse(&without_notes, 0, &SourceLimits::default()).unwrap();
        assert!(matches!(
            deferred.descriptor(&without_notes, 256, &PersistMapping::new()),
            Ok(None)
        ));
        slide_atom_data[16..20].copy_from_slice(&0x345u32.to_le_bytes());
        let with_notes = record(0x0f, 0, 0x03ee, &record(2, 0, 0x03ef, &slide_atom_data));
        let (with_notes, _) = Record::parse(&with_notes, 0, &SourceLimits::default()).unwrap();
        assert!(
            deferred
                .descriptor(&with_notes, 256, &PersistMapping::new())
                .is_err()
        );
    }

    #[test]
    fn notes_index_rejects_dangling_persist_reference() {
        let index = build(&document_with_notes(&[(9, 0x345)])).expect("valid notes index");
        let mut slide_atom_data = [0u8; SLIDE_ATOM_SIZE];
        slide_atom_data[16..20].copy_from_slice(&0x345u32.to_le_bytes());
        let slide_atom = record(2, 0, 0x03ef, &slide_atom_data);
        let slide_bytes = record(0x0f, 0, 0x03ee, &slide_atom);
        let (slide, _) = Record::parse(&slide_bytes, 0, &SourceLimits::default())
            .expect("parse synthetic slide");
        let error = index
            .descriptor(&slide, 4, &PersistMapping::new())
            .expect_err("dangling persist reference must fail");
        assert!(
            matches!(error, NoteReferenceError::Invalid(message) if message.contains("no directory entry"))
        );
        let missing = build(&document_with_notes(&[])).unwrap();
        assert!(matches!(
            missing.descriptor(&slide, 4, &PersistMapping::new()),
            Err(NoteReferenceError::MissingId(0x345))
        ));
    }

    #[test]
    fn poi_basic_fixture_exposes_exact_speaker_notes() {
        let path = concat!(
            env!("CARGO_MANIFEST_DIR"),
            "/../../test-data/poi/test-data/slideshow/basic_test_ppt_file.ppt"
        );
        let mut package = Reader::open(path).expect("open POI fixture");
        let presentation = package.presentation().expect("parse POI fixture");
        let slides = presentation.slides().expect("read slides");
        let mut notes = Vec::new();
        for slide in &slides {
            if let Some(value) = slide.speaker_notes().expect("read speaker notes") {
                notes.push(value.text().expect("extract notes text").to_string());
            }
        }
        assert_eq!(
            notes,
            [
                "These are the notes for page 1",
                "These are the notes on page two, again lacking formatting",
            ]
        );
    }

    #[test]
    fn writer_notes_round_trip_through_reader_api() {
        let mut writer = crate::writer::Builder::new();
        let slide = writer.add_slide().expect("add slide");
        let notes_page = crate::writer::NotesPage::simple(0, "reader writer notes round trip")
            .with_header("excluded notes header")
            .with_footer("excluded notes footer");
        writer.set_notes_page(slide, notes_page).expect("set notes");
        let path = std::env::temp_dir().join(format!(
            "litchi-ppt-notes-{}-{}.ppt",
            std::process::id(),
            slide
        ));
        writer
            .build()
            .expect("build presentation")
            .save(&path)
            .expect("write presentation");

        let mut package = Reader::open(&path).expect("open written presentation");
        let presentation = package.presentation().expect("parse written presentation");
        let slides = presentation.slides().expect("read written slides");
        let notes = slides[0]
            .speaker_notes()
            .expect("read written notes")
            .expect("notes exist");
        assert_eq!(
            notes.text().expect("extract written notes"),
            "reader writer notes round trip"
        );
        let _removed = std::fs::remove_file(path);
    }

    #[test]
    fn parsed_notes_shape_clone_refuses_public_mutation() {
        use crate::shapes::{Mutation, MutationError, Shape, ShapeEnum};

        let path = concat!(
            env!("CARGO_MANIFEST_DIR"),
            "/../../test-data/poi/test-data/slideshow/basic_test_ppt_file.ppt"
        );
        let package = Reader::open(path);
        assert!(package.is_ok());
        let Ok(mut opened_package) = package else {
            return;
        };
        let presentation = opened_package.presentation();
        assert!(presentation.is_ok());
        let Ok(parsed_presentation) = presentation else {
            return;
        };
        let slides = parsed_presentation.slides();
        assert!(slides.is_ok());
        let Ok(parsed_slides) = slides else {
            return;
        };

        let mut candidate = None;
        'slides: for slide in &parsed_slides {
            let notes = slide.speaker_notes();
            assert!(notes.is_ok());
            let Ok(Some(parsed_notes)) = notes else {
                continue;
            };
            let shapes = parsed_notes.shapes();
            assert!(shapes.is_ok());
            let Ok(notes_shapes) = shapes else {
                continue;
            };
            for shape in notes_shapes {
                if !matches!(
                    shape,
                    ShapeEnum::TextBox(_) | ShapeEnum::Placeholder(_) | ShapeEnum::AutoShape(_)
                ) {
                    continue;
                }
                let text = shape.text();
                assert!(text.is_ok());
                let Ok(shape_text) = text else {
                    continue;
                };
                if !shape_text.is_empty() {
                    candidate = Some(shape.clone());
                    break 'slides;
                }
            }
        }

        assert!(candidate.is_some());
        let Some(mut shape) = candidate else {
            return;
        };
        let before_text = shape.text();
        assert!(before_text.is_ok());
        let Ok(text_before_mutation) = before_text else {
            return;
        };
        let before_fill = match &shape {
            ShapeEnum::TextBox(text_box) => text_box.properties().fill_color,
            ShapeEnum::Placeholder(placeholder) => placeholder.properties().fill_color,
            ShapeEnum::AutoShape(auto_shape) => auto_shape.properties().fill_color,
            ShapeEnum::Picture(_)
            | ShapeEnum::Table(_)
            | ShapeEnum::Group(_)
            | ShapeEnum::Line(_) => {
                return;
            },
        };
        let mutation = match &mut shape {
            ShapeEnum::TextBox(text_box) => Shape::set_fill_color(text_box, Some(0x0012_3456)),
            ShapeEnum::Placeholder(placeholder) => {
                Shape::set_fill_color(placeholder, Some(0x0012_3456))
            },
            ShapeEnum::AutoShape(auto_shape) => {
                Shape::set_fill_color(auto_shape, Some(0x0012_3456))
            },
            ShapeEnum::Picture(_)
            | ShapeEnum::Table(_)
            | ShapeEnum::Group(_)
            | ShapeEnum::Line(_) => {
                return;
            },
        };

        assert_eq!(
            mutation,
            Err(MutationError::SourceBound {
                mutation: Mutation::Fill,
            })
        );
        let after_text = shape.text();
        assert!(after_text.is_ok());
        let Ok(text_after_mutation) = after_text else {
            return;
        };
        assert_eq!(text_after_mutation, text_before_mutation);
        let after_fill = match &shape {
            ShapeEnum::TextBox(text_box) => text_box.properties().fill_color,
            ShapeEnum::Placeholder(placeholder) => placeholder.properties().fill_color,
            ShapeEnum::AutoShape(auto_shape) => auto_shape.properties().fill_color,
            ShapeEnum::Picture(_)
            | ShapeEnum::Table(_)
            | ShapeEnum::Group(_)
            | ShapeEnum::Line(_) => {
                return;
            },
        };
        assert_eq!(after_fill, before_fill);
    }
}
