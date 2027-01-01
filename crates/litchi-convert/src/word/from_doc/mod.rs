//! DOC to model: lowers a `litchi_doc` package into a [`Document`].

mod props;
mod stories;
#[cfg(test)]
pub(crate) use stories::BLIP_DECODES;
pub(super) use stories::merge_text;
mod styles;
mod tables;
mod watermark;

use std::collections::{BTreeMap, HashMap};
use std::io::Cursor;

use litchi_core::{FileFormat, Position};
use litchi_doc::body_text::Story as DocStory;
use litchi_doc::parts::pap::{ParagraphFlags, ParagraphProperties};

use crate::error::{Error, Result};
use crate::report::{Category, Location, Reason, Recorder, Story};
use crate::word::model::{
    Block, CellTextDirection, Columns, Document, DocumentGrid, Inline, LineNumberRestart,
    LineNumbering, NumberFormat, ParaProps, Paragraph, Protection, RunProps, Section, SectionProps,
    SectionStart, SectionVerticalAlign, Settings,
};

/// Reads `package` into the model, recording what the model cannot hold.
/// Returns the source main-story text for the fidelity check when a table
/// required decoding every paragraph in that story.
pub(super) fn read(
    package: &litchi_doc::Package,
    recorder: &mut Recorder<'_>,
    resources: Option<&mut litchi_docx::compose::CompositionResources>,
) -> Result<(Document, Option<String>)> {
    let document = package.document();
    let mut reader = Reader::new(&document, recorder);
    // An unreadable property-set stream costs only the properties it
    // supplies: the other stream's are carried.
    let unreadable = package.unreadable_property_set();
    if let Some(stream) = unreadable {
        reader.recorder.unreadable_property_set(stream, true)?;
        reader.model.metadata = package.readable_metadata().clone();
    } else {
        reader.model.metadata = package
            .metadata()
            .map_err(|error| Error::read(FileFormat::Doc, error))?
            .clone();
    }
    if unreadable != Some("\u{5}DocumentSummaryInformation") {
        reader.model.custom_props =
            custom_properties(package, &mut reader.model.metadata, reader.recorder)?;
    }
    reader.read_numbering()?;
    reader.read_styles()?;
    reader.read_notes_and_comments()?;
    reader.read_body()?;
    if resources.is_some() && !document.header_shape_positions().is_empty() {
        reader.watermarks = watermark::Headers::read(&document, reader.recorder)?;
    }
    reader.read_sections()?;
    if let (Some(target), Some(headers)) = (resources, reader.watermarks.take()) {
        *target = headers.output;
    }
    reader.read_settings();
    if let Some(vba) = vba_payload(package)? {
        reader.model.vba_project = Some(vba);
    }
    reader.report_unsupported(package)?;
    Ok((reader.model, reader.main_source_text))
}

/// Extract the inert `Macros` CFB subtree as a standalone `vbaProject.bin`
/// payload. The stream bytes are copied without interpreting or executing VBA.
fn vba_payload(package: &litchi_doc::Package) -> Result<Option<Vec<u8>>> {
    // A file stored without a compound file has no `Macros` storage.
    if package.is_flat_file() {
        return Ok(None);
    }
    package.source_version().map_err(read_error)?;
    // DOC project discovery requires a direct child of Macros/VBA. The
    // retained directory can rule out that storage before copying the file.
    if !package.shared_source().exists(&["Macros", "VBA"]) {
        return Ok(None);
    }
    let bytes = package.to_bytes().map_err(read_error)?;
    let reader = litchi_doc::raw::Reader::from_bytes(&bytes).map_err(read_error)?;
    let Some(storage) = reader.vba_project_storage() else {
        return Ok(None);
    };
    let root = storage.project_root_path().to_vec();
    let mut ole = reader.into_ole_file();
    let streams = ole.list_streams();
    let mut writer = litchi_cfb::writer::OleWriter::new();
    for path in streams {
        if path.len() <= root.len() || path[..root.len()] != root[..] {
            continue;
        }
        let relative = &path[root.len()..];
        if relative.is_empty() {
            continue;
        }
        let source_refs = path.iter().map(String::as_str).collect::<Vec<_>>();
        let relative_refs = relative.iter().map(String::as_str).collect::<Vec<_>>();
        for depth in 1..relative_refs.len() {
            writer
                .create_storage(&relative_refs[..depth])
                .map_err(|error| Error::read(FileFormat::Doc, litchi_doc::Error::from(error)))?;
        }
        let data = ole
            .open_stream(&source_refs)
            .map_err(|error| Error::read(FileFormat::Doc, litchi_doc::Error::from(error)))?;
        writer
            .create_stream(&relative_refs, &data)
            .map_err(|error| Error::read(FileFormat::Doc, litchi_doc::Error::from(error)))?;
    }
    let mut output = Cursor::new(Vec::new());
    writer
        .write_to(&mut output)
        .map_err(|error| Error::read(FileFormat::Doc, litchi_doc::Error::from(error)))?;
    Ok(Some(output.into_inner()))
}

/// Read only the property stream from the retained container. Creating an
/// editable property-set snapshot would copy the file and reopen its Word streams.
fn custom_properties(
    package: &litchi_doc::Package,
    metadata: &mut litchi_core::Metadata,
    recorder: &mut Recorder<'_>,
) -> Result<Option<litchi_ooxml_common::custom::Props>> {
    use litchi_ole_common::property_set::{
        Binding, SharedPropertySetReader, USER_DEFINED_PROPERTIES_FMTID, user_defined,
    };
    if package.is_flat_file() {
        return Ok(None);
    }
    let source = package.shared_source();
    let stream = match source.property_set(Binding::DocumentSummaryInformation) {
        Ok(stream) => stream,
        Err(litchi_ole_common::Error::Cfb(litchi_cfb::OleError::StreamNotFound)) => {
            return Ok(None);
        },
        Err(litchi_ole_common::Error::Cfb(litchi_cfb::OleError::InvalidFormat(_))) => {
            recorder.dropped(
                Category::Metadata,
                Location::Document,
                Reason::UnreadableSource,
            )?;
            return Ok(None);
        },
        Err(error) => return Err(read_error(error.into())),
    };
    let Some(section) = stream.section(USER_DEFINED_PROPERTIES_FMTID) else {
        return Ok(None);
    };
    let mut custom = litchi_ooxml_common::custom::Props::new();
    for (name, value) in section.named_properties() {
        // [MS-OSHARED] 2.3.3.2.3.2 requires readers to ignore this legacy GUID.
        if name.eq_ignore_ascii_case("_PID_GUID") {
            continue;
        }
        if name.eq_ignore_ascii_case(user_defined::LINK_BASE) {
            match user_defined::Properties::new(section, Default::default())
                .and_then(|p| p.link_base())
            {
                Ok(Some(base)) => metadata.hyperlink_base = Some(base.value().to_owned()),
                Err(error @ litchi_ole_common::Error::Limit { .. }) => {
                    return Err(read_error(error.into()));
                },
                _ => recorder.dropped(
                    Category::Metadata,
                    Location::Document,
                    Reason::UnreadableSource,
                )?,
            }
            continue;
        }
        if !super::reserved_custom_name(name)
            && let Some(value) = custom_value(value)
            && !custom.contains(name)
            && custom.insert(name, value).is_ok()
        {
            continue;
        }
        let reason = if name.eq_ignore_ascii_case(user_defined::HYPERLINKS) {
            // The binary hyperlink directory belongs in the extended HLinks
            // vector. A scalar custom property cannot represent it.
            Reason::NotYetSupported
        } else {
            Reason::NotRepresentable
        };
        recorder.dropped(Category::Metadata, Location::Document, reason)?;
    }
    Ok((!custom.is_empty()).then_some(custom))
}

fn custom_value(
    value: &litchi_ole_common::property_set::Value,
) -> Option<litchi_ooxml_common::custom::Value> {
    use litchi_ole_common::property_set::{Value, summary_information::FileTime};
    use litchi_ooxml_common::custom::Value as Custom;
    Some(match value {
        Value::Empty => Custom::Empty,
        Value::Lpstr(v) | Value::Lpwstr(v) | Value::Bstr(v) => Custom::Text(v.clone()),
        Value::I1(v) => Custom::I32(i32::from(*v)),
        Value::UI1(v) => Custom::I32(i32::from(*v)),
        Value::I2(v) => Custom::I32(i32::from(*v)),
        Value::UI2(v) => Custom::I32(i32::from(*v)),
        Value::I4(v) | Value::Int(v) => Custom::I32(*v),
        Value::UI4(v) | Value::UInt(v) => Custom::I64(i64::from(*v)),
        Value::I8(v) => Custom::I64(*v),
        Value::UI8(v) => Custom::I64(i64::try_from(*v).ok()?),
        Value::R4(v) => Custom::F32(*v),
        Value::R8(v) => Custom::F64(*v),
        Value::Bool(v) => Custom::Bool(*v),
        Value::Filetime(v) => Custom::Time(FileTime::from_raw(*v).date_time()?),
        _ => return None,
    })
}

/// Converts a `litchi_doc` read error.
fn read_error(error: litchi_doc::Error) -> Error {
    Error::read(FileFormat::Doc, error)
}

/// A pending range mark at a character position.
#[derive(Debug, Clone, PartialEq, Eq)]
enum Mark {
    BookmarkStart { id: u32, name: String },
    BookmarkEnd { id: u32 },
    CommentStart { index: usize },
    CommentEnd { index: usize },
}

impl Mark {
    /// Ends sort before starts at one position.
    const fn order(&self) -> u8 {
        match self {
            Self::BookmarkEnd { .. } | Self::CommentEnd { .. } => 0,
            Self::BookmarkStart { .. } | Self::CommentStart { .. } => 1,
        }
    }
}

struct Reader<'d, 'r, 'o> {
    document: &'d litchi_doc::Document,
    recorder: &'r mut Recorder<'o>,
    model: Document,
    /// Complete source text when reading a table already decoded all main-story paragraphs.
    main_source_text: Option<String>,
    fonts: HashMap<u16, Option<String>>,
    /// Stylesheet index to model style index.
    styles: HashMap<u16, usize>,
    /// Resolved run formatting of a (paragraph style, character style) pair.
    run_bases: HashMap<(u16, Option<u16>), RunProps>,
    // Styles with formatting whose transfer differs from the inline view.
    adjusted_styles: std::collections::HashSet<u16>,
    /// Resolved paragraph formatting of a paragraph style.
    para_bases: HashMap<u16, (ParaProps, ParagraphProperties)>,
    /// One-based `ilfo` to list instance index.
    lists: HashMap<u16, usize>,
    /// Main-story reference position to footnote, endnote and comment index.
    footnote_refs: HashMap<u32, usize>,
    endnote_refs: HashMap<u32, usize>,
    comment_refs: HashMap<u32, usize>,
    /// The first character position of each footnote, endnote and comment
    /// text, by index; `None` for an empty one.
    note_ranges: [Vec<Option<(u32, u32)>>; 3],
    /// For each header and footer kind, the section whose story the last
    /// converted section shows.
    header_sources: [Option<usize>; 6],
    watermarks: Option<Box<watermark::Headers>>,
    marks: BTreeMap<u32, Vec<Mark>>,
    /// Comment marks at the end of a main-story paragraph. A missing
    /// destination gets a body paragraph when the main story is complete.
    comment_tails: BTreeMap<Option<u32>, Vec<Inline>>,
    /// Picture offset or drawing shape id to model image index.
    images: HashMap<(bool, u32), usize>,
    /// What decoding each stored BLIP gave, so that each is decoded once.
    blips: HashMap<stories::BlipKey, stories::BlipState>,
    blip_hasher: std::collections::hash_map::RandomState,
    /// Decoded picture bytes the conversion may still hold.
    image_budget: u64,
    paragraph_counter: HashMap<Story, usize>,
    last_frame: Option<(stories::Frame, usize)>,
    /// Character positions of section marks.
    section_marks: std::collections::HashSet<u32>,
    /// The text boxes written to the model, by header story and shape id.
    written_text_boxes: std::collections::HashSet<(bool, u32)>,
}

impl<'d, 'r, 'o> Reader<'d, 'r, 'o> {
    fn new(document: &'d litchi_doc::Document, recorder: &'r mut Recorder<'o>) -> Self {
        let image_budget = recorder.options().limits.max_output_bytes;
        Self {
            document,
            recorder,
            model: Document::default(),
            main_source_text: None,
            fonts: HashMap::new(),
            styles: HashMap::new(),
            run_bases: HashMap::new(),
            adjusted_styles: std::collections::HashSet::new(),
            para_bases: HashMap::new(),
            lists: HashMap::new(),
            footnote_refs: HashMap::new(),
            endnote_refs: HashMap::new(),
            comment_refs: HashMap::new(),
            note_ranges: Default::default(),
            header_sources: [None; 6],
            watermarks: None,
            marks: BTreeMap::new(),
            comment_tails: BTreeMap::new(),
            images: HashMap::new(),
            blips: HashMap::new(),
            blip_hasher: std::collections::hash_map::RandomState::new(),
            image_budget,
            paragraph_counter: HashMap::new(),
            last_frame: None,
            section_marks: document
                .sections()
                .iter()
                .map(|section| section.end_cp.saturating_sub(1))
                .collect(),
            written_text_boxes: std::collections::HashSet::new(),
        }
    }

    fn next_location(&mut self, story: Story) -> Location {
        let counter = self.paragraph_counter.entry(story).or_insert(0);
        let index = *counter;
        *counter += 1;
        Location::Paragraph { story, index }
    }

    /// The base run formatting of a run in a paragraph of style `paragraph`
    /// with character style `character`.
    fn run_base(&mut self, paragraph: u16, character: Option<u16>) -> RunProps {
        if let Some(base) = self.run_bases.get(&(paragraph, character)) {
            return base.clone();
        }
        let (chp, adjusted) = self
            .document
            .conversion_style(Some(paragraph), character)
            .unwrap_or_default();
        if adjusted && character.is_none() {
            self.adjusted_styles.insert(paragraph);
        }
        let base = props::run_props(&chp, &*self);
        self.run_bases.insert((paragraph, character), base.clone());
        base
    }

    /// The base paragraph formatting of paragraph style `style`.
    fn para_base(&mut self, style: u16) -> &(ParaProps, ParagraphProperties) {
        self.para_bases.entry(style).or_insert_with(|| {
            let (pap, stated) = self
                .document
                .stylesheet()
                .and_then(|stylesheet| stylesheet.resolve_paragraph_style_sprms(style).ok())
                .and_then(|(_, papx, _)| {
                    let pap = ParagraphProperties::from_sprm(&papx).ok()?;
                    Some((pap, ParagraphFlags::from_sprm(&papx)))
                })
                .unwrap_or_default();
            (props::para_props(&pap, stated), pap)
        })
    }

    fn read_notes_and_comments(&mut self) -> Result<()> {
        match self.document.footnotes() {
            Ok(notes) => {
                for (index, note) in notes.iter().enumerate() {
                    self.footnote_refs.insert(note.reference_position, index);
                }
                self.note_ranges[NoteStory::Footnote.slot()] = notes
                    .iter()
                    .map(|note| text_range(&note.paragraphs))
                    .collect();
                self.model.footnotes = vec![Default::default(); notes.len()];
            },
            Err(_) => self.unreadable(Category::FootnotesEndnotes)?,
        }
        match self.document.endnotes() {
            Ok(notes) => {
                for (index, note) in notes.iter().enumerate() {
                    self.endnote_refs.insert(note.reference_position, index);
                }
                self.note_ranges[NoteStory::Endnote.slot()] = notes
                    .iter()
                    .map(|note| text_range(&note.paragraphs))
                    .collect();
                self.model.endnotes = vec![Default::default(); notes.len()];
            },
            Err(_) => self.unreadable(Category::FootnotesEndnotes)?,
        }
        match self.document.comments() {
            Ok(comments) => {
                self.note_ranges[NoteStory::Comment.slot()] = comments
                    .iter()
                    .map(|comment| text_range(&comment.paragraphs))
                    .collect();
                self.read_comment_anchors(&comments)?;
                for comment in &comments {
                    let date = comment
                        .extended_metadata
                        .as_ref()
                        .and_then(|metadata| metadata.modified_at)
                        .filter(|date| date.year > 0 && date.month > 0 && date.day > 0)
                        .map(|date| crate::word::model::CommentDate {
                            year: date.year,
                            month: date.month,
                            day: date.day,
                            hour: date.hour,
                            minute: date.minute,
                        });
                    self.model.comments.push(crate::word::model::Comment {
                        author: comment.author.clone(),
                        initials: comment.initials.clone(),
                        date,
                        blocks: Vec::new(),
                    });
                }
            },
            Err(_) => self.unreadable(Category::Comments)?,
        }
        match self.document.bookmarks() {
            Ok(bookmarks) => {
                for (id, bookmark) in bookmarks.into_iter().enumerate() {
                    let Ok(id) = u32::try_from(id) else { break };
                    self.marks
                        .entry(bookmark.start)
                        .or_default()
                        .push(Mark::BookmarkStart {
                            id,
                            name: bookmark.name.clone(),
                        });
                    self.marks
                        .entry(bookmark.end)
                        .or_default()
                        .push(Mark::BookmarkEnd { id });
                    self.recorder.converted(Category::Bookmarks, 1);
                }
            },
            Err(_) => self.unreadable(Category::Bookmarks)?,
        }
        for marks in self.marks.values_mut() {
            marks.sort_by_key(Mark::order);
        }
        Ok(())
    }

    fn unreadable(&mut self, category: Category) -> Result<()> {
        self.recorder
            .dropped(category, Location::Document, Reason::UnreadableSource)
    }

    /// Place intact attachments in the main story and keep a damaged
    /// attachment's reference at the end of its resolved body paragraph.
    fn read_comment_anchors(&mut self, comments: &[litchi_doc::Comment]) -> Result<()> {
        let main_end = self.document.fib().get_main_doc_range().1;
        let needs_paragraphs = comments.iter().any(|comment| {
            comment.reference_position >= main_end
                || comment.range_end.is_some_and(|end| end >= main_end)
        });
        let paragraphs = if needs_paragraphs {
            self.body_paragraph_ranges()?
        } else {
            Vec::new()
        };
        let paragraph_end = |cp| {
            let after = paragraphs.partition_point(|range| range.start() <= cp);
            paragraphs[..after].last().map(|range| range.end())
        };
        for (index, comment) in comments.iter().enumerate() {
            let range = comment.range_start.zip(comment.range_end);
            let in_body = range.filter(|&(start, end)| start < main_end && end <= main_end);
            if let Some((start, end)) = in_body {
                self.marks
                    .entry(start)
                    .or_default()
                    .push(Mark::CommentStart { index });
                if end == main_end {
                    // This exclusive boundary can also be the first CP of a note.
                    self.comment_tails
                        .entry(paragraph_end(end))
                        .or_default()
                        .push(Inline::CommentEnd { index });
                } else {
                    self.marks
                        .entry(end)
                        .or_default()
                        .push(Mark::CommentEnd { index });
                }
            }
            if comment.reference_position < main_end && range == in_body {
                self.comment_refs.insert(comment.reference_position, index);
            } else {
                self.recorder.degraded(
                    Category::Comments,
                    Location::Note {
                        story: Story::Comment,
                        index,
                    },
                    Reason::Approximated,
                )?;
                let anchor = comment.range_start.unwrap_or(comment.reference_position);
                self.comment_tails
                    .entry(paragraph_end(anchor))
                    .or_default()
                    .push(Inline::CommentReference {
                        index,
                        props: RunProps::default(),
                    });
            }
        }
        Ok(())
    }

    /// The paragraphs addressable as DOC comment anchors, in CP order.
    /// Row marks and nested table paragraphs have no direct cell paragraph path.
    fn body_paragraph_ranges(&self) -> Result<Vec<litchi_doc::CpRange>> {
        use litchi_doc::StoryBlockKind;
        let blocks = self.document.body_blocks().map_err(read_error)?;
        let mut ranges = Vec::new();
        for block in blocks.iter() {
            match block.kind() {
                StoryBlockKind::Paragraph => ranges.push(block.cp_range()),
                StoryBlockKind::Table => {
                    if let Some(table) = blocks
                        .table(position(block.ordinal()))
                        .map_err(read_error)?
                    {
                        for row in table.rows().map_err(read_error)? {
                            for cell in row.cells().map_err(read_error)? {
                                ranges.extend(
                                    cell.paragraphs()
                                        .map_err(read_error)?
                                        .iter()
                                        .filter_map(litchi_doc::Paragraph::cp_range),
                                );
                            }
                        }
                    }
                },
                _ => {},
            }
        }
        Ok(ranges)
    }

    fn read_body(&mut self) -> Result<()> {
        let blocks = self.read_story(DocStory::Main, None)?;
        self.model.body = blocks;
        if !self.comment_tails.is_empty() {
            let inlines = std::mem::take(&mut self.comment_tails)
                .into_values()
                .flatten()
                .collect();
            self.model.body.push(Block::Paragraph(Paragraph {
                inlines,
                ..Paragraph::default()
            }));
        }
        for (story, kind) in [
            (DocStory::Footnote, NoteStory::Footnote),
            (DocStory::Endnote, NoteStory::Endnote),
            (DocStory::Comment, NoteStory::Comment),
        ] {
            self.read_note_story(story, kind)?;
        }
        Ok(())
    }

    fn read_sections(&mut self) -> Result<()> {
        let sections = self.document.sections();
        let ends = if sections.len() <= 1 {
            Vec::new()
        } else {
            self.body_block_ends()?
        };
        let count = sections.len().max(1);
        for (index, section) in sections.iter().enumerate() {
            let end = if index + 1 == count {
                self.model.body.len()
            } else {
                ends.partition_point(|&end| end <= section.end_cp)
            };
            let header_section = if index + 1 == count {
                self.document
                    .header_footer_section_count()
                    .saturating_sub(1)
                    .max(index)
            } else {
                index
            };
            if section.behavior.right_to_left_gutter {
                self.recorder.dropped(
                    Category::Sections,
                    Location::Section { index },
                    Reason::NotRepresentable,
                )?;
            }
            let location = Location::Section { index };
            if matches!(
                section.text_flow,
                litchi_doc::TextFlow::TopToBottomNonAsian
                    | litchi_doc::TextFlow::HorizontalAsian
                    | litchi_doc::TextFlow::VerticalNonAsian
            ) {
                self.recorder.degraded(
                    Category::Sections,
                    location,
                    Reason::UnmappedSourceItem {
                        name: format!("sprmSTextFlow.{:?}", section.text_flow),
                    },
                )?;
            }
            if section.page_borders != Default::default() {
                self.recorder
                    .unmapped(Category::Sections, location, "SEPX.pageBorders")?;
            }
            if section.paper != Default::default() {
                self.recorder.unmapped(
                    Category::PrintSettings,
                    location,
                    "SEPX.paperSourceAndKind",
                )?;
            }
            if section.notes != Default::default() {
                self.recorder.unmapped(
                    Category::FootnotesEndnotes,
                    location,
                    "SEPX.noteSettings",
                )?;
            }
            if section.page_grid.character_pitch_adjustment != 0 {
                self.recorder.unmapped(
                    Category::Sections,
                    location,
                    "SEPX.characterPitchAdjustment",
                )?;
            }
            let (headers, footers) = self.read_headers_footers(header_section)?;
            self.model.sections.push(Section {
                end,
                props: section_props(section),
                headers,
                footers,
            });
            self.recorder.converted(Category::Sections, 1);
        }
        if sections.is_empty() {
            let header_section = self
                .document
                .header_footer_section_count()
                .saturating_sub(1);
            let (headers, footers) = self.read_headers_footers(header_section)?;
            self.model.sections.push(Section {
                end: self.model.body.len(),
                props: SectionProps::default(),
                headers,
                footers,
            });
            self.recorder.converted(Category::Sections, 1);
        }
        // Section ends must not decrease.
        let mut floor = 0;
        for section in &mut self.model.sections {
            section.end = section.end.max(floor);
            floor = section.end;
        }
        Ok(())
    }

    /// The end CP of every main-story block.
    fn body_block_ends(&self) -> Result<Vec<u32>> {
        let blocks = self.document.body_blocks().map_err(read_error)?;
        Ok(blocks.iter().map(|block| block.cp_range().end()).collect())
    }

    fn read_settings(&mut self) {
        let mut settings = Settings::default();
        if let Ok(Some(properties)) = self.document.document_properties() {
            let base = properties.base();
            settings.even_and_odd_headers = base.facing_pages();
            settings.default_tab_stop = Some(base.default_tab_stop_twips());
            let protection = base.protection();
            settings.track_revisions = protection.track_revisions;
            settings.protection = if protection.form_fields {
                Some(Protection::Forms)
            } else if protection.tracked_revisions {
                Some(Protection::TrackedChanges)
            } else if protection.comments_or_read_only {
                Some(Protection::Comments)
            } else {
                None
            };
        }
        self.model.settings = settings;
    }

    fn report_unsupported(&mut self, package: &litchi_doc::Package) -> Result<()> {
        let has_macros = package
            .to_bytes()
            .ok()
            .and_then(|bytes| litchi_doc::raw::Reader::from_bytes(&bytes).ok())
            .is_some_and(|reader| reader.vba_project_storage().is_some());
        if has_macros && self.model.vba_project.is_none() {
            // A macro-free DOCX cannot hold a VBA project.
            self.recorder.dropped(
                Category::Macros,
                Location::Document,
                Reason::NotRepresentable,
            )?;
        }
        // The text box projection discards tracked deletions.
        let deleted = self.document.deleted_ranges();
        for story in [DocStory::Textbox, DocStory::HeaderTextbox] {
            if !deleted.is_empty()
                && let Some(range) = self.document.story_range(story).map_err(read_error)?
                && let Some(r) = deleted.get(deleted.partition_point(|r| r.end() <= range.start()))
                && r.start() < range.end()
            {
                let start = range.start();
                let prefix = litchi_doc::CpRange::new(start, start.max(r.start())).unwrap_or(range);
                let index = self.document.text_in_range(prefix).matches('\r').count();
                let story = Story::TextBox;
                self.recorder.dropped(
                    Category::TrackedChanges,
                    Location::Paragraph { story, index },
                    Reason::NotYetSupported,
                )?;
            }
        }
        // A text box whose anchor the body read did not reach, such as one
        // inside a drawing group, is not in the model.
        let unwritten = |header: bool, boxes: Vec<litchi_doc::parts::textbox::TextBox>| {
            boxes.iter().any(|textbox| {
                !self
                    .written_text_boxes
                    .contains(&(header, textbox.shape_id))
            })
        };
        if unwritten(false, self.document.text_boxes())
            || unwritten(true, self.document.header_text_boxes())
        {
            self.recorder.dropped(
                Category::Shapes,
                Location::Document,
                Reason::NotYetSupported,
            )?;
        }
        self.report_word6()?;
        self.report_write()
    }

    /// Record what reading a Word for MS-DOS source omitted or repaired: an
    /// omitted formatting kind is a dropped construct, a repair an
    /// approximated one. Each class is recorded once.
    fn report_write(&mut self) -> Result<()> {
        use litchi_doc::write::{Defect, Omission};
        let mut seen = Vec::new();
        for tolerated in self.document.tolerance_report().defects() {
            let litchi_doc::Defect::Write(defect) = tolerated.defect else {
                continue;
            };
            if seen.contains(&defect) {
                continue;
            }
            seen.push(defect);
            let category = match defect {
                Defect::Omitted(Omission::StyleSheet) => Category::Styles,
                Defect::Omitted(Omission::ParagraphFlags) | Defect::TabStops => {
                    Category::ParagraphFormatting
                },
                Defect::Omitted(Omission::CharacterFlags)
                | Defect::FormattedDiskPage
                | Defect::RunOrder => Category::CharacterFormatting,
                Defect::Omitted(Omission::DivisionFormat)
                | Defect::DivisionTable
                | Defect::DivisionProperties
                | Defect::PageGeometry => Category::Sections,
                Defect::FootnoteTable => Category::FootnotesEndnotes,
                Defect::CodePage | Defect::SpecialCharacter => Category::Text,
                Defect::Summary => Category::Metadata,
                _ => Category::Other,
            };
            if matches!(defect, Defect::Omitted(_)) {
                self.recorder
                    .dropped(category, Location::Document, Reason::NotYetSupported)?;
            } else {
                self.recorder
                    .degraded(category, Location::Document, Reason::Approximated)?;
            }
        }
        Ok(())
    }

    /// Record what reading a Word 6.0/95 or Word for Windows 2.0 source
    /// omitted or repaired: an omitted feature is a dropped construct, a
    /// repaired property an approximated one. Each class is recorded once.
    fn report_word6(&mut self) -> Result<()> {
        use litchi_doc::word6::{Defect, Omission};
        if self.document.word_version().is_none() {
            return Ok(());
        }
        let mut seen = Vec::new();
        let mut seen_word2 = Vec::new();
        for tolerated in self.document.tolerance_report().defects() {
            let defect = match tolerated.defect {
                litchi_doc::Defect::Word6(defect) => defect,
                litchi_doc::Defect::Word2(
                    litchi_doc::word6::Word2Defect::UnresolvedSequenceNumbering,
                ) => Defect::Omitted(Omission::AutoNumbering),
                // A Word for Windows 2.0 property the translation skipped
                // approximates the run or paragraph that carried it.
                litchi_doc::Defect::Word2(defect) => {
                    if !seen_word2.contains(&defect) {
                        seen_word2.push(defect);
                        self.recorder.degraded(
                            Category::CharacterFormatting,
                            Location::Document,
                            Reason::Approximated,
                        )?;
                    }
                    continue;
                },
                _ => continue,
            };
            if seen.contains(&defect) {
                continue;
            }
            seen.push(defect);
            let category = match defect {
                Defect::Omitted(Omission::AutoNumbering) => Category::Numbering,
                Defect::Omitted(Omission::DrawingObjects | Omission::TextBoxes) => Category::Shapes,
                Defect::Omitted(Omission::Picture) => Category::Images,
                Defect::Omitted(Omission::Macros) => Category::Macros,
                Defect::Omitted(Omission::CommentRanges) | Defect::CommentHeading => {
                    Category::Comments
                },
                Defect::Omitted(Omission::Customizations) => Category::Settings,
                Defect::HeaderStory => Category::HeadersFooters,
                Defect::StyleProperty | Defect::StyleLink | Defect::StyleName => Category::Styles,
                Defect::FontCharacterSet => Category::Text,
                Defect::TabStops
                | Defect::UnmappedSprm
                | Defect::UnknownSprm
                | Defect::TruncatedSprm
                | Defect::FormattedDiskPage
                | Defect::IncompleteBinTable => Category::CharacterFormatting,
                _ => Category::Other,
            };
            if matches!(defect, Defect::Omitted(_)) {
                self.recorder
                    .dropped(category, Location::Document, Reason::NotYetSupported)?;
            } else {
                self.recorder
                    .degraded(category, Location::Document, Reason::Approximated)?;
            }
        }
        Ok(())
    }
}

impl props::FontNames for Reader<'_, '_, '_> {
    fn font(&self, index: u16) -> Option<String> {
        if let Some(name) = self.fonts.get(&index) {
            return name.clone();
        }
        self.document
            .font_name(index)
            .ok()
            .flatten()
            .filter(|name| !name.is_empty())
            .map(str::to_owned)
    }
}

/// Which note-like story a reader walks.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
enum NoteStory {
    Footnote,
    Endnote,
    Comment,
}

impl NoteStory {
    const fn slot(self) -> usize {
        match self {
            Self::Footnote => 0,
            Self::Endnote => 1,
            Self::Comment => 2,
        }
    }
}

/// The character position a note's or comment's text starts at.
fn text_range(paragraphs: &[litchi_doc::Paragraph]) -> Option<(u32, u32)> {
    Some((
        paragraphs.first()?.cp_range()?.start(),
        paragraphs.last()?.cp_range()?.end(),
    ))
}

fn section_props(section: &litchi_doc::section::Section) -> SectionProps {
    use litchi_doc::section::{BreakKind, PageOrientation, TextFlow, VerticalJustification};
    let page = &section.page;
    let columns = match &section.columns {
        litchi_doc::section::columns::Layout::Even {
            count,
            spacing_twips,
            line_between,
        } => Columns {
            count: u16::from(*count).max(1),
            space: u32::from(*spacing_twips),
            separator: *line_between,
            explicit: Vec::new(),
        },
        litchi_doc::section::columns::Layout::Unequal {
            columns,
            line_between,
        } => Columns {
            count: u16::try_from(columns.len()).unwrap_or(1).max(1),
            space: 720,
            separator: *line_between,
            explicit: columns
                .iter()
                .map(|column| {
                    (
                        u32::from(column.width_twips()),
                        u32::from(column.spacing_after_twips().unwrap_or(0)),
                    )
                })
                .collect(),
        },
        _ => Columns::default(),
    };
    SectionProps {
        start: match section.break_kind {
            BreakKind::Continuous => SectionStart::Continuous,
            BreakKind::NewColumn => SectionStart::NewColumn,
            BreakKind::NewPage => SectionStart::NewPage,
            BreakKind::EvenPage => SectionStart::EvenPage,
            BreakKind::OddPage => SectionStart::OddPage,
        },
        page_width: u32::from(page.width_twips),
        page_height: u32::from(page.height_twips),
        landscape: page.orientation == PageOrientation::Landscape,
        margin_top: i32::from(page.margins.top.signed_twips()),
        margin_bottom: i32::from(page.margins.bottom.signed_twips()),
        margin_left: u32::from(page.margins.left_twips),
        margin_right: u32::from(page.margins.right_twips),
        gutter: u32::from(page.margins.gutter_twips),
        header_distance: u32::from(page.header_distance_twips),
        footer_distance: u32::from(page.footer_distance_twips),
        columns,
        title_page: section.behavior.different_first_page,
        vertical_align: match page.vertical_justification {
            VerticalJustification::Top => SectionVerticalAlign::Top,
            VerticalJustification::Center => SectionVerticalAlign::Center,
            VerticalJustification::Justified => SectionVerticalAlign::Justify,
            VerticalJustification::Bottom => SectionVerticalAlign::Bottom,
        },
        right_to_left: section.behavior.right_to_left,
        page_number_start: section
            .page_numbering
            .restart
            .then_some(section.page_numbering.start_at),
        page_number_format: Some(NumberFormat(section.page_numbering.number_format as u8))
            .filter(|format| *format != NumberFormat::DECIMAL),
        line_numbering: (section.line_numbering.interval > 0).then_some(LineNumbering {
            count_by: section.line_numbering.interval,
            start: section.line_numbering.start_at,
            distance: section.line_numbering.distance_twips,
            restart: match section.line_numbering.restart {
                litchi_doc::section::LineNumberRestart::EachPage => LineNumberRestart::EachPage,
                litchi_doc::section::LineNumberRestart::EachSection => {
                    LineNumberRestart::EachSection
                },
                litchi_doc::section::LineNumberRestart::Continuous => LineNumberRestart::Continuous,
            },
        }),
        text_direction: match section.text_flow {
            // Section flow uses MSOTXFL ([MS-ODRAW] 2.4.5), whose numeric
            // values differ from the text direction stored on table cells.
            TextFlow::HorizontalNonAsian | TextFlow::HorizontalAsian => None,
            TextFlow::TopToBottomAsian
            | TextFlow::TopToBottomNonAsian
            | TextFlow::VerticalNonAsian => Some(CellTextDirection::TopToBottomRightToLeft),
            TextFlow::BottomToTop => Some(CellTextDirection::BottomToTopLeftToRight),
        },
        line_pitch: section.page_grid.line_pitch_twips.map(u32::from),
        document_grid: match section.page_grid.mode {
            litchi_doc::section::PageGridMode::Disabled => DocumentGrid::None,
            litchi_doc::section::PageGridMode::LinesOnly => DocumentGrid::Lines,
            litchi_doc::section::PageGridMode::CharactersAndLines => {
                DocumentGrid::LinesAndCharacters
            },
            litchi_doc::section::PageGridMode::EnforceCharacterGrid => {
                DocumentGrid::SnapToCharacters
            },
        },
    }
}

/// A `Position` for an index.
const fn position(index: usize) -> Position {
    Position::new(index)
}
