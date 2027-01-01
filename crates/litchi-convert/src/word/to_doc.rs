//! Model to DOC: builds a `litchi_doc` document with its writer.
//!
//! The DOC writer has a fixed set of built-in styles and takes formatting
//! as direct properties, so style formatting is resolved onto every
//! paragraph and run; the style names and hierarchy are kept as user
//! styles. What the writer cannot hold is reported.

mod equations;
mod formatting;
mod lists;
mod notes;
pub(super) mod revisions;

/// A symbol run stores this placeholder in the main text. Its font and
/// character come from the run properties.
pub(super) const SYMBOL_PLACEHOLDER: &str = "(";
mod tables;
pub(super) use tables::append_table_text;

use std::collections::HashMap;

use litchi_core::{FileFormat, Position};
use litchi_doc::body_text::SectionValue;
use litchi_doc::parts::document_properties::ProtectionSettings;
use litchi_doc::parts::styles::StyleKind as DocStyleKind;
use litchi_doc::writer::{
    BookmarkEntry, CharacterFormatting, CommentEntry, FloatingPosition, HeaderFooterBlock,
    HeaderFooterParagraph, Kind as DocShapeKind, ParagraphFormatting, ParagraphItem,
    Picture as DocPicture, Shape as DocShape, StyleDefinition,
};

use crate::error::{Error, Result};
use crate::report::{Category, Location, Reason, Recorder, Story};
use crate::shared::image;
use crate::word::bridge;
use crate::word::cascade::Cascade;
use crate::word::loss::Ledger;
use crate::word::model::{
    Block, BreakKind, CellTextDirection, Document, DocumentGrid, HorizontalFrom, Inline,
    LineNumberRestart, Paragraph, SectionProps, SectionStart, SectionVerticalAlign, StyleKind,
    VerticalFrom, Wrap,
};

fn header_paragraphs(blocks: &[HeaderFooterBlock]) -> u64 {
    blocks
        .iter()
        .map(|b| match b {
            HeaderFooterBlock::Paragraph(_) => 1,
            HeaderFooterBlock::Table(t) => t
                .rows
                .iter()
                .flat_map(|r| &r.cells)
                .map(|c| header_paragraphs(&c.blocks))
                .sum(),
        })
        .sum()
}

fn write_error(error: litchi_doc::writer::WriteError) -> Error {
    Error::write(
        FileFormat::Doc,
        litchi_doc::Error::InvalidFormat(error.to_string()),
    )
}

/// Writes `model` as a DOC package.
pub(crate) fn write(
    model: Document,
    resources: super::model::CompositionResources,
    recorder: &mut Recorder<'_>,
) -> Result<litchi_doc::Package> {
    let (mut builder, pending_equations, sections) = prepare(model, resources, recorder)?;
    if equations::assemble_together(recorder) {
        // The object pool can exceed the editor's directory budget. Emit
        // the page settings in the same pass as the equation fields.
        for (index, section) in sections.iter().enumerate() {
            builder.push_page_setup(page_setup(index, section, recorder)?);
        }
        return builder.build().map_err(write_error);
    }
    let edit = builder.into_finalizer().map_err(write_error)?;
    let edit = apply_equations(edit, &pending_equations, recorder)?;
    apply_sections(edit, &sections, recorder)?
        .finish()
        .map_err(edit_error)
}

/// Release the source stories and picture cache before rendering the CFB.
fn prepare(
    model: Document,
    resources: super::model::CompositionResources,
    recorder: &mut Recorder<'_>,
) -> Result<(litchi_doc::Builder, Vec<PendingEquation>, Vec<SectionProps>)> {
    let mut writer = Writer {
        model: &model,
        crops: &resources.picture_crops,
        recorder,
        builder: litchi_doc::Builder::new(),
        style_slots: Vec::new(),
        cascade: Cascade::new(&model),
        note_formats: Default::default(),
        cp: 0,
        bookmark_starts: Vec::new(),
        pictures: vec![None; model.images.len()],
        reported: Vec::new(),
        pending_equations: Vec::new(),
        text_box_paragraphs: 0,
        lost: Ledger::default(),
        comment_ranges: HashMap::new(),
    };
    for _ in &resources.picture_titles {
        writer.lost.note(Category::Images, "picture title");
    }
    for font in resources.font_faces.iter() {
        use litchi_doc::parts::fonts::{FontFamily as Out, FontPitch};
        use litchi_docx::font::{Family, Pitch};
        let family = match font.family() {
            Some(Family::Roman) => Out::Roman,
            Some(Family::Swiss) => Out::Swiss,
            Some(Family::Modern) => Out::Modern,
            Some(Family::Script) => Out::Script,
            Some(Family::Decorative) => Out::Decorative,
            _ => Out::Unspecified,
        };
        let pitch = match font.pitch() {
            Some(Pitch::Fixed) => FontPitch::Fixed,
            Some(Pitch::Variable) => FontPitch::Variable,
            _ => FontPitch::Default,
        };
        if !writer
            .builder
            .define_font(litchi_doc::writer::font_table::FontDefinition {
                name: font.name(),
                alternate: font.alt(),
                family,
                pitch,
                charset: font.charset().map_or(0, |v| v.legacy_code()),
                panose: font.panose().copied().unwrap_or_default(),
            })
        {
            writer.loss_once(
                Category::Fonts,
                Location::Document,
                Reason::NotRepresentable,
            )?;
        }
    }
    if resources.latent_styles.is_some() {
        writer.loss_once(
            Category::Styles,
            Location::Document,
            Reason::NotYetSupported,
        )?;
    }
    writer.styles()?;
    writer.lists()?;
    writer.section_columns()?;
    writer.body()?;
    writer.headers_footers()?;
    writer.settings()?;
    writer.lost.report(writer.recorder)?;
    // The converted document is authored by litchi, not the source
    // application.
    let mut metadata = litchi_core::Metadata {
        application: Some(litchi_core::producer::NAME.to_owned()),
        ..model.metadata.clone()
    };
    let link_base = metadata.hyperlink_base.take();
    if writer.builder.set_metadata(metadata).is_err() {
        writer.recorder.degraded(
            Category::Metadata,
            Location::Document,
            Reason::NotRepresentable,
        )?;
    }
    // Installing the standard metadata replaces the builder's property sets.
    // Add the typed custom properties to that final set.
    writer.custom_properties()?;
    if let Some(base) = link_base {
        use litchi_ole_common::property_set::user_defined::{Edit, LinkBase};
        let result = writer
            .builder
            .summary_properties_mut()
            .edit_user_defined_properties(|section| {
                Edit::new(section, Default::default())
                    .and_then(|mut edit| edit.set_link_base(LinkBase::new(base)?))
                    .map_err(|error| litchi_cfb::OleError::InvalidFormat(error.to_string()))
            });
        if result.is_err() {
            writer.recorder.dropped(
                Category::Metadata,
                Location::Document,
                Reason::NotRepresentable,
            )?;
        }
    }
    let Writer {
        builder,
        pending_equations,
        ..
    } = writer;
    let sections = model
        .sections
        .into_iter()
        .map(|section| section.props)
        .collect();
    Ok((builder, pending_equations, sections))
}

#[derive(Debug, Clone)]
struct PendingEquation {
    paragraph: usize,
    offset: u32,
    latex: String,
    location: Location,
}

fn edit_error(error: litchi_doc::package::edit::Error) -> Error {
    Error::write(
        FileFormat::Doc,
        litchi_doc::Error::InvalidFormat(error.to_string()),
    )
}

fn apply_equations(
    mut edit: litchi_doc::builder::Finalizer,
    equations: &[PendingEquation],
    recorder: &mut Recorder<'_>,
) -> Result<litchi_doc::builder::Finalizer> {
    for equation in equations.iter().rev() {
        let Some((content, degraded)) =
            equations::encode(&equation.latex, equation.location, recorder)?
        else {
            continue;
        };
        let inserted;
        (edit, inserted) = edit
            .insert_equation(
                Position::new(equation.paragraph),
                equation.offset,
                litchi_doc::EquationKind::MathType,
                &content,
            )
            .map_err(edit_error)?;
        if !inserted {
            recorder.dropped(
                Category::Equations,
                equation.location,
                Reason::NotRepresentable,
            )?;
        } else if degraded {
            recorder.degraded(Category::Equations, equation.location, Reason::Approximated)?;
        }
    }
    Ok(edit)
}

/// Applies page setup to the finished document.
fn apply_sections(
    mut edit: litchi_doc::builder::Finalizer,
    sections: &[SectionProps],
    recorder: &mut Recorder<'_>,
) -> Result<litchi_doc::builder::Finalizer> {
    for (index, section) in sections.iter().enumerate() {
        let values = page_setup(index, section, recorder)?;
        edit = match edit.set_section_values(Position::new(index), &values) {
            Ok(edit) => edit,
            Err(error) => {
                recorder.degraded(
                    Category::Sections,
                    Location::Section { index },
                    Reason::NotRepresentable,
                )?;
                return Err(Error::write(
                    FileFormat::Doc,
                    litchi_doc::Error::InvalidFormat(error.to_string()),
                ));
            },
        };
    }
    Ok(edit)
}

fn page_setup(
    index: usize,
    section: &SectionProps,
    recorder: &mut Recorder<'_>,
) -> Result<Vec<SectionValue>> {
    let mut values = section_values(section);
    if [section.margin_top, section.margin_bottom]
        .iter()
        .any(|margin| margin.unsigned_abs() > MAX_VERTICAL_MARGIN)
    {
        recorder.degraded(
            Category::Sections,
            Location::Section { index },
            Reason::Approximated,
        )?;
    }
    let mut page_format = section.page_number_format;
    if let Some(start) = section.page_number_start {
        if start <= SectionValue::MAX_PAGE_START {
            values.push(SectionValue::PageNumberStart(Some(start)));
            // A w:pgNumType restart with omitted w:fmt uses decimal numbers.
            page_format.get_or_insert(crate::word::model::NumberFormat::DECIMAL);
        } else {
            recorder.dropped(
                Category::Sections,
                Location::Section { index },
                Reason::NotRepresentable,
            )?;
        }
    }
    if let Some(format) = page_format {
        if let Ok(format) = litchi_doc::parts::numbering::NumberFormat::try_from(format.0) {
            values.push(SectionValue::PageNumberFormat(format));
        } else {
            recorder.dropped(
                Category::Sections,
                Location::Section { index },
                Reason::NotRepresentable,
            )?;
        }
    }
    if !section.columns.explicit.is_empty() {
        recorder.degraded(
            Category::Sections,
            Location::Section { index },
            Reason::Approximated,
        )?;
    }
    recorder.converted(Category::Sections, 1);
    Ok(values)
}

/// The largest top or bottom margin of a DOC section, in twips
/// ([MS-DOC] 2.6.4, `sprmSDyaTop`). DOCX and RTF go up to 31,680.
const MAX_VERTICAL_MARGIN: u32 = 31_665;

fn section_values(props: &SectionProps) -> Vec<SectionValue> {
    let clamp = |value: u32| u16::try_from(value).unwrap_or(u16::MAX);
    let signed = |value: i32| {
        let limit = MAX_VERTICAL_MARGIN as i32;
        value.clamp(-limit, limit) as i16
    };
    let mut values = vec![
        SectionValue::PageWidth(clamp(props.page_width)),
        SectionValue::PageHeight(clamp(props.page_height)),
        SectionValue::Landscape(props.landscape),
        SectionValue::MarginTop(signed(props.margin_top)),
        SectionValue::MarginBottom(signed(props.margin_bottom)),
        SectionValue::MarginLeft(clamp(props.margin_left)),
        SectionValue::MarginRight(clamp(props.margin_right)),
        SectionValue::HeaderDistance(clamp(props.header_distance)),
        SectionValue::FooterDistance(clamp(props.footer_distance)),
        SectionValue::Gutter(clamp(props.gutter)),
        SectionValue::TitlePage(props.title_page),
        SectionValue::RightToLeft(props.right_to_left),
        SectionValue::VerticalAlignment(match props.vertical_align {
            SectionVerticalAlign::Top => litchi_doc::section::VerticalJustification::Top,
            SectionVerticalAlign::Center => litchi_doc::section::VerticalJustification::Center,
            SectionVerticalAlign::Justify => litchi_doc::section::VerticalJustification::Justified,
            SectionVerticalAlign::Bottom => litchi_doc::section::VerticalJustification::Bottom,
        }),
    ];
    if props.start != SectionStart::NewPage {
        values.push(SectionValue::Break(match props.start {
            SectionStart::Continuous => litchi_doc::section::BreakKind::Continuous,
            SectionStart::NewColumn => litchi_doc::section::BreakKind::NewColumn,
            SectionStart::EvenPage => litchi_doc::section::BreakKind::EvenPage,
            SectionStart::OddPage => litchi_doc::section::BreakKind::OddPage,
            SectionStart::NewPage => litchi_doc::section::BreakKind::NewPage,
        }));
    }
    if let Some(lines) = props.line_numbering.filter(|lines| lines.count_by > 0) {
        use litchi_doc::section::LineNumberRestart as Restart;
        values.extend([
            SectionValue::LineInterval(lines.count_by.min(100)),
            SectionValue::LineStart(lines.start.clamp(1, 32_767)),
            SectionValue::LineDistance(lines.distance.min(31_680)),
            SectionValue::LineRestart(match lines.restart {
                LineNumberRestart::EachPage => Restart::EachPage,
                LineNumberRestart::EachSection => Restart::EachSection,
                LineNumberRestart::Continuous => Restart::Continuous,
            }),
        ]);
    }
    if props.document_grid != DocumentGrid::None {
        use litchi_doc::section::PageGridMode as Mode;
        values.push(SectionValue::GridMode(match props.document_grid {
            DocumentGrid::None => Mode::Disabled,
            DocumentGrid::Lines => Mode::LinesOnly,
            DocumentGrid::LinesAndCharacters => Mode::CharactersAndLines,
            DocumentGrid::SnapToCharacters => Mode::EnforceCharacterGrid,
        }));
    }
    if let Some(pitch @ 1..=31_680) = props.line_pitch {
        values.push(SectionValue::GridLinePitch(pitch as u16));
    }
    values.extend(section_flow(props).map(SectionValue::TextFlow));
    values
}

/// The DOC form of a section's text direction; two of them have none.
const fn section_flow(props: &SectionProps) -> Option<litchi_doc::section::TextFlow> {
    use litchi_doc::section::TextFlow as Flow;
    match props.text_direction {
        Some(CellTextDirection::TopToBottomRightToLeft) => Some(Flow::TopToBottomAsian),
        Some(CellTextDirection::BottomToTopLeftToRight) => Some(Flow::BottomToTop),
        _ => None,
    }
}

struct Writer<'m, 'r, 'o> {
    model: &'m Document,
    crops: &'m super::model::PictureCrops,
    recorder: &'r mut Recorder<'o>,
    builder: litchi_doc::Builder,
    /// The DOC style index of each model style.
    style_slots: Vec<Option<u16>>,
    cascade: Cascade<'m>,
    note_formats: notes::Formats,
    /// The main-story character position of the next character.
    cp: u32,
    /// Open bookmarks: (id, name, start).
    bookmark_starts: Vec<(u32, String, u32)>,
    /// The writer picture of each model image, once prepared.
    pictures: Vec<Option<Option<DocPicture>>>,
    reported: Vec<(Category, Reason)>,
    pending_equations: Vec<PendingEquation>,
    /// Paragraphs written for text box anchors so far.
    text_box_paragraphs: usize,
    lost: Ledger,
    comment_ranges: HashMap<usize, (u32, u32)>,
}

impl Writer<'_, '_, '_> {
    fn section_columns(&mut self) -> Result<()> {
        for (index, section) in self.model.sections.iter().enumerate() {
            if section_flow(&section.props).is_none()
                && !matches!(
                    section.props.text_direction,
                    None | Some(CellTextDirection::LeftToRightTopToBottom)
                )
            {
                self.lost.note(Category::Sections, "section text direction");
            }
            if section.props.columns.count <= 1 {
                continue;
            }
            if !section.props.columns.explicit.is_empty() {
                self.recorder.degraded(
                    Category::Sections,
                    Location::Section { index },
                    Reason::Approximated,
                )?;
                continue;
            }
            if !self.model.footnotes.is_empty() || !self.model.endnotes.is_empty() {
                self.recorder.degraded(
                    Category::Sections,
                    Location::Section { index },
                    Reason::Approximated,
                )?;
                continue;
            }
            use litchi_doc::section::columns::Layout;
            let columns = &section.props.columns;
            let count = usize::from(columns.count).min(Layout::MAX_COLUMNS);
            let spacing = columns.space.min(u32::from(Layout::MAX_TWIPS));
            if count != usize::from(columns.count) || spacing != columns.space {
                self.recorder.degraded(
                    Category::Sections,
                    Location::Section { index },
                    Reason::Approximated,
                )?;
            }
            let layout =
                Layout::even(count as u8, spacing as u16, columns.separator).map_err(|error| {
                    Error::write(
                        FileFormat::Doc,
                        litchi_doc::Error::InvalidFormat(error.to_string()),
                    )
                })?;
            self.builder
                .set_section_columns_for_section(index, layout)
                .map_err(write_error)?;
            self.recorder.converted(Category::Sections, 1);
        }
        Ok(())
    }

    fn custom_properties(&mut self) -> Result<()> {
        let Some(properties) = &self.model.custom_props else {
            return Ok(());
        };
        for (name, value) in properties.iter() {
            if super::reserved_custom_name(name) {
                self.recorder.dropped(
                    Category::Metadata,
                    Location::Document,
                    Reason::NotRepresentable,
                )?;
                continue;
            }
            let Some(value) = custom_property_value(value) else {
                self.loss_once(
                    Category::Metadata,
                    Location::Document,
                    Reason::NotRepresentable,
                )?;
                continue;
            };
            if self
                .builder
                .summary_properties_mut()
                .set_user_defined(name, value)
                .is_err()
            {
                self.loss_once(
                    Category::Metadata,
                    Location::Document,
                    Reason::NotRepresentable,
                )?;
            } else {
                self.recorder.converted(Category::Metadata, 1);
            }
        }
        Ok(())
    }

    fn loss_once(&mut self, category: Category, location: Location, reason: Reason) -> Result<()> {
        if self.reported.contains(&(category, reason.clone())) {
            return Ok(());
        }
        self.reported.push((category, reason.clone()));
        self.recorder.degraded(category, location, reason)
    }

    fn styles(&mut self) -> Result<()> {
        self.style_slots = vec![None; self.model.styles.len()];
        let mut names: Vec<String> = vec!["normal".to_owned(), "default paragraph font".to_owned()];
        for (index, style) in self.model.styles.iter().enumerate() {
            let slot = match style.builtin {
                Some(crate::word::model::BuiltinStyle::Normal) => Some(0),
                Some(crate::word::model::BuiltinStyle::DefaultParagraphFont) => Some(10),
                _ => None,
            };
            if slot.is_some() {
                self.style_slots[index] = slot;
                continue;
            }
            let kind = match style.kind {
                StyleKind::Paragraph => DocStyleKind::Paragraph,
                StyleKind::Character => DocStyleKind::Character,
                StyleKind::Table | StyleKind::Numbering => continue,
            };
            let mut name: String = style.name.replace(',', " ");
            if name.trim().is_empty() {
                name = style.id.clone();
            }
            while names.contains(&name.to_lowercase()) {
                name.push('_');
            }
            names.push(name.to_lowercase());
            let mut definition = StyleDefinition::new(kind, name);
            formatting::style_properties(&mut definition, style);
            if let Ok(slot) = self.builder.add_style(definition) {
                self.style_slots[index] = Some(slot);
            }
        }
        if !self.model.styles.is_empty() {
            self.recorder.degraded(
                Category::Styles,
                Location::Document,
                Reason::FlattenedToText,
            )?;
        }
        Ok(())
    }

    fn settings(&mut self) -> Result<()> {
        self.builder
            .set_facing_pages(self.model.settings.even_and_odd_headers);
        if let Some(protection) = self.model.settings.protection {
            let settings = match protection {
                litchi_docx::compose::Protection::ReadOnly
                | litchi_docx::compose::Protection::Comments => ProtectionSettings {
                    comments_or_read_only: true,
                    ..ProtectionSettings::default()
                },
                litchi_docx::compose::Protection::TrackedChanges => ProtectionSettings {
                    tracked_revisions: true,
                    track_revisions: true,
                    ..ProtectionSettings::default()
                },
                litchi_docx::compose::Protection::Forms => ProtectionSettings {
                    form_fields: true,
                    ..ProtectionSettings::default()
                },
            };
            self.builder.set_protection(settings).map_err(write_error)?;
            self.recorder.converted(Category::Protection, 1);
        } else if self.model.settings.track_revisions {
            let settings = ProtectionSettings {
                track_revisions: true,
                ..ProtectionSettings::default()
            };
            self.builder.set_protection(settings).map_err(write_error)?;
            self.recorder.converted(Category::Protection, 1);
        }
        Ok(())
    }

    fn body(&mut self) -> Result<()> {
        let model = self.model;
        let mut next_section = 0usize;
        for (index, block) in model.body.iter().enumerate() {
            match block {
                Block::Paragraph(paragraph) => self.main_paragraph(paragraph, index)?,
                Block::Table(table) => self.table(table, index)?,
            }
            while next_section + 1 < model.sections.len()
                && model
                    .sections
                    .get(next_section)
                    .is_some_and(|section| section.end <= index + 1)
            {
                self.builder
                    .add_section_break_at_cp(self.cp)
                    .map_err(write_error)?;
                next_section += 1;
            }
        }
        // Bookmarks still open end with the story.
        for (_, name, start) in std::mem::take(&mut self.bookmark_starts) {
            self.add_bookmark(name, start, self.cp);
        }
        Ok(())
    }

    fn add_bookmark(&mut self, name: String, start: u32, end: u32) {
        self.builder.add_bookmark(BookmarkEntry {
            name,
            start,
            end: end.max(start),
            is_native: true,
            column_range: None,
        });
    }

    /// The writer picture of image `index`, prepared once.
    fn picture(&mut self, index: usize, location: Location) -> Result<Option<DocPicture>> {
        if let Some(Some(prepared)) = self.pictures.get(index) {
            return Ok(prepared.clone());
        }
        let Some(data) = self.model.images.get(index) else {
            return Ok(None);
        };
        let prepared = image::prepare(
            &data.bytes,
            bridge::report_kind(data.kind),
            FileFormat::Doc,
            location,
            self.recorder,
        )?;
        let picture = match prepared {
            // The run supplies both dimensions, including for a WMF with
            // no intrinsic size. Keep the prepared bytes for every placement.
            Some(picture) => DocPicture::from_parts(picture.bytes.into_owned(), 1440, 1440).ok(),
            None => {
                self.pictures[index] = Some(None);
                return Ok(None);
            },
        };
        if picture.is_none() {
            self.recorder
                .dropped(Category::Images, location, Reason::NotRepresentable)?;
        }
        self.pictures[index] = Some(picture.clone());
        Ok(picture)
    }

    /// The items and formatting of one paragraph, advancing the main-story
    /// position when `main` is set.
    fn paragraph_items(
        &mut self,
        paragraph: &Paragraph,
        story: Story,
        index: usize,
        main: bool,
    ) -> Result<(Vec<ParagraphItem>, ParagraphFormatting)> {
        let location = Location::Paragraph { story, index };
        let mut props = self.cascade.paragraph(&paragraph.props);
        if [
            props.indent_first_line_chars,
            props.indent_left_chars,
            props.indent_right_chars,
        ]
        .into_iter()
        .flatten()
        .any(|n| i16::try_from(n).is_err())
        {
            self.loss_once(
                Category::ParagraphFormatting,
                location,
                Reason::NotRepresentable,
            )?;
        }
        if props.bidi == Some(true)
            && [props.indent_left, props.indent_right]
                .into_iter()
                .flatten()
                .any(|v| v != 0)
        {
            self.loss_once(
                Category::ParagraphFormatting,
                location,
                Reason::Approximated,
            )?;
        }
        let formatting = self.paragraph_formatting(&mut props);
        if props.tabs.len() > MAX_TABS {
            self.loss_once(
                Category::ParagraphFormatting,
                location,
                Reason::ExceedsTargetLimit {
                    limit: crate::report::TargetLimit::RecordSize,
                    value: props.tabs.len() as u64,
                    maximum: MAX_TABS as u64,
                },
            )?;
        }
        let mut items = Vec::new();
        let mut paragraph_offset = 0u32;
        let mut field_depth = 0usize;
        let mut displaced_comments = Vec::new();
        let mut last_content = None;
        for (position, inline, keep) in projected_fields(paragraph) {
            if !keep {
                self.loss_once(Category::Fields, location, Reason::CachedValueOnly)?;
                continue;
            }
            let (text, run, special) = match inline {
                Inline::Text { text, props } => (text.clone(), props, false),
                Inline::Tab(props) => ("\t".to_owned(), props, false),
                Inline::Break { kind, props } => (
                    match kind {
                        BreakKind::Line => "\u{b}",
                        BreakKind::Page => {
                            // An inline form feed without a DOC paragraph
                            // boundary is not reliably paginated by readers.
                            self.loss_once(
                                Category::ParagraphFormatting,
                                location,
                                Reason::NotRepresentable,
                            )?;
                            "\u{c}"
                        },
                        BreakKind::Column => {
                            self.loss_once(
                                Category::ParagraphFormatting,
                                location,
                                Reason::Approximated,
                            )?;
                            "\u{e}"
                        },
                    }
                    .to_owned(),
                    props,
                    false,
                ),
                Inline::NoBreakHyphen(props) => ("\u{1e}".to_owned(), props, false),
                Inline::SoftHyphen(props) => ("\u{1f}".to_owned(), props, false),
                Inline::Symbol {
                    font,
                    character,
                    props,
                } => {
                    let code = if *character >= 0xF000 {
                        character - 0xF000
                    } else {
                        *character
                    };
                    let _ = code;
                    let mut formatting =
                        self.character_formatting(paragraph.props.style, props, location)?;
                    formatting.special = Some(true);
                    formatting.symbol = Some((font.clone(), *character));
                    let text = SYMBOL_PLACEHOLDER.to_owned();
                    if main {
                        self.cp += utf16_len(&text);
                        paragraph_offset = paragraph_offset.saturating_add(utf16_len(&text));
                    }
                    items.push(ParagraphItem::Text(text, formatting));
                    continue;
                },
                Inline::FieldBegin(props) => {
                    field_depth += 1;
                    ("\u{13}".to_owned(), props, true)
                },
                Inline::FieldSeparator(props) => ("\u{14}".to_owned(), props, true),
                Inline::FieldEnd(props) => {
                    field_depth = field_depth.saturating_sub(1);
                    ("\u{15}".to_owned(), props, true)
                },
                Inline::FieldCode { code, props } => (code.clone(), props, false),
                Inline::BookmarkStart { id, name } => {
                    if main {
                        self.bookmark_starts.push((*id, name.clone(), self.cp));
                    } else {
                        self.loss_once(Category::Bookmarks, location, Reason::NotYetSupported)?;
                    }
                    continue;
                },
                Inline::BookmarkEnd { id } => {
                    if !main {
                        self.loss_once(Category::Bookmarks, location, Reason::NotYetSupported)?;
                    }
                    if main
                        && let Some(open) = self
                            .bookmark_starts
                            .iter()
                            .position(|(open, ..)| open == id)
                    {
                        let (_, name, start) = self.bookmark_starts.remove(open);
                        self.add_bookmark(name, start, self.cp);
                    }
                    continue;
                },
                Inline::NoteReference { kind, index, props } => {
                    if story != Story::Main {
                        self.missing_note(*kind, *index)?;
                        continue;
                    }
                    let reference = self.note_format(paragraph.props.style, props, location)?;
                    let end = self.note_format(paragraph.props.style, &paragraph.mark, location)?;
                    if let Some(id) = self.note(*kind, *index, location, reference, end)? {
                        items.push(ParagraphItem::Reference(id));
                        paragraph_offset += 1;
                    }
                    continue;
                },
                Inline::NoteMark { .. } => {
                    continue;
                },
                Inline::CommentStart { index } => {
                    if main {
                        let cp = self.cp;
                        self.comment_ranges
                            .entry(*index)
                            .and_modify(|range| range.0 = cp)
                            .or_insert((cp, cp));
                    }
                    continue;
                },
                Inline::CommentEnd { index } => {
                    if main {
                        let cp = self.cp;
                        self.comment_ranges
                            .entry(*index)
                            .and_modify(|range| range.1 = cp)
                            .or_insert((cp, cp));
                    }
                    continue;
                },
                Inline::CommentReference { index, .. } => {
                    if !main {
                        self.loss_once(Category::Comments, location, Reason::NotYetSupported)?;
                    } else if let Some(id) = self.comment(*index, location, paragraph)? {
                        // Keep the existing paragraph-end placement for comments
                        // that are not already in the trailing reference group.
                        let last =
                            *last_content.get_or_insert_with(|| paragraph_output(paragraph).1);
                        if last.is_some_and(|last| position < last) {
                            self.loss_once(Category::Comments, location, Reason::Approximated)?;
                            displaced_comments.push(ParagraphItem::Reference(id));
                        } else {
                            items.push(ParagraphItem::Reference(id));
                            self.cp += 1;
                            paragraph_offset += 1;
                        }
                    }
                    continue;
                },
                Inline::Picture(picture) => {
                    if picture.description.is_some() {
                        self.lost.note(Category::Images, "picture description");
                    }
                    let (image, crop) = self.crops.resolve(picture.image);
                    let Some(doc) = self.picture(image, location)? else {
                        continue;
                    };
                    let twips =
                        |emu: i64| u32::try_from((emu / 635).clamp(1, 31_680)).unwrap_or(1440);
                    let mut doc = doc
                        .clone()
                        .with_dimensions_twips(twips(picture.width), twips(picture.height))
                        .unwrap_or(doc);
                    if self.crops.has_cropped_placement(image) {
                        doc = doc.with_crop(bridge::doc_crop(crop));
                    }
                    let formatting =
                        self.character_formatting(paragraph.props.style, &picture.props, location)?;
                    if main {
                        self.cp += 1;
                        paragraph_offset = paragraph_offset.saturating_add(1);
                    }
                    match &picture.floating {
                        None => items.push(ParagraphItem::Picture(doc, formatting)),
                        Some(floating) => {
                            let to_twips = |emu: i64| i32::try_from(emu / 635).unwrap_or(0);
                            let position = FloatingPosition::new(
                                to_twips(floating.x),
                                to_twips(floating.y),
                            )
                            .with_origins(
                                match floating.horizontal_from {
                                    HorizontalFrom::Page => {
                                        litchi_doc::parts::spa::ShapeHorizontalOrigin::Page
                                    },
                                    HorizontalFrom::Margin => {
                                        litchi_doc::parts::spa::ShapeHorizontalOrigin::Margin
                                    },
                                    HorizontalFrom::Column | HorizontalFrom::Character => {
                                        litchi_doc::parts::spa::ShapeHorizontalOrigin::Column
                                    },
                                },
                                match floating.vertical_from {
                                    VerticalFrom::Page => {
                                        litchi_doc::parts::spa::ShapeVerticalOrigin::Page
                                    },
                                    VerticalFrom::Margin => {
                                        litchi_doc::parts::spa::ShapeVerticalOrigin::Margin
                                    },
                                    VerticalFrom::Paragraph | VerticalFrom::Line => {
                                        litchi_doc::parts::spa::ShapeVerticalOrigin::Paragraph
                                    },
                                },
                            )
                            .with_text_wrap(match floating.wrap {
                                Wrap::None => litchi_doc::parts::spa::ShapeTextWrap::None,
                                Wrap::Square => litchi_doc::parts::spa::ShapeTextWrap::Square,
                                Wrap::Tight => litchi_doc::parts::spa::ShapeTextWrap::Tight,
                                Wrap::TopAndBottom => {
                                    litchi_doc::parts::spa::ShapeTextWrap::TopAndBottom
                                },
                                Wrap::Through => litchi_doc::parts::spa::ShapeTextWrap::Through,
                            })
                            .behind_text(floating.behind_text);
                            items.push(ParagraphItem::FloatingPicture(doc, position, formatting));
                        },
                    }
                    continue;
                },
                Inline::TextBox {
                    text,
                    floating,
                    props,
                } => {
                    if !main {
                        self.loss_once(Category::Shapes, location, Reason::FlattenedToText)?;
                        (text.clone(), props, false)
                    } else {
                        let shape = DocShape::new(DocShapeKind::Rectangle, 2_880, 1_440)
                            .map_err(write_error)?;
                        let position = floating.map(|floating| {
                            FloatingPosition::new(
                                i32::try_from(floating.x / 635).unwrap_or(0),
                                i32::try_from(floating.y / 635).unwrap_or(0),
                            )
                            .with_origins(
                                match floating.horizontal_from {
                                    HorizontalFrom::Page => {
                                        litchi_doc::parts::spa::ShapeHorizontalOrigin::Page
                                    },
                                    HorizontalFrom::Margin => {
                                        litchi_doc::parts::spa::ShapeHorizontalOrigin::Margin
                                    },
                                    HorizontalFrom::Column | HorizontalFrom::Character => {
                                        litchi_doc::parts::spa::ShapeHorizontalOrigin::Column
                                    },
                                },
                                match floating.vertical_from {
                                    VerticalFrom::Page => {
                                        litchi_doc::parts::spa::ShapeVerticalOrigin::Page
                                    },
                                    VerticalFrom::Margin => {
                                        litchi_doc::parts::spa::ShapeVerticalOrigin::Margin
                                    },
                                    VerticalFrom::Paragraph | VerticalFrom::Line => {
                                        litchi_doc::parts::spa::ShapeVerticalOrigin::Paragraph
                                    },
                                },
                            )
                            .with_text_wrap(match floating.wrap {
                                Wrap::None => litchi_doc::parts::spa::ShapeTextWrap::None,
                                Wrap::Square => litchi_doc::parts::spa::ShapeTextWrap::Square,
                                Wrap::Tight => litchi_doc::parts::spa::ShapeTextWrap::Tight,
                                Wrap::TopAndBottom => {
                                    litchi_doc::parts::spa::ShapeTextWrap::TopAndBottom
                                },
                                Wrap::Through => litchi_doc::parts::spa::ShapeTextWrap::Through,
                            })
                            .behind_text(floating.behind_text)
                        });
                        self.builder
                            .insert_floating_text_box(
                                shape,
                                position.unwrap_or_else(|| FloatingPosition::new(0, 0)),
                                text.clone(),
                            )
                            .map_err(write_error)?;
                        self.cp += 1;
                        // The writer anchors the box in a paragraph of its own,
                        // before the paragraph being built.
                        self.text_box_paragraphs += 1;
                        self.recorder.converted(Category::Shapes, 1);
                        let _ = props;
                        continue;
                    }
                },
                Inline::Equation { latex, .. } => {
                    if main && equations::assemble_together(self.recorder) {
                        if field_depth == 0 {
                            self.push_equation(latex, location, &mut items)?;
                        } else {
                            self.recorder.dropped(
                                Category::Equations,
                                location,
                                Reason::NotRepresentable,
                            )?;
                        }
                    } else if main {
                        self.pending_equations.push(PendingEquation {
                            paragraph: index,
                            offset: paragraph_offset,
                            latex: latex.clone(),
                            location,
                        });
                    } else {
                        self.loss_once(Category::Equations, location, Reason::NotYetSupported)?;
                    }
                    // Deferred equations are inserted in reverse order into this text.
                    continue;
                },
            };
            if text.is_empty() {
                continue;
            }
            let mut formatting = self.character_formatting(paragraph.props.style, run, location)?;
            if special {
                formatting.special = Some(true);
            }
            if matches!(inline, Inline::FieldCode { .. }) {
                formatting.field_vanish = None;
            }
            if main {
                let length = utf16_len(&text);
                self.cp += length;
                paragraph_offset = paragraph_offset.saturating_add(length);
            }
            items.push(ParagraphItem::Text(text, formatting));
        }
        if main {
            // Only emitted references consume a character position. Counting
            // a displaced mark earlier shifts every later comment range.
            self.cp += 1 + displaced_comments.len() as u32;
            items.extend(displaced_comments);
        }
        if story == Story::Main {
            self.finish_mark(paragraph, &mut items, location)?;
        }
        Ok((items, formatting))
    }

    fn comment(
        &mut self,
        index: usize,
        location: Location,
        paragraph: &Paragraph,
    ) -> Result<Option<litchi_doc::writer::footnotes::Reference>> {
        let Some(comment) = self.model.comments.get(index).cloned() else {
            return Ok(None);
        };
        let mut entry = CommentEntry::new(
            0,
            blocks_text(&comment.blocks),
            comment.author.clone(),
            comment.initials.clone(),
        );
        entry.extended_metadata = comment.date.and_then(notes::comment_date);
        if comment.date.is_some() && entry.extended_metadata.is_none() {
            self.loss_once(Category::Comments, location, Reason::NotRepresentable)?;
        }
        let paragraphs = self.cell_paragraphs(&comment.blocks, location)?;
        let mut runs = Vec::new();
        for (paragraph_index, paragraph) in paragraphs.iter().enumerate() {
            let (paragraph_runs, _) =
                self.story_runs(paragraph, Story::Comment, paragraph_index)?;
            runs.extend(paragraph_runs);
        }
        entry = entry.with_runs(runs);
        entry.range = self
            .comment_ranges
            .get(&index)
            .and_then(|(start, end)| (*end > *start).then_some((*start, *end)));
        let end = self.note_format(paragraph.props.style, &paragraph.mark, location)?;
        let citation = self.builder.add_comment_with_mark(entry, end);
        self.recorder.converted(Category::Comments, 1);
        self.loss_once(Category::Comments, location, Reason::FlattenedToText)?;
        Ok(Some(citation))
    }

    fn main_paragraph(&mut self, paragraph: &Paragraph, index: usize) -> Result<()> {
        if self.simple_note_host(paragraph, index)? {
            return Ok(());
        }
        let first_equation = self.pending_equations.len();
        let (items, formatting) = self.paragraph_items(paragraph, Story::Main, index, true)?;
        for equation in self.pending_equations.iter_mut().skip(first_equation) {
            equation.paragraph += self.text_box_paragraphs;
        }
        self.builder
            .add_paragraph_items(items, formatting)
            .map_err(write_error)
    }

    /// Text-only runs of a paragraph outside the main story.
    fn story_runs(
        &mut self,
        paragraph: &Paragraph,
        story: Story,
        index: usize,
    ) -> Result<(Vec<(String, CharacterFormatting)>, ParagraphFormatting)> {
        let (items, formatting) = self.paragraph_items(paragraph, story, index, false)?;
        let mut runs = Vec::with_capacity(items.len());
        for item in items {
            match item {
                ParagraphItem::Text(text, formatting) => runs.push((text, formatting)),
                ParagraphItem::Reference(_) => {
                    unreachable!("only main story paragraphs carry references")
                },
                ParagraphItem::Picture(..) | ParagraphItem::FloatingPicture(..) => {
                    self.loss_once(
                        Category::Images,
                        Location::Paragraph { story, index },
                        Reason::NotYetSupported,
                    )?;
                },
            }
        }
        Ok((runs, formatting))
    }

    fn header_blocks(
        &mut self,
        blocks: &[Block],
        story: Story,
        location: Location,
    ) -> Result<Vec<HeaderFooterBlock>> {
        let mut out = Vec::with_capacity(blocks.len());
        for (index, block) in blocks.iter().enumerate() {
            match block {
                Block::Paragraph(paragraph) => {
                    let (items, formatting) =
                        self.paragraph_items(paragraph, story, index, false)?;
                    out.push(HeaderFooterBlock::Paragraph(
                        HeaderFooterParagraph::from_items(items, formatting),
                    ));
                },
                Block::Table(table) => {
                    out.push(HeaderFooterBlock::Table(
                        self.header_table(table, story, location)?,
                    ));
                },
            }
        }
        if out.is_empty() {
            out.push(HeaderFooterBlock::Paragraph(
                HeaderFooterParagraph::from_items(Vec::new(), ParagraphFormatting::default()),
            ));
        }
        Ok(out)
    }

    fn headers_footers(&mut self) -> Result<()> {
        // Keep occupied slots independently of the document's facing-pages
        // flag, which settings() publishes in the DOP.
        let model = self.model;
        let story_for = |header: bool| if header { Story::Header } else { Story::Footer };
        for (section_index, section) in model.sections.iter().enumerate() {
            for (header, set) in [(true, &section.headers), (false, &section.footers)] {
                for (kind, blocks) in [(0u8, &set.default), (1, &set.first), (2, &set.even)] {
                    let Some(blocks) = blocks else { continue };
                    let location = Location::Section {
                        index: section_index,
                    };
                    let blocks = self.header_blocks(blocks, story_for(header), location)?;
                    let count = header_paragraphs(&blocks);
                    if count > u16::MAX as u64 {
                        return Err(Error::Budget(litchi_core::ResourceLimit {
                            resource: litchi_core::Resource::Objects,
                            scope: std::sync::Arc::from("DOC header/footer paragraphs"),
                            observed: count,
                            limit: u64::from(u16::MAX),
                        }));
                    }
                    let kind = match (header, kind) {
                        (true, 0) => litchi_doc::writer::SectionHeaderFooterKind::OddHeader,
                        (true, 1) => litchi_doc::writer::SectionHeaderFooterKind::FirstHeader,
                        (true, _) => litchi_doc::writer::SectionHeaderFooterKind::EvenHeader,
                        (false, 0) => litchi_doc::writer::SectionHeaderFooterKind::OddFooter,
                        (false, 1) => litchi_doc::writer::SectionHeaderFooterKind::FirstFooter,
                        (false, _) => litchi_doc::writer::SectionHeaderFooterKind::EvenFooter,
                    };
                    self.builder
                        .set_section_header_footer_blocks(section_index, kind, blocks)
                        .map_err(write_error)?;
                    self.recorder.converted(Category::HeadersFooters, 1);
                }
            }
        }
        Ok(())
    }
}

fn custom_property_value(
    value: &litchi_ooxml_common::custom::Value,
) -> Option<litchi_ole_common::property_set::Value> {
    use litchi_ole_common::property_set::Value as OleValue;
    use litchi_ooxml_common::custom::Value;
    match value {
        Value::Text(value) => Some(OleValue::Lpwstr(value.clone())),
        Value::I32(value) => Some(OleValue::I4(*value)),
        Value::F32(value) => Some(OleValue::R8(f64::from(*value))),
        Value::F64(value) => Some(OleValue::R8(*value)),
        Value::Bool(value) => Some(OleValue::Bool(*value)),
        Value::ExtendedTime(clock) => {
            let time = litchi_core::metadata::Timestamp::Extended {
                clock: *clock,
                utc: true,
            }
            .to_instant()?;
            litchi_ole_common::property_set::summary_information::FileTime::from_date_time(time)
                .ok()
                .map(|time| OleValue::Filetime(time.raw()))
        },
        Value::Time(value) => {
            litchi_ole_common::property_set::summary_information::FileTime::from_date_time(*value)
                .ok()
                .map(|time| OleValue::Filetime(time.raw()))
        },
        Value::I64(_) | Value::Empty => None,
    }
}

/// The most tab stops written per paragraph; a PAPX must fit one FKP page.
const MAX_TABS: usize = 32;

fn utf16_len(text: &str) -> u32 {
    u32::try_from(text.encode_utf16().count()).unwrap_or(u32::MAX)
}

/// Use exactly the same field projection when measuring reference
/// positions and when emitting the UTF-16 story.
fn projected_fields(paragraph: &Paragraph) -> impl Iterator<Item = (usize, &Inline, bool)> {
    let mut fields: Vec<(&str, bool)> = Vec::new();
    let mut cached_depth = 0usize;
    paragraph
        .inlines
        .iter()
        .enumerate()
        .map(move |(position, inline)| {
            match inline {
                Inline::FieldBegin(_) => {
                    let instruction = match paragraph.inlines.get(position + 1) {
                        Some(Inline::FieldCode { code, .. }) => code.trim_start(),
                        _ => "",
                    };
                    let mut parts = instruction.split_whitespace();
                    let name = parts.next().unwrap_or_default();
                    // Instruction operands (IF with a MERGEFIELD, for example)
                    // and a TOC's local links and page references are live fields.
                    // Other nested results can display the instruction itself.
                    let supported = match fields.last() {
                        None | Some((_, false)) => true,
                        Some((parent, true)) if parent.eq_ignore_ascii_case("TOC") => {
                            name.eq_ignore_ascii_case("PAGEREF")
                                || name.eq_ignore_ascii_case("HYPERLINK")
                                    && parts.next() == Some(r"\l")
                        },
                        Some((parent, true)) => {
                            parent.eq_ignore_ascii_case("HYPERLINK")
                                && name.eq_ignore_ascii_case("PAGEREF")
                        },
                    };
                    if cached_depth > 0 || !supported {
                        cached_depth += 1;
                        return (position, inline, false);
                    }
                    fields.push((name, false));
                },
                Inline::FieldCode { .. } | Inline::FieldSeparator(_) if cached_depth > 0 => {
                    return (position, inline, false);
                },
                Inline::FieldSeparator(_) => {
                    if let Some((_, result)) = fields.last_mut() {
                        *result = true;
                    }
                },
                Inline::FieldEnd(_) if cached_depth > 0 => {
                    cached_depth -= 1;
                    return (position, inline, false);
                },
                Inline::FieldEnd(_) => {
                    fields.pop();
                },
                _ => {},
            }

            (position, inline, true)
        })
}

fn paragraph_output_length(paragraph: &Paragraph) -> u32 {
    paragraph_output(paragraph).0
}

/// Only inlines that contribute characters to the projected DOC story
/// can displace a comment at the end of the paragraph.
fn paragraph_output(paragraph: &Paragraph) -> (u32, Option<usize>) {
    let mut length = 0u32;
    let mut last = None;
    for (position, inline, keep) in projected_fields(paragraph) {
        if !keep {
            continue;
        }
        let added = match inline {
            Inline::Text { text, .. } | Inline::FieldCode { code: text, .. } => utf16_len(text),
            Inline::Tab(_)
            | Inline::Break { .. }
            | Inline::NoBreakHyphen(_)
            | Inline::SoftHyphen(_)
            | Inline::Symbol { .. }
            | Inline::Picture(_)
            | Inline::Equation { .. }
            | Inline::TextBox { .. }
            | Inline::FieldBegin(_)
            | Inline::FieldSeparator(_)
            | Inline::FieldEnd(_) => 1,
            Inline::NoteReference { .. }
            | Inline::NoteMark { .. }
            | Inline::BookmarkStart { .. }
            | Inline::BookmarkEnd { .. }
            | Inline::CommentStart { .. }
            | Inline::CommentEnd { .. }
            | Inline::CommentReference { .. } => 0,
        };
        if added != 0 {
            length = length.saturating_add(added);
            last = Some(position);
        }
    }
    (length, last)
}

/// The plain text of a story, paragraphs separated by line breaks.
fn blocks_text(blocks: &[Block]) -> String {
    let mut paragraphs = Vec::new();
    collect_text(blocks, &mut paragraphs);
    paragraphs.join("\r")
}

fn collect_text(blocks: &[Block], out: &mut Vec<String>) {
    for block in blocks {
        match block {
            Block::Paragraph(paragraph) => {
                let mut text = String::new();
                let mut in_code = Vec::new();
                for inline in &paragraph.inlines {
                    match inline {
                        Inline::FieldBegin(_) => in_code.push(true),
                        Inline::FieldSeparator(_) => {
                            if let Some(code) = in_code.last_mut() {
                                *code = false;
                            }
                        },
                        Inline::FieldEnd(_) => {
                            in_code.pop();
                        },
                        Inline::Text { text: run, .. } if !in_code.iter().any(|code| *code) => {
                            text.push_str(run);
                        },
                        Inline::Equation { latex, .. } if !in_code.iter().any(|code| *code) => {
                            text.push_str(latex)
                        },
                        Inline::TextBox { text: run, .. } if !in_code.iter().any(|code| *code) => {
                            text.push_str(run)
                        },
                        Inline::Tab(_) if !in_code.iter().any(|code| *code) => text.push('\t'),
                        _ => {},
                    }
                }
                out.push(text);
            },
            Block::Table(table) => {
                for row in &table.rows {
                    for cell in &row.cells {
                        collect_text(&cell.blocks, out);
                    }
                }
            },
        }
    }
}
