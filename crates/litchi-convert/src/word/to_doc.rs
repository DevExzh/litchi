//! Model to DOC: builds a `litchi_doc` document with its writer.
//!
//! The DOC writer has a fixed set of built-in styles and takes formatting
//! as direct properties, so style formatting is resolved onto every
//! paragraph and run; the style names and hierarchy are kept as user
//! styles. What the writer cannot hold is reported.

use std::collections::HashMap;

use litchi_core::{FileFormat, Position};
use litchi_doc::body_text::SectionValue;
use litchi_doc::parts::chp::{HighlightColor, UnderlineStyle};
use litchi_doc::parts::document_properties::ProtectionSettings;
use litchi_doc::parts::pap::{
    Border as DocBorder, BorderStyle as DocBorderStyle, Borders as DocBorders,
    TabAlignment as DocTabAlignment, TabLeader as DocTabLeader, TabStop as DocTabStop,
};
use litchi_doc::parts::styles::StyleKind as DocStyleKind;
use litchi_doc::parts::tap::{
    BorderStyle as TapBorder, BorderType, CellBorders, CellShading, ShadingPattern as DocPattern,
    VerticalAlignment, VerticalMergeStatus,
};
use litchi_doc::writer::{
    BookmarkEntry, CharacterFormatting, CommentEntry, FloatingPosition, FootnoteEntry,
    HeaderFooterBlock, HeaderFooterParagraph, HeaderFooterTable, HeaderFooterTableCell,
    HeaderFooterTableRow, Kind as DocShapeKind, LineSpacing as DocLineSpacing, ListFormatOverride,
    ListLevel as DocListLevel, ListStructure, ParagraphFormatting, ParagraphItem,
    Picture as DocPicture, Shape as DocShape, StyleDefinition,
};

use crate::error::{Error, Result};
use crate::report::{Category, ImageKind, Location, Reason, Recorder, Story};
use crate::shared::image;
use crate::word::bridge;
use crate::word::model::{
    Alignment, Block, Border, BorderStyle, BreakKind, Defaults, Document, Highlight,
    HorizontalFrom, Inline, LevelText, LineSpacing, NoteKind, ParaProps, Paragraph, RunProps,
    SectionProps, SectionStart, SectionVerticalAlign, Shading, StyleKind, TabAlignment, TabLeader,
    Table, Underline, VerticalAlign, VerticalFrom, VerticalMerge, Wrap,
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
    let (builder, pending_equations, sections) = prepare(model, resources, recorder)?;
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
        recorder,
        builder: litchi_doc::Builder::new(),
        style_slots: Vec::new(),
        default_paragraph: model
            .styles
            .iter()
            .position(|style| style.kind == StyleKind::Paragraph && style.is_default),
        last_paragraph: None,
        cp: 0,
        bookmark_starts: Vec::new(),
        pictures: vec![None; model.images.len()],
        reported: Vec::new(),
        pending_equations: Vec::new(),
        comment_ranges: HashMap::new(),
    };
    if !resources.picture_titles.is_empty() {
        writer.loss_once(
            Category::Images,
            Location::Document,
            Reason::NotRepresentable,
        )?;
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
        let target = litchi_equation::MtefTarget::MathType;
        let limits = recorder.options().equation_limits;
        let font_size = 12.0;
        let Ok((content, losses)) =
            litchi_doc::EquationContent::from_latex(&equation.latex, &target, font_size, &limits)
        else {
            recorder.dropped(
                Category::Equations,
                equation.location,
                Reason::EquationConversionFailed,
            )?;
            continue;
        };
        if !losses.is_empty() {
            recorder.degraded(Category::Equations, equation.location, Reason::Approximated)?;
        }
        edit = edit
            .insert_equation(
                Position::new(equation.paragraph),
                equation.offset,
                litchi_doc::EquationKind::MathType,
                &content,
            )
            .map_err(edit_error)?;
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
        if !section.columns.explicit.is_empty() {
            recorder.degraded(
                Category::Sections,
                Location::Section { index },
                Reason::Approximated,
            )?;
        }
        recorder.converted(Category::Sections, 1);
    }
    Ok(edit)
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
    values
}

struct Writer<'m, 'r, 'o> {
    model: &'m Document,
    recorder: &'r mut Recorder<'o>,
    builder: litchi_doc::Builder,
    /// The DOC style index of each model style.
    style_slots: Vec<Option<u16>>,
    default_paragraph: Option<usize>,
    // The same base applies to every run in a paragraph, and often to the
    // next paragraph too. Retain just one resolved chain per document.
    last_paragraph: Option<(usize, Defaults)>,
    /// The main-story character position of the next character.
    cp: u32,
    /// Open bookmarks: (id, name, start).
    bookmark_starts: Vec<(u32, String, u32)>,
    /// The writer picture of each model image, once prepared.
    pictures: Vec<Option<Option<DocPicture>>>,
    reported: Vec<(Category, Reason)>,
    pending_equations: Vec<PendingEquation>,
    comment_ranges: HashMap<usize, (u32, u32)>,
}

/// Overlays `over` on `base`: every property `over` sets wins.
macro_rules! overlay {
    ($base:expr, $over:expr; $($field:ident),* $(,)?) => {
        $( if $over.$field.is_some() { $base.$field = $over.$field.clone(); } )*
    };
}

pub(super) fn overlay_run(base: &mut RunProps, over: &RunProps) {
    overlay!(base, over;
        bold, bold_cs, italic, italic_cs, underline, underline_color, strike, double_strike,
        caps, small_caps, hidden, outline, shadow, emboss, imprint, no_proof, vertical,
        position, size, size_cs, color, highlight, shading, border, spacing, kerning, scale,
        right_to_left, complex_script, emphasis, special_vanish, revision);
    overlay!(base.fonts, over.fonts; ascii, high_ansi, east_asia, complex_script, hint);
    overlay!(base.language, over.language; latin, east_asia, bidi);
}

pub(super) fn overlay_paragraph(base: &mut ParaProps, over: &ParaProps) {
    overlay!(base, over;
        alignment, indent_left, indent_right, indent_first_line, indent_left_chars,
        indent_right_chars, indent_first_line_chars, space_before, space_after,
        space_before_lines, space_after_lines, space_before_auto, space_after_auto,
        line_spacing, keep_next, keep_lines, page_break_before, widow_control,
        contextual_spacing, suppress_line_numbers, suppress_auto_hyphens, mirror_indents,
        bidi, kinsoku, word_wrap, overflow_punctuation, top_line_punctuation,
        auto_space_east_asian_latin, auto_space_east_asian_numbers, outline_level, shading,
        numbering);
    overlay!(base.borders, over.borders; top, left, bottom, right, between, bar);
    for tab in &over.tabs {
        base.tabs
            .retain(|existing| existing.position != tab.position);
        if tab.alignment != TabAlignment::Clear {
            base.tabs.push(*tab);
        }
    }
}

impl Writer<'_, '_, '_> {
    fn section_columns(&mut self) -> Result<()> {
        for (index, section) in self.model.sections.iter().enumerate() {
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

    /// The style chain of `index`, root first.
    fn chain(&self, index: Option<usize>) -> Vec<usize> {
        let mut chain = Vec::new();
        let mut current = index;
        while let Some(style) = current {
            if chain.contains(&style) || chain.len() > 64 {
                break;
            }
            chain.push(style);
            current = self
                .model
                .styles
                .get(style)
                .and_then(|style| style.based_on);
        }
        chain.reverse();
        chain
    }

    fn paragraph_defaults(&mut self, style: Option<usize>) -> &Defaults {
        let Some(index) = style.or(self.default_paragraph) else {
            return &self.model.defaults;
        };
        if self
            .last_paragraph
            .as_ref()
            .is_none_or(|(last, _)| *last != index)
        {
            let mut defaults = self.model.defaults.clone();
            for base in self.chain(Some(index)) {
                let style = &self.model.styles[base];
                overlay_paragraph(&mut defaults.paragraph, &style.paragraph);
                overlay_run(&mut defaults.run, &style.run);
            }
            self.last_paragraph = Some((index, defaults));
        }
        &self
            .last_paragraph
            .as_ref()
            .expect("resolved paragraph style")
            .1
    }

    fn effective_paragraph(&mut self, props: &ParaProps) -> ParaProps {
        let mut effective = self.paragraph_defaults(props.style).paragraph.clone();
        overlay_paragraph(&mut effective, props);
        effective.style = props.style.or(self.default_paragraph);
        effective
    }

    fn effective_run(&mut self, paragraph_style: Option<usize>, props: &RunProps) -> RunProps {
        let mut effective = self.paragraph_defaults(paragraph_style).run.clone();
        for index in self.chain(props.style) {
            overlay_run(&mut effective, &self.model.styles[index].run);
        }
        overlay_run(&mut effective, props);
        effective.style = props.style;
        effective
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
            definition.flags.hidden = style.hidden;
            definition.flags.semi_hidden = style.semi_hidden;
            definition.flags.quick_format = style.quick_format;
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

    fn lists(&mut self) -> Result<()> {
        for definition in &self.model.numbering.definitions {
            let mut structure = ListStructure::new(definition.id);
            structure.template_id = definition.template.unwrap_or(0);
            structure.levels = (0..9u8)
                .map(|number| {
                    let Some(level) = definition.levels.get(usize::from(number)) else {
                        return DocListLevel::new(1, litchi_doc::writer::NumberFormat::Arabic);
                    };
                    let format = litchi_doc::writer::NumberFormat::try_from(level.format.0)
                        .unwrap_or(litchi_doc::writer::NumberFormat::Arabic);
                    let mut doc = DocListLevel::new(level.start, format);
                    doc.number_text = level
                        .text
                        .iter()
                        .map(|part| match part {
                            LevelText::Literal(text) => text.clone(),
                            LevelText::Level(level) => format!("%{}", u16::from(*level) + 1),
                        })
                        .collect();
                    doc.indent_left = level.paragraph.indent_left.unwrap_or(0);
                    doc.indent_hanging =
                        level.paragraph.indent_first_line.map_or(0, |first| -first);
                    doc
                })
                .collect();
            self.builder.add_list(structure);
        }
        for (index, instance) in self.model.numbering.instances.iter().enumerate() {
            let Some(definition) = self.model.numbering.definitions.get(instance.definition) else {
                continue;
            };
            let lfo_id = u32::try_from(index + 1).unwrap_or(u32::MAX);
            let lfo = ListFormatOverride::new(definition.id, lfo_id);
            if instance.start_overrides.is_empty() {
                self.builder.add_list_override(lfo);
            } else if self
                .builder
                .add_list_override_start_values(lfo, &instance.start_overrides)
                .is_err()
            {
                self.recorder.degraded(
                    Category::Numbering,
                    Location::Document,
                    Reason::NotRepresentable,
                )?;
            }
        }
        self.recorder.converted(
            Category::Numbering,
            self.model.numbering.definitions.len() as u64,
        );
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
            Some(picture) if picture.kind != ImageKind::Pict => {
                DocPicture::new(picture.bytes.into_owned())
                    .or_else(|_| DocPicture::from_parts(data.bytes.clone(), 1440, 1440))
                    .ok()
            },
            _ => None,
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
        if paragraph
            .revision_ranges()
            .any(|range| range.owner.is_some())
        {
            // Binary publication cannot retain the review transaction, even
            // for marks or embedded items that bypass character formatting.
            self.loss_once(Category::TrackedChanges, location, Reason::NotRepresentable)?;
        }
        let props = self.effective_paragraph(&paragraph.props);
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
        let formatting = self.paragraph_formatting(&props, &paragraph.props);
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
        let paragraph_reference_start = self
            .cp
            .saturating_add(paragraph_output_length(paragraph).max(1));
        let mut reference_ordinal = 0u32;
        let last_content = paragraph.inlines.iter().rposition(|rest| {
            matches!(
                rest,
                Inline::Text { .. }
                    | Inline::Tab(_)
                    | Inline::Picture(_)
                    | Inline::Equation { .. }
                    | Inline::TextBox { .. }
            )
        });
        for (position, inline, keep) in projected_fields(paragraph) {
            if !keep {
                self.loss_once(Category::Fields, location, Reason::CachedValueOnly)?;
                continue;
            }
            let at_end = last_content.is_none_or(|last| position >= last);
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
                    let text = "(".to_owned();
                    if main {
                        self.cp += utf16_len(&text);
                        paragraph_offset = paragraph_offset.saturating_add(utf16_len(&text));
                    }
                    items.push(ParagraphItem::Text(text, formatting));
                    continue;
                },
                Inline::FieldBegin(props) => ("\u{13}".to_owned(), props, true),
                Inline::FieldSeparator(props) => ("\u{14}".to_owned(), props, true),
                Inline::FieldEnd(props) => ("\u{15}".to_owned(), props, true),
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
                Inline::NoteReference { kind, index, .. } => {
                    if !main {
                        self.loss_once(
                            Category::FootnotesEndnotes,
                            location,
                            Reason::NotYetSupported,
                        )?;
                    } else {
                        if paragraph_output_length(paragraph) == 0
                            && items.is_empty()
                            && paragraph_offset == 0
                        {
                            items.push(ParagraphItem::Text(
                                " ".to_owned(),
                                CharacterFormatting::default(),
                            ));
                            self.cp += 1;
                            paragraph_offset += 1;
                        }
                        let reference_cp = paragraph_reference_start + reference_ordinal;
                        reference_ordinal += 1;
                        self.note(*kind, *index, location, at_end, reference_cp)?;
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
                    } else {
                        if paragraph_output_length(paragraph) == 0
                            && items.is_empty()
                            && paragraph_offset == 0
                        {
                            items.push(ParagraphItem::Text(
                                " ".to_owned(),
                                CharacterFormatting::default(),
                            ));
                            self.cp += 1;
                            paragraph_offset += 1;
                        }
                        let reference_cp = paragraph_reference_start + reference_ordinal;
                        reference_ordinal += 1;
                        self.comment(*index, location, at_end, reference_cp)?;
                    }
                    continue;
                },
                Inline::Picture(picture) => {
                    if picture.description.is_some() {
                        self.loss_once(Category::Images, location, Reason::NotRepresentable)?;
                    }
                    let Some(doc) = self.picture(picture.image, location)? else {
                        continue;
                    };
                    let twips =
                        |emu: i64| u32::try_from((emu / 635).clamp(1, 31_680)).unwrap_or(1440);
                    let doc = doc
                        .clone()
                        .with_dimensions_twips(twips(picture.width), twips(picture.height))
                        .unwrap_or(doc);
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
                        self.recorder.converted(Category::Shapes, 1);
                        let _ = props;
                        continue;
                    }
                },
                Inline::Equation { latex, .. } => {
                    if main {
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
            self.cp += 1;
        }
        Ok((items, formatting))
    }

    fn note(
        &mut self,
        kind: NoteKind,
        index: usize,
        location: Location,
        at_end: bool,
        reference_cp: u32,
    ) -> Result<()> {
        let note = match kind {
            NoteKind::Footnote => self.model.footnotes.get(index).cloned(),
            NoteKind::Endnote => self.model.endnotes.get(index).cloned(),
        };
        let Some(note) = note else {
            return Ok(());
        };
        let paragraphs = self.cell_paragraphs(&note.blocks, location)?;
        let mut runs = Vec::new();
        let story = match kind {
            NoteKind::Footnote => Story::Footnote,
            NoteKind::Endnote => Story::Endnote,
        };
        for (paragraph_index, paragraph) in paragraphs.iter().enumerate() {
            let (paragraph_runs, _) = self.story_runs(paragraph, story, paragraph_index)?;
            runs.extend(paragraph_runs);
        }
        let text = blocks_text(&note.blocks);
        let number = u16::try_from(index + 1).unwrap_or(u16::MAX);
        let entry = FootnoteEntry::new(reference_cp, text, number).with_runs(runs);
        match kind {
            NoteKind::Footnote => self.builder.add_footnote(entry),
            NoteKind::Endnote => self.builder.add_endnote(entry),
        }
        self.cp += 1;
        self.recorder.converted(Category::FootnotesEndnotes, 1);
        if !at_end {
            self.loss_once(Category::FootnotesEndnotes, location, Reason::Approximated)?;
        }
        Ok(())
    }

    fn comment(
        &mut self,
        index: usize,
        location: Location,
        at_end: bool,
        reference_cp: u32,
    ) -> Result<()> {
        let Some(comment) = self.model.comments.get(index).cloned() else {
            return Ok(());
        };
        let mut entry = CommentEntry::new(
            reference_cp,
            blocks_text(&comment.blocks),
            comment.author.clone(),
            comment.initials.clone(),
        );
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
        self.builder.add_comment(entry);
        self.cp += 1;
        self.recorder.converted(Category::Comments, 1);
        self.loss_once(Category::Comments, location, Reason::FlattenedToText)?;
        if !at_end {
            self.loss_once(Category::Comments, location, Reason::Approximated)?;
        }
        Ok(())
    }

    fn main_paragraph(&mut self, paragraph: &Paragraph, index: usize) -> Result<()> {
        let (items, formatting) = self.paragraph_items(paragraph, Story::Main, index, true)?;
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
        let mut runs = Vec::new();
        for item in items {
            match item {
                ParagraphItem::Text(text, formatting) => runs.push((text, formatting)),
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

    fn table(&mut self, table: &Table, index: usize) -> Result<()> {
        let location = Location::Table { index };
        let columns: usize = table
            .rows
            .iter()
            .map(|row| {
                row.cells
                    .iter()
                    .map(|cell| usize::from(cell.props.grid_span.max(1)))
                    .sum::<usize>()
            })
            .max()
            .unwrap_or(1)
            .clamp(1, 63);
        if table.rows.is_empty() {
            return Ok(());
        }
        if columns > MAX_TABLE_COLUMNS {
            // A row this wide does not fit one PAPX page of the DOC writer:
            // keep its cell text as paragraphs.
            self.loss_once(
                Category::Tables,
                location,
                Reason::ExceedsTargetLimit {
                    limit: crate::report::TargetLimit::TableColumns,
                    value: columns as u64,
                    maximum: MAX_TABLE_COLUMNS as u64,
                },
            )?;
            let paragraphs: Vec<Paragraph> = self
                .cell_paragraphs(
                    &table
                        .rows
                        .iter()
                        .flat_map(|row| {
                            row.cells
                                .iter()
                                .flat_map(|cell| cell.blocks.iter().cloned())
                        })
                        .collect::<Vec<_>>(),
                    location,
                )?
                .into_iter()
                .cloned()
                .collect();
            for (offset, paragraph) in paragraphs.iter().enumerate() {
                self.main_paragraph(paragraph, index + offset)?;
            }
            return Ok(());
        }
        let table_index = self
            .builder
            .add_table_in_flow(table.rows.len(), columns)
            .map_err(write_error)?;
        let widths: Vec<u16> = (0..columns)
            .map(|column| {
                table
                    .grid
                    .get(column)
                    .and_then(|width| u16::try_from(*width).ok())
                    .filter(|width| *width > 0)
                    .unwrap_or(u16::try_from(8640 / columns).unwrap_or(1440))
            })
            .collect();
        let mut header_prefix = true;
        let mut merging = vec![false; columns];
        for (row_index, row) in table.rows.iter().enumerate() {
            let mut formatting = litchi_doc::writer::TableRow::default();
            header_prefix &= row.props.header;
            formatting.is_header = header_prefix;
            formatting.allow_break = !row.props.cant_split;
            formatting.height = match row.props.height {
                Some(crate::word::model::RowHeight::AtLeast(value)) => {
                    i16::try_from(value).unwrap_or(i16::MAX)
                },
                Some(crate::word::model::RowHeight::Exact(value)) => {
                    -i16::try_from(value).unwrap_or(i16::MAX)
                },
                None => 0,
            };
            let mut column = 0usize;
            for cell in &row.cells {
                let span = usize::from(cell.props.grid_span.max(1));
                for part in 0..span {
                    if column >= columns {
                        break;
                    }
                    let mut doc_cell = litchi_doc::writer::TableCell {
                        width: widths[column],
                        merged: part > 0,
                        ..Default::default()
                    };
                    doc_cell.vertical_merge = match cell.props.vertical_merge {
                        Some(VerticalMerge::Restart) => {
                            merging[column] = true;
                            VerticalMergeStatus::First
                        },
                        Some(VerticalMerge::Continue) if merging[column] => {
                            VerticalMergeStatus::Merged
                        },
                        Some(VerticalMerge::Continue) => {
                            merging[column] = true;
                            VerticalMergeStatus::First
                        },
                        None => {
                            merging[column] = false;
                            VerticalMergeStatus::None
                        },
                    };
                    if part == 0 {
                        doc_cell.vertical_alignment = match cell.props.vertical_align {
                            Some(crate::word::model::CellVerticalAlign::Center) => {
                                VerticalAlignment::Center
                            },
                            Some(crate::word::model::CellVerticalAlign::Bottom) => {
                                VerticalAlignment::Bottom
                            },
                            _ => VerticalAlignment::Top,
                        };
                        let borders = &cell.props.borders;
                        let fallback = &table.props.borders;
                        doc_cell.borders = CellBorders {
                            top: borders.top.or(fallback.top).map(tap_border),
                            left: borders.left.or(fallback.left).map(tap_border),
                            bottom: borders.bottom.or(fallback.bottom).map(tap_border),
                            right: borders.right.or(fallback.right).map(tap_border),
                            diagonal_down: None,
                            diagonal_up: None,
                        };
                        doc_cell.shading = cell.props.shading.map(cell_shading);
                        doc_cell.no_wrap = cell.props.no_wrap;
                        doc_cell.fit_text = cell.props.fit_text;
                    }
                    formatting.cells.push(doc_cell);
                    column += 1;
                }
            }
            while formatting.cells.len() < columns {
                merging[formatting.cells.len()] = false;
                formatting.cells.push(litchi_doc::writer::TableCell {
                    width: widths[formatting.cells.len()],
                    ..Default::default()
                });
            }
            let row_bytes = formatting.encoded_len().unwrap_or(usize::MAX);
            if row_bytes > MAX_ROW_PROPERTY_BYTES {
                for cell in &mut formatting.cells {
                    cell.borders = CellBorders::default();
                }
                self.loss_once(
                    Category::Tables,
                    location,
                    Reason::ExceedsTargetLimit {
                        limit: crate::report::TargetLimit::RecordSize,
                        value: row_bytes as u64,
                        maximum: MAX_ROW_PROPERTY_BYTES as u64,
                    },
                )?;
            }
            if formatting.encoded_len().unwrap_or(usize::MAX) > MAX_ROW_PROPERTY_BYTES {
                for cell in &mut formatting.cells {
                    cell.shading = None;
                    cell.padding_top = None;
                    cell.padding_left = None;
                    cell.padding_bottom = None;
                    cell.padding_right = None;
                }
            }
            if self
                .builder
                .set_table_row_formatting(table_index, row_index, formatting)
                .is_err()
            {
                self.loss_once(Category::Tables, location, Reason::Approximated)?;
            }
            let mut column = 0usize;
            for cell in &row.cells {
                let span = usize::from(cell.props.grid_span.max(1));
                if column >= columns {
                    self.loss_once(
                        Category::Tables,
                        location,
                        Reason::ExceedsTargetLimit {
                            limit: crate::report::TargetLimit::TableColumns,
                            value: columns as u64 + 1,
                            maximum: 63,
                        },
                    )?;
                    break;
                }
                let mut paragraph_number = 0usize;
                let mut nested_seen = false;
                for block in &cell.blocks {
                    let Block::Paragraph(paragraph) = block else {
                        if let Block::Table(nested) = block {
                            nested_seen = true;
                            self.nested_table(table_index, row_index, column, nested, location)?;
                        }
                        continue;
                    };
                    if nested_seen {
                        self.loss_once(Category::Tables, location, Reason::Approximated)?;
                    }
                    if paragraph.inlines.iter().any(|inline| {
                        matches!(inline, Inline::Picture(picture) if picture.floating.is_some())
                    }) {
                        self.recorder.degraded(
                            Category::Images,
                            Location::TableCell {
                                table: index,
                                row: row_index,
                                column,
                            },
                            Reason::Approximated,
                        )?;
                    }
                    let (items, formatting) =
                        self.paragraph_items(paragraph, Story::Main, index, false)?;
                    self.cp += paragraph_output_length(paragraph) + 1;
                    let result = if paragraph_number == 0 {
                        self.builder.set_table_cell_paragraph_items(
                            table_index,
                            row_index,
                            column,
                            items,
                            formatting,
                        )
                    } else {
                        self.builder.append_table_cell_paragraph_items(
                            table_index,
                            row_index,
                            column,
                            items,
                            formatting,
                        )
                    };
                    result.map_err(write_error)?;
                    paragraph_number += 1;
                }
                if paragraph_number == 0 && !nested_seen {
                    self.cp += 1;
                }
                // Merged continuation cells hold one empty paragraph each.
                self.cp += u32::try_from(span.saturating_sub(1)).unwrap_or(0);
                column += span;
            }
            for _ in column..columns {
                self.cp += 1;
            }
            // The row-end mark.
            self.cp += 1;
        }
        // The paragraph the writer adds after each table.
        self.cp += 1;
        self.recorder.converted(Category::Tables, 1);
        Ok(())
    }

    fn nested_table(
        &mut self,
        parent_table: usize,
        parent_row: usize,
        parent_column: usize,
        table: &Table,
        location: Location,
    ) -> Result<()> {
        let root = litchi_doc::writer::Builder::table_path(parent_table);
        self.nested_table_path(&root, parent_row, parent_column, table, location, 1)
    }

    fn nested_table_path(
        &mut self,
        parent: &litchi_doc::writer::TablePath,
        parent_row: usize,
        parent_column: usize,
        table: &Table,
        location: Location,
        depth: usize,
    ) -> Result<()> {
        if depth > 8 {
            self.loss_once(Category::Tables, location, Reason::FlattenedToText)?;
            return Ok(());
        }
        let columns = table
            .rows
            .iter()
            .map(|row| {
                row.cells
                    .iter()
                    .map(|cell| usize::from(cell.props.grid_span.max(1)))
                    .sum::<usize>()
            })
            .max()
            .unwrap_or(1)
            .clamp(1, MAX_TABLE_COLUMNS);
        if table.rows.is_empty() {
            return Ok(());
        }
        let widths: Vec<u16> = (0..columns)
            .map(|column| {
                table
                    .grid
                    .get(column)
                    .and_then(|width| u16::try_from(*width).ok())
                    .filter(|width| *width > 0)
                    .unwrap_or(u16::try_from(8640 / columns).unwrap_or(1440))
            })
            .collect();
        let mut prepared = Vec::with_capacity(table.rows.len());
        for (row_index, row) in table.rows.iter().enumerate() {
            let height = match row.props.height {
                Some(crate::word::model::RowHeight::AtLeast(value)) => {
                    i16::try_from(value).unwrap_or(i16::MAX)
                },
                Some(crate::word::model::RowHeight::Exact(value)) => {
                    -i16::try_from(value).unwrap_or(i16::MAX)
                },
                None => 0,
            };
            let mut formatting = litchi_doc::writer::TableRow {
                is_header: row.props.header,
                allow_break: !row.props.cant_split,
                height,
                ..Default::default()
            };
            let mut column = 0usize;
            for cell in &row.cells {
                let span = usize::from(cell.props.grid_span.max(1));
                for part in 0..span {
                    if column >= columns {
                        break;
                    }
                    let mut doc_cell = litchi_doc::writer::TableCell {
                        width: widths[column],
                        merged: part > 0,
                        ..Default::default()
                    };
                    if part == 0 {
                        doc_cell.vertical_merge = match cell.props.vertical_merge {
                            Some(VerticalMerge::Restart) => VerticalMergeStatus::First,
                            Some(VerticalMerge::Continue) => VerticalMergeStatus::Merged,
                            None => VerticalMergeStatus::None,
                        };
                        let fallback = &table.props.borders;
                        doc_cell.borders = CellBorders {
                            top: cell.props.borders.top.or(fallback.top).map(tap_border),
                            left: cell.props.borders.left.or(fallback.left).map(tap_border),
                            bottom: cell
                                .props
                                .borders
                                .bottom
                                .or(fallback.bottom)
                                .map(tap_border),
                            right: cell.props.borders.right.or(fallback.right).map(tap_border),
                            diagonal_down: None,
                            diagonal_up: None,
                        };
                        doc_cell.shading = cell.props.shading.map(cell_shading);
                        doc_cell.no_wrap = cell.props.no_wrap;
                        doc_cell.fit_text = cell.props.fit_text;
                    }
                    formatting.cells.push(doc_cell);
                    column += 1;
                }
            }
            while formatting.cells.len() < columns {
                formatting.cells.push(litchi_doc::writer::TableCell {
                    width: widths[formatting.cells.len()],
                    ..Default::default()
                });
            }
            let row_formatting = formatting;
            let mut prepared_cells = Vec::new();
            column = 0;
            for cell in &row.cells {
                let span = usize::from(cell.props.grid_span.max(1));
                if column >= columns {
                    break;
                }
                let paragraphs = cell
                    .blocks
                    .iter()
                    .filter_map(|block| match block {
                        Block::Paragraph(paragraph) => Some(paragraph),
                        Block::Table(_) => None,
                    })
                    .collect::<Vec<_>>();
                let child_tables = cell
                    .blocks
                    .iter()
                    .filter_map(|block| match block {
                        Block::Table(table) => Some(table),
                        Block::Paragraph(_) => None,
                    })
                    .collect::<Vec<_>>();
                let mut prepared_paragraphs = Vec::new();
                for paragraph in paragraphs {
                    let (items, paragraph_formatting) = self.paragraph_items(
                        paragraph,
                        Story::Main,
                        parent_row + row_index,
                        false,
                    )?;
                    prepared_paragraphs.push((items, paragraph_formatting));
                }
                prepared_cells.push((column, prepared_paragraphs, child_tables));
                column += span;
            }
            prepared.push((row_formatting, prepared_cells));
        }
        let current = self
            .builder
            .add_nested_table_path_in_cell(
                parent,
                parent_row,
                parent_column,
                table.rows.len(),
                columns,
            )
            .map_err(write_error)?;
        for (row_index, (formatting, cells)) in prepared.into_iter().enumerate() {
            self.builder
                .set_table_path_row_formatting(&current, row_index, formatting)
                .map_err(write_error)?;
            for (column, paragraphs, children) in cells {
                for (number, (items, paragraph_formatting)) in paragraphs.into_iter().enumerate() {
                    let result = if number == 0 {
                        self.builder.set_table_path_cell_paragraph_items(
                            &current,
                            row_index,
                            column,
                            items,
                            paragraph_formatting,
                        )
                    } else {
                        self.builder.append_table_path_cell_paragraph_items(
                            &current,
                            row_index,
                            column,
                            items,
                            paragraph_formatting,
                        )
                    };
                    result.map_err(write_error)?;
                }
                for child in children {
                    self.nested_table_path(
                        &current,
                        row_index,
                        column,
                        child,
                        location,
                        depth + 1,
                    )?;
                }
            }
        }
        self.recorder.converted(Category::Tables, 1);
        Ok(())
    }

    /// A cell's paragraphs, flattening nested tables.
    fn cell_paragraphs<'b>(
        &mut self,
        blocks: &'b [Block],
        location: Location,
    ) -> Result<Vec<&'b Paragraph>> {
        let mut out = Vec::new();
        for block in blocks {
            match block {
                Block::Paragraph(paragraph) => out.push(paragraph),
                Block::Table(table) => {
                    self.loss_once(Category::Tables, location, Reason::FlattenedToText)?;
                    for row in &table.rows {
                        for cell in &row.cells {
                            out.extend(self.cell_paragraphs(&cell.blocks, location)?);
                        }
                    }
                },
            }
        }
        Ok(out)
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

    fn header_table(
        &mut self,
        table: &Table,
        story: Story,
        location: Location,
    ) -> Result<HeaderFooterTable> {
        let columns: usize = table
            .rows
            .iter()
            .map(|row| {
                row.cells
                    .iter()
                    .map(|cell| usize::from(cell.props.grid_span.max(1)))
                    .sum::<usize>()
            })
            .max()
            .unwrap_or(1)
            .clamp(1, 63);
        if table.rows.is_empty() {
            self.loss_once(Category::Tables, location, Reason::NotRepresentable)?;
            return Ok(HeaderFooterTable::default());
        }
        let widths: Vec<u16> = (0..columns)
            .map(|column| {
                table
                    .grid
                    .get(column)
                    .and_then(|width| u16::try_from(*width).ok())
                    .filter(|width| *width > 0)
                    .unwrap_or(u16::try_from(8640 / columns).unwrap_or(1440))
            })
            .collect();
        let mut header_prefix = true;
        let mut merging = vec![false; columns];
        let mut rows = Vec::with_capacity(table.rows.len());
        for (row_index, row) in table.rows.iter().enumerate() {
            let mut formatting = litchi_doc::writer::TableRow::default();
            header_prefix &= row.props.header;
            formatting.is_header = header_prefix;
            formatting.allow_break = !row.props.cant_split;
            formatting.height = match row.props.height {
                Some(crate::word::model::RowHeight::AtLeast(value)) => {
                    i16::try_from(value).unwrap_or(i16::MAX)
                },
                Some(crate::word::model::RowHeight::Exact(value)) => {
                    -i16::try_from(value).unwrap_or(i16::MAX)
                },
                None => 0,
            };
            let mut cells = Vec::new();
            let mut column = 0usize;
            for cell in &row.cells {
                let span = usize::from(cell.props.grid_span.max(1));
                for part in 0..span {
                    if column >= columns {
                        break;
                    }
                    let mut doc_cell = litchi_doc::writer::TableCell {
                        width: widths[column],
                        merged: part > 0,
                        ..Default::default()
                    };
                    doc_cell.vertical_merge = match cell.props.vertical_merge {
                        Some(VerticalMerge::Restart) => {
                            merging[column] = true;
                            VerticalMergeStatus::First
                        },
                        Some(VerticalMerge::Continue) if merging[column] => {
                            VerticalMergeStatus::Merged
                        },
                        Some(VerticalMerge::Continue) => {
                            merging[column] = true;
                            VerticalMergeStatus::First
                        },
                        None => {
                            merging[column] = false;
                            VerticalMergeStatus::None
                        },
                    };
                    let blocks = if part == 0 {
                        self.header_blocks(&cell.blocks, story, location)?
                    } else {
                        vec![HeaderFooterBlock::Paragraph(HeaderFooterParagraph::plain(
                            "",
                        ))]
                    };
                    if part == 0 {
                        doc_cell.vertical_alignment = match cell.props.vertical_align {
                            Some(crate::word::model::CellVerticalAlign::Center) => {
                                VerticalAlignment::Center
                            },
                            Some(crate::word::model::CellVerticalAlign::Bottom) => {
                                VerticalAlignment::Bottom
                            },
                            _ => VerticalAlignment::Top,
                        };
                        let borders = &cell.props.borders;
                        let fallback = &table.props.borders;
                        doc_cell.borders = CellBorders {
                            top: borders.top.or(fallback.top).map(tap_border),
                            left: borders.left.or(fallback.left).map(tap_border),
                            bottom: borders.bottom.or(fallback.bottom).map(tap_border),
                            right: borders.right.or(fallback.right).map(tap_border),
                            diagonal_down: None,
                            diagonal_up: None,
                        };
                        doc_cell.shading = cell.props.shading.map(cell_shading);
                        doc_cell.no_wrap = cell.props.no_wrap;
                        doc_cell.fit_text = cell.props.fit_text;
                        doc_cell.padding_top = cell
                            .props
                            .margins
                            .top
                            .and_then(|value| u16::try_from(value).ok());
                        doc_cell.padding_left = cell
                            .props
                            .margins
                            .left
                            .and_then(|value| u16::try_from(value).ok());
                        doc_cell.padding_bottom = cell
                            .props
                            .margins
                            .bottom
                            .and_then(|value| u16::try_from(value).ok());
                        doc_cell.padding_right = cell
                            .props
                            .margins
                            .right
                            .and_then(|value| u16::try_from(value).ok());
                    }
                    formatting.cells.push(doc_cell);
                    cells.push(HeaderFooterTableCell { blocks });
                    column += 1;
                }
            }
            while formatting.cells.len() < columns {
                merging[formatting.cells.len()] = false;
                formatting.cells.push(litchi_doc::writer::TableCell {
                    width: widths[formatting.cells.len()],
                    ..Default::default()
                });
                cells.push(HeaderFooterTableCell {
                    blocks: vec![HeaderFooterBlock::Paragraph(HeaderFooterParagraph::plain(
                        "",
                    ))],
                });
            }
            let row_bytes = formatting.encoded_len().unwrap_or(usize::MAX);
            if row_bytes > MAX_ROW_PROPERTY_BYTES {
                for cell in &mut formatting.cells {
                    cell.borders = CellBorders::default();
                }
                self.loss_once(
                    Category::Tables,
                    location,
                    Reason::ExceedsTargetLimit {
                        limit: crate::report::TargetLimit::RecordSize,
                        value: row_bytes as u64,
                        maximum: MAX_ROW_PROPERTY_BYTES as u64,
                    },
                )?;
            }
            if formatting.encoded_len().unwrap_or(usize::MAX) > MAX_ROW_PROPERTY_BYTES {
                for cell in &mut formatting.cells {
                    cell.shading = None;
                    cell.padding_top = None;
                    cell.padding_left = None;
                    cell.padding_bottom = None;
                    cell.padding_right = None;
                }
            }
            rows.push(HeaderFooterTableRow { cells, formatting });
            let _ = row_index;
        }
        Ok(HeaderFooterTable { rows })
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

    fn paragraph_formatting(&self, props: &ParaProps, direct: &ParaProps) -> ParagraphFormatting {
        let mut formatting = ParagraphFormatting {
            style_index: props
                .style
                .filter(|style| {
                    self.model
                        .styles
                        .get(*style)
                        .is_some_and(|style| style.kind == StyleKind::Paragraph)
                })
                .and_then(|style| self.style_slots.get(style).copied().flatten()),
            alignment: props.alignment.map(|alignment| match alignment {
                Alignment::Left => 0,
                Alignment::Center => 1,
                Alignment::Right => 2,
                Alignment::Justify
                | Alignment::JustifyLow
                | Alignment::JustifyMedium
                | Alignment::JustifyHigh => 3,
                Alignment::Distribute | Alignment::ThaiDistribute => 4,
            }),
            left_indent_chars: props.indent_left_chars.and_then(|n| i16::try_from(n).ok()),
            right_indent_chars: props.indent_right_chars.and_then(|n| i16::try_from(n).ok()),
            first_line_indent_chars: props
                .indent_first_line_chars
                .and_then(|n| i16::try_from(n).ok()),
            auto_space_east_asian_latin: props.auto_space_east_asian_latin,
            auto_space_east_asian_numbers: props.auto_space_east_asian_numbers,
            left_indent: props.indent_left,
            right_indent: props.indent_right,
            first_line_indent: props.indent_first_line,
            space_before: props.space_before,
            space_after: props.space_after,
            space_before_auto: props.space_before_auto,
            space_after_auto: props.space_after_auto,
            widow_control: props.widow_control,
            keep: props.keep_lines,
            keep_with_next: props.keep_next,
            page_break_before: props.page_break_before,
            bidi: props.bidi,
            outline_level: props.outline_level,
            contextual_spacing: props.contextual_spacing,
            mirror_indents: props.mirror_indents,
            no_line_numbering: props.suppress_line_numbers,
            no_auto_hyphenation: props.suppress_auto_hyphens,
            kinsoku: props.kinsoku,
            word_wrap: props.word_wrap,
            line_spacing: props.line_spacing.and_then(|spacing| match spacing {
                LineSpacing::Auto(value) => DocLineSpacing::multiple_240ths(value).ok(),
                LineSpacing::AtLeast(value) => DocLineSpacing::at_least_twips(value).ok(),
                LineSpacing::Exact(value) => DocLineSpacing::exact_twips(value).ok(),
            }),
            ..ParagraphFormatting::default()
        };
        if let Some(numbering) = props.numbering {
            formatting.ilvl = Some(numbering.level.min(8));
            formatting.ilfo = Some(
                numbering
                    .instance
                    .map_or(0, |instance| u16::try_from(instance + 1).unwrap_or(0)),
            );
        }
        if let Some(shading) = props.shading {
            formatting.shading = Some(cell_shading(shading));
        }
        formatting.borders = DocBorders {
            top: props.borders.top.map(paragraph_border),
            left: props.borders.left.map(paragraph_border),
            bottom: props.borders.bottom.map(paragraph_border),
            right: props.borders.right.map(paragraph_border),
            between: props.borders.between.map(paragraph_border),
            bar: props.borders.bar.map(paragraph_border),
        };
        formatting.tab_stops_to_add = props
            .tabs
            .iter()
            .filter(|tab| tab.alignment != TabAlignment::Clear)
            .take(MAX_TABS)
            .map(|tab| DocTabStop {
                position: tab.position,
                alignment: match tab.alignment {
                    TabAlignment::Center => DocTabAlignment::Center,
                    TabAlignment::Right => DocTabAlignment::Right,
                    TabAlignment::Decimal => DocTabAlignment::Decimal,
                    TabAlignment::Bar => DocTabAlignment::Bar,
                    TabAlignment::Left | TabAlignment::Clear => DocTabAlignment::Left,
                },
                leader: match tab.leader {
                    TabLeader::None => DocTabLeader::None,
                    TabLeader::Dot => DocTabLeader::Dots,
                    TabLeader::Hyphen => DocTabLeader::Hyphens,
                    TabLeader::Underscore => DocTabLeader::Underline,
                    TabLeader::Heavy => DocTabLeader::Heavy,
                    TabLeader::MiddleDot => DocTabLeader::MiddleDot,
                },
            })
            .collect();
        let _ = direct;
        formatting
    }

    fn character_formatting(
        &mut self,
        paragraph_style: Option<usize>,
        direct: &RunProps,
        location: Location,
    ) -> Result<CharacterFormatting> {
        let props = self.effective_run(paragraph_style, direct);
        if props.revision.is_some() {
            self.loss_once(Category::TrackedChanges, location, Reason::NotYetSupported)?;
        }
        if props.emphasis.is_some() || props.border.is_some() || props.shading.is_some() {
            self.loss_once(
                Category::CharacterFormatting,
                location,
                Reason::NotYetSupported,
            )?;
        }
        if props
            .revision
            .as_ref()
            .is_some_and(|revision| revision.kind == crate::word::model::RevisionKind::Deleted)
        {
            // Deleted text is kept, hidden, so its words survive.
            return Ok(CharacterFormatting {
                hidden: Some(true),
                strike: Some(true),
                ..CharacterFormatting::default()
            });
        }
        Ok(CharacterFormatting {
            style_index: props
                .style
                .filter(|style| {
                    self.model.styles.get(*style).is_some_and(|style| {
                        style.kind == StyleKind::Character
                            && style.builtin
                                != Some(crate::word::model::BuiltinStyle::DefaultParagraphFont)
                    })
                })
                .and_then(|style| self.style_slots.get(style).copied().flatten())
                .filter(|slot| *slot >= 15),
            bold: props.bold,
            italic: props.italic,
            underline: props
                .underline
                .map(|underline| underline != Underline::None),
            underline_style: props.underline.map(underline_style),
            strike: props.strike,
            double_strike: props.double_strike,
            superscript: props
                .vertical
                .map(|vertical| vertical == VerticalAlign::Superscript),
            subscript: props
                .vertical
                .map(|vertical| vertical == VerticalAlign::Subscript),
            small_caps: props.small_caps,
            all_caps: props.caps,
            hidden: props.hidden,
            font_size: props.size,
            font_name: props.fonts.ascii,
            other_font: props.fonts.high_ansi,
            east_asian_font: props.fonts.east_asia,
            complex_script_font: props.fonts.complex_script,
            color: props
                .color
                .flatten()
                .map(|color| (color.r, color.g, color.b)),
            highlight: props.highlight.map(highlight),
            language: props.language.latin,
            east_asian_language: props.language.east_asia,
            complex_script_language: props.language.bidi,
            spacing: props.spacing,
            kerning: props.kerning,
            scale: props.scale,
            outline: props.outline,
            shadow: props.shadow,
            emboss: props.emboss,
            imprint: props.imprint,
            no_proof: props.no_proof,
            right_to_left: props.right_to_left,
            bold_complex_script: props.bold_cs,
            italic_complex_script: props.italic_cs,
            complex_script_size: props.size_cs,
            position: props
                .position
                .and_then(|position| litchi_doc::parts::chp::CharacterPosition::new(position).ok()),
            ..CharacterFormatting::default()
        })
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

/// The largest row property set kept with its cell borders; a row-end
/// PAPX must fit one FKP page.
const MAX_ROW_PROPERTY_BYTES: usize = 400;

/// The widest table the DOC writer's row properties hold.
const MAX_TABLE_COLUMNS: usize = 20;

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
    projected_fields(paragraph).fold(0u32, |length, (_, inline, keep)| {
        if !keep {
            return length;
        }
        length.saturating_add(match inline {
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
        })
    })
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

const fn underline_style(underline: Underline) -> UnderlineStyle {
    match underline {
        Underline::None => UnderlineStyle::None,
        Underline::Single | Underline::DashLong => UnderlineStyle::Single,
        Underline::Words => UnderlineStyle::WordsOnly,
        Underline::Double | Underline::WavyDouble => UnderlineStyle::Double,
        Underline::Dotted | Underline::DottedHeavy => UnderlineStyle::Dotted,
        Underline::Thick => UnderlineStyle::Thick,
        Underline::Dash | Underline::DashedHeavy | Underline::DashLongHeavy => {
            UnderlineStyle::Dashed
        },
        Underline::DotDash | Underline::DashDotHeavy => UnderlineStyle::DashDot,
        Underline::DotDotDash | Underline::DashDotDotHeavy => UnderlineStyle::DashDotDot,
        Underline::Wave | Underline::WavyHeavy => UnderlineStyle::Wavy,
    }
}

const fn highlight(color: Highlight) -> HighlightColor {
    match color {
        Highlight::None => HighlightColor::None,
        Highlight::Black => HighlightColor::Black,
        Highlight::Blue => HighlightColor::Blue,
        Highlight::Cyan => HighlightColor::Cyan,
        Highlight::Green => HighlightColor::Green,
        Highlight::Magenta => HighlightColor::Magenta,
        Highlight::Red => HighlightColor::Red,
        Highlight::Yellow => HighlightColor::Yellow,
        Highlight::White => HighlightColor::White,
        Highlight::DarkBlue => HighlightColor::DarkBlue,
        Highlight::DarkCyan => HighlightColor::DarkCyan,
        Highlight::DarkGreen => HighlightColor::DarkGreen,
        Highlight::DarkMagenta => HighlightColor::DarkMagenta,
        Highlight::DarkRed => HighlightColor::DarkRed,
        Highlight::DarkYellow => HighlightColor::DarkYellow,
        Highlight::DarkGray => HighlightColor::DarkGray,
        Highlight::LightGray => HighlightColor::LightGray,
    }
}

const fn border_type(style: BorderStyle) -> (BorderType, DocBorderStyle) {
    match style {
        BorderStyle::None => (BorderType::None, DocBorderStyle::None),
        BorderStyle::Single | BorderStyle::Hairline => (BorderType::Single, DocBorderStyle::Single),
        BorderStyle::Thick => (BorderType::Thick, DocBorderStyle::Thick),
        BorderStyle::Double => (BorderType::Double, DocBorderStyle::Double),
        BorderStyle::Dotted => (BorderType::Dotted, DocBorderStyle::Dotted),
        BorderStyle::Dashed => (BorderType::Dashed, DocBorderStyle::Dashed),
        BorderStyle::DotDash => (BorderType::DotDash, DocBorderStyle::DotDash),
        BorderStyle::DotDotDash => (BorderType::DotDotDash, DocBorderStyle::DotDotDash),
        BorderStyle::Triple => (BorderType::Triple, DocBorderStyle::Triple),
        BorderStyle::ThinThickSmall => (
            BorderType::ThinThickSmall,
            DocBorderStyle::ThinThickSmallGap,
        ),
        BorderStyle::ThickThinSmall => (
            BorderType::ThickThinSmall,
            DocBorderStyle::ThickThinSmallGap,
        ),
        BorderStyle::ThinThickThinSmall => (
            BorderType::ThinThickThinSmall,
            DocBorderStyle::ThinThickThinSmallGap,
        ),
        BorderStyle::ThinThickMedium => (
            BorderType::ThinThickMedium,
            DocBorderStyle::ThinThickMediumGap,
        ),
        BorderStyle::ThickThinMedium => (
            BorderType::ThickThinMedium,
            DocBorderStyle::ThickThinMediumGap,
        ),
        BorderStyle::ThinThickThinMedium => (
            BorderType::ThinThickThinMedium,
            DocBorderStyle::ThinThickThinMediumGap,
        ),
        BorderStyle::ThinThickLarge => (
            BorderType::ThinThickLarge,
            DocBorderStyle::ThinThickLargeGap,
        ),
        BorderStyle::ThickThinLarge => (
            BorderType::ThickThinLarge,
            DocBorderStyle::ThickThinLargeGap,
        ),
        BorderStyle::ThinThickThinLarge => (
            BorderType::ThinThickThinLarge,
            DocBorderStyle::ThinThickThinLargeGap,
        ),
        BorderStyle::Wave => (BorderType::Wave, DocBorderStyle::Wave),
        BorderStyle::DoubleWave => (BorderType::DoubleWave, DocBorderStyle::DoubleWave),
        BorderStyle::DashSmallGap => (BorderType::DashSmall, DocBorderStyle::DashSmallGap),
        BorderStyle::DashDotStroked => (BorderType::DashDotStroked, DocBorderStyle::DashDotStroked),
        BorderStyle::ThreeDEmboss => (BorderType::Emboss, DocBorderStyle::ThreeDEmboss),
        BorderStyle::ThreeDEngrave => (BorderType::Engrave, DocBorderStyle::ThreeDEngrave),
        BorderStyle::Outset => (BorderType::Outset, DocBorderStyle::Outset),
        BorderStyle::Inset => (BorderType::Inset, DocBorderStyle::Inset),
    }
}

fn tap_border(border: Border) -> TapBorder {
    TapBorder {
        width: border.width,
        color: border.color.map(|color| (color.r, color.g, color.b)),
        border_type: border_type(border.style).0,
        spacing: border.space,
        shadow: border.shadow,
        frame: false,
    }
}

fn paragraph_border(border: Border) -> DocBorder {
    DocBorder {
        style: border_type(border.style).1,
        width: border.width,
        color: border.color.map(|color| (color.r, color.g, color.b)),
        spacing: border.space,
        shadow: border.shadow,
        frame: false,
    }
}

fn cell_shading(shading: Shading) -> CellShading {
    CellShading {
        foreground_color: shading.color.map(|color| (color.r, color.g, color.b)),
        background_color: shading.fill.map(|color| (color.r, color.g, color.b)),
        pattern: pattern(shading.pattern.0),
    }
}

/// The DOC shading pattern of an `ipat` code.
fn pattern(code: u8) -> DocPattern {
    const ORDER: [DocPattern; 26] = [
        DocPattern::Auto,
        DocPattern::Solid,
        DocPattern::Percent5,
        DocPattern::Percent10,
        DocPattern::Percent20,
        DocPattern::Percent25,
        DocPattern::Percent30,
        DocPattern::Percent40,
        DocPattern::Percent50,
        DocPattern::Percent60,
        DocPattern::Percent70,
        DocPattern::Percent75,
        DocPattern::Percent80,
        DocPattern::Percent90,
        DocPattern::DarkHorizontal,
        DocPattern::DarkVertical,
        DocPattern::DarkReverseDiagonal,
        DocPattern::DarkDiagonal,
        DocPattern::DarkCross,
        DocPattern::DarkDiagonalCross,
        DocPattern::Horizontal,
        DocPattern::Vertical,
        DocPattern::ReverseDiagonal,
        DocPattern::Diagonal,
        DocPattern::Cross,
        DocPattern::DiagonalCross,
    ];
    ORDER
        .get(usize::from(code))
        .copied()
        .unwrap_or(DocPattern::Auto)
}
