//! DOC note bodies and reference marks.

use super::{Category, Location, Reason, Result, Story, Writer, write_error};
use crate::word::model::{Block, Inline, NoteKind, Paragraph, RunProps, VerticalAlign};
use litchi_doc::writer::{
    CharacterFormatting, FootnoteEntry, ParagraphItem,
    footnotes::{MarkFormat, Reference},
};
use std::sync::Arc;

pub(super) fn comment_date(
    d: crate::word::model::CommentDate,
) -> Option<litchi_doc::ExtendedMetadata> {
    Some(litchi_doc::ExtendedMetadata {
        modified_at: Some(litchi_doc::DateTime::from_minute(
            d.year, d.month, d.day, d.hour, d.minute,
        )?),
        depth: 0,
        parent_index: None,
        is_ink: false,
    })
}

/// Each paragraph and character style pair has one base. Changing the
/// size, colour or position of a mark does not create a new base.
pub(super) type Formats = std::collections::HashMap<(Option<usize>, Option<usize>), Base>;

#[derive(Clone)]
pub(super) struct Base {
    format: Option<Arc<CharacterFormatting>>,
    reusable: bool,
    plain_paragraph: bool,
    paragraph_slot: Option<u16>,
}

impl Writer<'_, '_, '_> {
    fn mark_base(&mut self, paragraph: Option<usize>, style: Option<usize>) -> Base {
        let key = (paragraph, style);
        if let Some(base) = self.note_formats.get(&key) {
            return base.clone();
        }
        let run = self.cascade.run(
            paragraph,
            &RunProps {
                style,
                ..Default::default()
            },
        );
        let mut paragraph_slot = None;
        let plain_paragraph = key == (None, None) && {
            let mut props = self.cascade.paragraph(&Default::default());
            paragraph_slot = props
                .style
                .take()
                .and_then(|i| self.style_slots.get(i).copied().flatten());
            props == Default::default()
        };
        let base = Base {
            paragraph_slot,
            reusable: run.revision.is_none()
                && run.border.is_none()
                && run.complex_script != Some(true)
                && run.special_vanish != Some(true),
            format: (run != RunProps::default()).then(|| Arc::new(self.character_values(run))),
            plain_paragraph,
        };
        self.note_formats.insert(key, base.clone());
        base
    }

    pub(super) fn note_format(
        &mut self,
        style: Option<usize>,
        direct: &RunProps,
        location: Location,
    ) -> Result<MarkFormat> {
        // Only defer lossless properties. Count unsupported formatting on
        // every occurrence through the ordinary conversion path.
        if *direct
            == (RunProps {
                style: direct.style,
                size: direct.size,
                bold: direct.bold,
                italic: direct.italic,
                color: direct.color,
                vertical: direct.vertical,
                ..Default::default()
            })
            && let base = self.mark_base(style, direct.style)
            && base.reusable
        {
            return Ok(MarkFormat {
                base: base.format,
                size: direct.size,
                bold: direct.bold,
                italic: direct.italic,
                color: direct.color.map(|color| color.map(|c| (c.r, c.g, c.b))),
                vertical: direct.vertical.map(|vertical| match vertical {
                    VerticalAlign::Superscript => litchi_core::VerticalPosition::Superscript,
                    VerticalAlign::Subscript => litchi_core::VerticalPosition::Subscript,
                    VerticalAlign::Baseline => litchi_core::VerticalPosition::Normal,
                }),
            });
        }
        Ok(self.character_formatting(style, direct, location)?.into())
    }

    /// A single text run and a trailing reference can go straight to
    /// the paragraph writer. Other hosts need the full inline projection.
    pub(super) fn simple_note_host(&mut self, paragraph: &Paragraph, index: usize) -> Result<bool> {
        let [
            Inline::Text { text, props },
            Inline::NoteReference {
                kind,
                index: note,
                props: citation,
            },
        ] = paragraph.inlines.as_slice()
        else {
            return Ok(false);
        };
        let base = self.mark_base(None, None);
        if !base.plain_paragraph
            || paragraph.props != Default::default()
            || text.is_empty()
            || paragraph
                .revision_ranges()
                .any(|range| range.owner.is_some())
        {
            return Ok(false);
        }
        let at = Location::Paragraph {
            story: Story::Main,
            index,
        };
        let run = self.character_formatting(None, props, at)?;
        self.cp += super::utf16_len(text);
        let reference = self.note_format(None, citation, at)?;
        let end = self.note_format(None, &paragraph.mark, at)?;
        let citation = self.note(*kind, *note, at, reference, end)?;
        self.cp += 1;
        let para = litchi_doc::writer::ParagraphFormatting {
            style_index: base.paragraph_slot,
            ..Default::default()
        };
        match citation {
            Some(id) => self.builder.add_note_host(text, run, para, id),
            None => self.builder.add_paragraph_with_format(text, run, para),
        }
        .map_err(write_error)?;
        Ok(true)
    }

    pub(super) fn note(
        &mut self,
        kind: NoteKind,
        index: usize,
        location: Location,
        reference: MarkFormat,
        end: MarkFormat,
    ) -> Result<Option<Reference>> {
        let note = match kind {
            NoteKind::Footnote => self.model.footnotes.get(index),
            NoteKind::Endnote => self.model.endnotes.get(index),
        };
        let Some(note) = note else {
            self.missing_note(kind, index)?;
            return Ok(None);
        };
        let flattened;
        let single;
        let paragraphs: &[_] = if let [Block::Paragraph(p)] = note.blocks.as_slice() {
            single = [p];
            &single
        } else {
            flattened = self.cell_paragraphs(&note.blocks, location)?;
            &flattened
        };
        let mut mark = None;
        let mut runs = Vec::new();
        let mut ends = Vec::new();
        let mut pictures = Vec::new();
        let story = match kind {
            NoteKind::Footnote => Story::Footnote,
            NoteKind::Endnote => Story::Endnote,
        };
        for (paragraph_index, paragraph) in paragraphs.iter().enumerate() {
            if let Some(Inline::NoteMark { props, .. }) = paragraph
                .inlines
                .iter()
                .find(|item| matches!(item, Inline::NoteMark { .. }))
            {
                mark = Some(self.note_format(paragraph.props.style, props, location)?);
            }
            // The usual plain note has one body run after the number.
            // Emit that run directly, without building paragraph items first.
            if paragraphs.len() == 1
                && let base = self.mark_base(None, None)
                && base.plain_paragraph
                && base.paragraph_slot.unwrap_or_default() == 0
                && paragraph.props == Default::default()
                && let [Inline::NoteMark { .. }, Inline::Text { text, props }] =
                    paragraph.inlines.as_slice()
                && !text.is_empty()
                && !paragraph
                    .revision_ranges()
                    .any(|range| range.owner.is_some())
            {
                let at = Location::Paragraph {
                    story,
                    index: paragraph_index,
                };
                let format = self.character_formatting(None, props, at)?;
                runs.reserve_exact(1);
                runs.push((text.clone(), format));
                continue;
            }
            let (items, formatting) =
                self.paragraph_items(paragraph, story, paragraph_index, false)?;
            if runs.is_empty() {
                runs.reserve_exact(items.len());
            } else {
                runs.reserve(items.len());
            }
            for item in items {
                let floating = matches!(item, ParagraphItem::FloatingPicture(..));
                match item {
                    ParagraphItem::Text(text, format) => runs.push((text, format)),
                    ParagraphItem::Picture(image, mut format)
                    | ParagraphItem::FloatingPicture(image, _, mut format) => {
                        if floating {
                            self.lost
                                .note(Category::Images, "floating position of a note picture");
                        }
                        pictures.push((runs.len(), image));
                        format.special = Some(true);
                        runs.push(("\u{1}".into(), format));
                    },
                    ParagraphItem::Reference(_) => unreachable!("notes cannot contain references"),
                }
            }
            if ends.is_empty() {
                ends.reserve_exact(paragraphs.len());
            }
            ends.push((runs.len(), formatting));
        }
        let mark = mark.unwrap_or_default();
        let number = u16::try_from(index + 1).unwrap_or(u16::MAX);
        let entry = FootnoteEntry::new(0, String::new(), number).with_runs(runs);
        let citation = match kind {
            NoteKind::Footnote => self
                .builder
                .add_footnote_with_marks(entry, ends, reference, mark, end),
            NoteKind::Endnote => self
                .builder
                .add_endnote_with_marks(entry, ends, reference, mark, end),
        };
        for (run, picture) in pictures {
            self.builder
                .note_picture(citation, run, picture)
                .map_err(write_error)?;
        }
        self.cp += 1;
        self.recorder.converted(Category::FootnotesEndnotes, 1);
        Ok(Some(citation))
    }

    /// A skipped cell cannot donate its note references to another host.
    pub(super) fn skipped_notes(&mut self, blocks: &[Block]) -> Result<()> {
        for block in blocks {
            match block {
                Block::Table(table) => {
                    for cell in table.rows.iter().flat_map(|row| &row.cells) {
                        self.skipped_notes(&cell.blocks)?;
                    }
                },
                Block::Paragraph(p) => {
                    for inline in &p.inlines {
                        if let Inline::NoteReference { kind, index, .. } = inline {
                            self.missing_note(*kind, *index)?;
                        }
                    }
                },
            }
        }
        Ok(())
    }

    pub(super) fn missing_note(&mut self, kind: NoteKind, index: usize) -> Result<()> {
        let story = match kind {
            NoteKind::Footnote => Story::Footnote,
            NoteKind::Endnote => Story::Endnote,
        };
        self.recorder.dropped(
            Category::FootnotesEndnotes,
            Location::Note { story, index },
            Reason::NotRepresentable,
        )
    }
}

#[test]
fn alternating_notes_defer_mark_formatting_regardless_of_cycle_length() {
    use super::{Cascade, Document, Ledger, Recorder};
    let mut model = Document::default();
    model.defaults.run.fonts.ascii = Some("Arial".into());
    let options = crate::Options::new();
    let mut writer = Writer {
        model: &model,
        source: crate::FileFormat::Docx,
        recorder: &mut Recorder::new(&options),
        builder: litchi_doc::Builder::new(),
        style_slots: Vec::new(),
        cascade: Cascade::new(&model),
        note_formats: Default::default(),
        cp: 0,
        bookmark_starts: Vec::new(),
        pictures: Vec::new(),
        reported: Vec::new(),
        pending_equations: Vec::new(),
        text_box_paragraphs: 0,
        lost: Ledger::default(),
        comment_ranges: Default::default(),
    };
    let mut mark = |size, bold, color| {
        let props = RunProps {
            size: Some(size),
            bold,
            color: Some(color),
            ..Default::default()
        };
        writer
            .note_format(None, &props, Location::Document)
            .unwrap()
    };
    let base = mark(20, None, None).base.unwrap();
    for count in [1u16, 2, 16, 17, 64, 1000] {
        for i in 0..2000 {
            let size = 20 + i % count;
            let bold = Some(i % 2 == 0);
            let [red, green] = size.to_le_bytes();
            let format = mark(size, bold, Some(litchi_core::RGBColor::new(red, green, 0)));
            assert_eq!(format.color, Some(Some((red, green, 0))));
            assert!(Arc::ptr_eq(&base, format.base.as_ref().unwrap()));
            assert_eq!(format.size, Some(size));
            assert_eq!(format.bold, bold);
        }
    }
}
