//! DOC note bodies and reference marks.

use super::{Category, Location, Reason, Result, Story, Writer};
use crate::word::model::{Inline, NoteKind, RunProps};
use litchi_doc::writer::{CharacterFormatting, FootnoteEntry};
use std::sync::Arc;

#[derive(Clone, Copy)]
pub(super) enum Mark {
    Reference,
    Number,
    Paragraph,
}

/// Bound the cache even when every note has a different format. Size
/// selects a slot, then the full style and direct properties must match.
#[derive(Default)]
pub(super) struct Formats([Option<Box<CachedMark>>; 32]);

struct CachedMark {
    style: Option<usize>,
    direct: RunProps,
    format: Arc<CharacterFormatting>,
}

impl Writer<'_, '_, '_> {
    pub(super) fn note_format(
        &mut self,
        role: Mark,
        style: Option<usize>,
        direct: &RunProps,
        location: Location,
    ) -> Result<Arc<CharacterFormatting>> {
        let cache = &self.note_formats[role as usize].0;
        let slot = usize::from(direct.size.unwrap_or(0)) % cache.len();
        if let Some(last) = &cache[slot]
            && last.style == style
            && last.direct == *direct
        {
            return Ok(Arc::clone(&last.format));
        }
        let props = self.cascade.run(style, direct);
        // Resolve potentially lossy properties on every occurrence so
        // the report still counts them individually.
        let reusable = props.revision.is_none()
            && props.border.is_none()
            && props.complex_script != Some(true)
            && props.special_vanish != Some(true);
        let mut format = self.resolved_character(props, location)?;
        if !matches!(role, Mark::Paragraph) {
            format.special = Some(true);
        }
        let format = Arc::new(format);
        if reusable {
            self.note_formats[role as usize].0[slot] = Some(Box::new(CachedMark {
                style,
                direct: direct.clone(),
                format: Arc::clone(&format),
            }));
        }
        Ok(format)
    }

    pub(super) fn note(
        &mut self,
        kind: NoteKind,
        index: usize,
        location: Location,
        at_end: bool,
        reference_cp: u32,
        (reference, end): (Arc<CharacterFormatting>, Arc<CharacterFormatting>),
    ) -> Result<()> {
        let note = match kind {
            NoteKind::Footnote => self.model.footnotes.get(index),
            NoteKind::Endnote => self.model.endnotes.get(index),
        };
        let Some(note) = note else {
            return Ok(());
        };
        let paragraphs = self.cell_paragraphs(&note.blocks, location)?;
        let mut mark = None;
        let mut runs = Vec::new();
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
                mark =
                    Some(self.note_format(Mark::Number, paragraph.props.style, props, location)?);
            }
            let (paragraph_runs, _) = self.story_runs(paragraph, story, paragraph_index)?;
            runs.extend(paragraph_runs);
        }
        let mark = mark.unwrap_or_default();
        let number = u16::try_from(index + 1).unwrap_or(u16::MAX);
        let entry = FootnoteEntry::new(reference_cp, String::new(), number).with_runs(runs);
        match kind {
            NoteKind::Footnote => self
                .builder
                .add_footnote_with_marks(entry, reference, mark, end),
            NoteKind::Endnote => self
                .builder
                .add_endnote_with_marks(entry, reference, mark, end),
        }
        self.cp += 1;
        self.recorder.converted(Category::FootnotesEndnotes, 1);
        if !at_end {
            self.loss_once(Category::FootnotesEndnotes, location, Reason::Approximated)?;
        }
        Ok(())
    }
}

#[test]
fn alternating_notes_reuse_a_format_without_mixing_direct_properties() {
    use super::{Cascade, Document, Ledger, Recorder};
    let model = Document::default();
    let options = crate::Options::new();
    let mut writer = Writer {
        model: &model,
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
        lost: Ledger::default(),
        comment_ranges: Default::default(),
    };
    let mut mark = |size, bold| {
        let props = RunProps {
            size: Some(size),
            bold,
            ..Default::default()
        };
        writer
            .note_format(Mark::Reference, None, &props, Location::Document)
            .unwrap()
    };
    let first = mark(22, None);
    let second = mark(28, None);
    assert_eq!(second.font_size, Some(28));
    assert!(Arc::ptr_eq(&first, &mark(22, None)));
    assert_eq!(mark(54, None).font_size, Some(54));
    assert_eq!(mark(22, Some(true)).bold, Some(true));
    assert_eq!(mark(22, None).bold, None);
}
