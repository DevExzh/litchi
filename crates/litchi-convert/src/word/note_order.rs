//! DOCX stores a note part independently of the references in the body.

use super::model::{Block, Document, Inline, Note, NoteKind, Notice, Place, StoryKind};
use super::{Category, Location, Reason, Recorder, Result, Story};

/// Other readers encounter notes in story order. Give DOCX the same order
/// on input and on verification, preserving the binding of every reference.
pub(super) fn order(
    document: &mut Document,
    notices: &[Notice],
    rec: &mut Recorder<'_>,
) -> Result<()> {
    if document.footnotes.is_empty() && document.endnotes.is_empty() {
        return Ok(());
    }
    let mut foot = Order::new(document.footnotes.len());
    let mut end = Order::new(document.endnotes.len());
    visit(&mut document.body, &mut foot, &mut end, None)?;
    // Only definitions reached from the main story survive conversion.
    let keep_footnotes = foot.next;
    let keep_endnotes = end.next;
    // Remove unsupported anchors before reordering the definitions. Otherwise
    // a header can bind to a different note after its original one is removed.
    for section in &mut document.sections {
        for set in [&mut section.headers, &mut section.footers] {
            for blocks in [&mut set.default, &mut set.first, &mut set.even]
                .into_iter()
                .flatten()
            {
                visit(blocks, &mut foot, &mut end, Some(rec))?;
            }
        }
    }
    // Text box references already have findings from the DOCX reader.
    // Count their definitions as used without retaining them a second time.
    for notice in notices {
        if let Place::Note { story, index } = notice.place {
            match story {
                StoryKind::Footnote => foot.reference(index),
                StoryKind::Endnote => end.reference(index),
                _ => continue,
            };
        }
    }
    foot.apply(
        &mut document.footnotes,
        keep_footnotes,
        Story::Footnote,
        rec,
    )?;
    end.apply(&mut document.endnotes, keep_endnotes, Story::Endnote, rec)
}

fn visit(
    blocks: &mut [Block],
    foot: &mut Order,
    end: &mut Order,
    mut dropped: Option<&mut Recorder<'_>>,
) -> Result<()> {
    for block in blocks {
        match block {
            Block::Paragraph(p) => {
                let mut removed = false;
                for inline in &mut p.inlines {
                    if let Inline::NoteReference { kind, index, .. } = inline {
                        let (story, destination) = match kind {
                            NoteKind::Footnote => (Story::Footnote, foot.reference(*index)),
                            NoteKind::Endnote => (Story::Endnote, end.reference(*index)),
                        };
                        if let Some(rec) = dropped.as_deref_mut() {
                            removed = true;
                            rec.dropped(
                                Category::FootnotesEndnotes,
                                Location::Note {
                                    story,
                                    index: *index,
                                },
                                Reason::NotRepresentable,
                            )?;
                        } else {
                            *index = destination;
                        }
                    }
                }
                if removed {
                    p.inlines
                        .retain(|item| !matches!(item, Inline::NoteReference { .. }));
                }
            },
            Block::Table(t) => {
                for row in &mut t.rows {
                    for cell in &mut row.cells {
                        visit(&mut cell.blocks, foot, end, dropped.as_deref_mut())?;
                    }
                }
            },
        }
    }
    Ok(())
}

struct Order {
    destination: Vec<usize>,
    next: usize,
}

impl Order {
    fn new(count: usize) -> Self {
        Self {
            destination: vec![usize::MAX; count],
            next: 0,
        }
    }

    fn reference(&mut self, index: usize) -> usize {
        if let Some(dest) = self.destination.get_mut(index) {
            if *dest == usize::MAX {
                *dest = self.next;
                self.next += 1;
            }
            *dest
        } else {
            index
        }
    }

    fn apply(
        mut self,
        notes: &mut Vec<Note>,
        count: usize,
        story: Story,
        rec: &mut Recorder<'_>,
    ) -> Result<()> {
        if self.next < notes.len() {
            for (index, dest) in self.destination.iter_mut().enumerate() {
                if *dest == usize::MAX {
                    rec.dropped(
                        Category::FootnotesEndnotes,
                        Location::Note { story, index },
                        Reason::NotRepresentable,
                    )?;
                    *dest = self.next;
                    self.next += 1;
                }
            }
        }
        // Swap each definition into its final position once. The unreferenced
        // definitions occupy the tail and do not participate in text checks.
        for index in 0..notes.len() {
            while self.destination[index] != index {
                let dest = self.destination[index];
                self.destination.swap(index, dest);
                notes.swap(index, dest);
            }
        }
        notes.truncate(count);
        Ok(())
    }
}

/// DOC emits the outer paragraphs before a cell's nested tables. If their
/// order changed, compare by the source note numbers the writer recorded.
/// Only use this on our own output, never on arbitrary input numbering.
pub(super) fn same_bodies(
    doc: &litchi_doc::Document,
    story: litchi_doc::body_text::Story,
    expected: &str,
    actual: &str,
) -> bool {
    let mut bodies: Vec<_> = expected.split('\u{2}').skip(1).map(Some).collect();
    let mut written = actual.split('\u{2}').skip(1);
    for (number, _) in doc.note_texts_for_conversion(story) {
        let Some(body) = usize::from(number)
            .checked_sub(1)
            .and_then(|index| bodies.get_mut(index))
            .and_then(Option::take)
        else {
            return false;
        };
        if written.next() != Some(body) {
            return false;
        }
    }
    written.next().is_none() && bodies.iter().all(Option::is_none)
}
