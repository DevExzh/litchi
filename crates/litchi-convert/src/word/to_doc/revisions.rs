//! Which changes the binary Word writer can preserve as native revisions.

use super::{Category, Location, Paragraph, ParagraphItem, Reason, Recorder, Result, Writer};
use crate::word::model::{Block, Document, Inline, Revision, RevisionKind};
use litchi_doc::{CharacterFormatting, DateTime, TextRevision};
use std::collections::HashSet;

/// Resolve unsupported changes before computing positions, collecting references
/// or taking the text snapshot used to verify the finished DOC.
pub(in crate::word) fn prepare(doc: &mut Document, rec: &mut Recorder<'_>) -> Result<()> {
    let mut changes = Changes::default();
    changes.blocks(&mut doc.body, Story::Body);
    for section in &mut doc.sections {
        for set in [&mut section.headers, &mut section.footers] {
            for blocks in [&mut set.default, &mut set.first, &mut set.even]
                .into_iter()
                .flatten()
            {
                changes.blocks(blocks, Story::Other);
            }
        }
    }
    for note in doc.footnotes.iter_mut().chain(&mut doc.endnotes) {
        changes.blocks(&mut note.blocks, Story::Other);
    }
    for comment in &mut doc.comments {
        changes.blocks(&mut comment.blocks, Story::Other);
    }
    if changes.accepted != 0 {
        rec.degraded(
            Category::TrackedChanges,
            Location::Document,
            Reason::FormattingProperty {
                name: "unsupported tracked insertions kept and deletions omitted",
                count: changes.accepted,
            },
        )?;
    }
    Ok(())
}

// The binary author table includes the main story and its direct table cells.
#[derive(Clone, Copy, PartialEq)]
enum Story {
    Body,
    Cell,
    Other,
}

#[derive(Default)]
struct Changes {
    authors: HashSet<String>,
    accepted: u32,
    retained: usize,
}

impl Changes {
    fn blocks(&mut self, blocks: &mut Vec<Block>, story: Story) {
        if story == Story::Other {
            // Join adjacent paragraphs in stories without native text revisions.
            blocks.dedup_by(|next, previous| {
                let (Block::Paragraph(next), Block::Paragraph(previous)) = (next, previous) else {
                    return false;
                };
                if !previous
                    .mark
                    .revision
                    .as_ref()
                    .is_some_and(|r| r.kind == RevisionKind::Deleted)
                {
                    return false;
                }
                self.accepted = self.accepted.saturating_add(1);
                previous.inlines.append(&mut next.inlines);
                previous.props = std::mem::take(&mut next.props);
                previous.mark = std::mem::take(&mut next.mark);
                true
            });
        }
        let mut blocks = blocks.iter_mut().peekable();
        while let Some(block) = blocks.next() {
            match block {
                Block::Table(table) => {
                    for cell in table.rows.iter_mut().flat_map(|row| &mut row.cells) {
                        self.blocks(
                            &mut cell.blocks,
                            if story == Story::Body {
                                Story::Cell
                            } else {
                                Story::Other
                            },
                        );
                    }
                },
                // Only a break between paragraphs is an ordinary paragraph mark.
                // The final mark in a cell is its structural terminator.
                Block::Paragraph(p)
                    if story == Story::Cell
                        && matches!(blocks.peek(), Some(Block::Paragraph(_))) =>
                {
                    self.paragraph(p, Story::Body)
                },
                Block::Paragraph(p) => self.paragraph(p, story),
            }
        }
    }

    fn paragraph(&mut self, p: &mut Paragraph, story: Story) {
        if !p.revision_ranges().any(|range| range.owner.is_some()) {
            return;
        }
        // A single change can contain many separately serialized but
        // identically formatted runs. Reunite them before consuming slots.
        let remaining = litchi_doc::tracked_revision::MAX_REVISIONS - self.retained;
        if remaining != 0 && p.inlines.len() >= remaining && story != Story::Other {
            crate::word::from_doc::merge_text(&mut p.inlines);
        }
        // Only ordinary body runs go through the writer's revision encoder.
        // In particular, note and comment references own their own end mark.
        p.inlines.retain_mut(|item| {
            let native = story != Story::Other
                && matches!(
                    item,
                    Inline::Text { .. }
                        | Inline::Tab(_)
                        | Inline::Break { .. }
                        | Inline::NoBreakHyphen(_)
                        | Inline::SoftHyphen(_)
                        | Inline::Symbol { .. }
                );
            let Some(props) = item.run_properties_mut() else {
                return true;
            };
            let Some(change) = &props.revision else {
                return true;
            };
            if native && self.reserve(change) {
                return true;
            }
            self.accepted = self.accepted.saturating_add(1);
            let keep = change.kind == RevisionKind::Inserted;
            props.revision = None;
            keep
        });
        if let Some(mark) = &p.mark.revision
            && (story != Story::Body || p.inlines.iter().any(is_reference) || !self.reserve(mark))
        {
            self.accepted = self.accepted.saturating_add(1);
            p.mark.revision = None;
        }
    }

    fn reserve(&mut self, change: &Revision) -> bool {
        // Count each emitted run and paragraph mark before the reader
        // merges adjacent changes. Unsupported items consume no slots.
        if self.retained == litchi_doc::tracked_revision::MAX_REVISIONS {
            return false;
        }
        if !self.authors.contains(&change.author) {
            if self.authors.len() >= i16::MAX as usize
                || change.author.encode_utf16().count() > u16::MAX as usize
            {
                return false;
            }
            self.authors.insert(change.author.clone());
        }
        self.retained += 1;
        true
    }
}

fn is_reference(item: &Inline) -> bool {
    matches!(
        item,
        Inline::NoteReference { .. } | Inline::CommentReference { .. }
    )
}

impl Writer<'_, '_, '_> {
    pub(super) fn track(
        &mut self,
        fmt: &mut CharacterFormatting,
        revision: Revision,
        location: Location,
    ) -> Result<()> {
        let mut mark = TextRevision::new(revision.author);
        mark.timestamp = revision
            .date
            .and_then(|d| DateTime::from_minute(d.year, d.month, d.day, d.hour, d.minute));
        if revision.date.is_some() && mark.timestamp.is_none() {
            self.loss_once(Category::TrackedChanges, location, Reason::NotRepresentable)?;
        }
        match revision.kind {
            RevisionKind::Inserted => fmt.insertion_revision = Some(mark),
            RevisionKind::Deleted => fmt.deletion_revision = Some(mark),
        }
        self.recorder.converted(Category::TrackedChanges, 1);
        Ok(())
    }

    /// The writer extends the last run over the paragraph mark, unless
    /// a citation supplies a separate mark. Give a changed boundary its own run.
    pub(super) fn finish_mark(
        &mut self,
        p: &Paragraph,
        items: &mut Vec<ParagraphItem>,
        location: Location,
    ) -> Result<()> {
        let last_changed = matches!(items.last(), Some(ParagraphItem::Text(_, f))
            if f.insertion_revision.is_some() || f.deletion_revision.is_some());
        if (p.mark.revision.is_none() && !last_changed)
            || items
                .iter()
                .any(|i| matches!(i, ParagraphItem::Reference(_)))
        {
            return Ok(());
        }
        let mut format = CharacterFormatting::default();
        if let Some(mark) = &p.mark.revision {
            self.track(&mut format, mark.clone(), location)?;
        }
        items.push(ParagraphItem::Text(String::new(), format));
        Ok(())
    }
}
