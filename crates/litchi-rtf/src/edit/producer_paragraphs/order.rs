//! Whole body blocks stay in source order until the requested edit. Cell
//! terminators identify complete grids, including all their nested rows.
use super::{Commit, Error, Package, Segments, Slot, labels, part, replay};
use crate::edit::{self, Edit, TableChange, TableFormat};
use litchi_core::Position;
use std::ops::Range;

/// A change among body paragraphs and top-level tables in reading order.
#[derive(Debug)]
#[non_exhaustive]
pub enum BodyChange<'a> {
    /// Move the block at this zero-based source position.
    Move(Position),
    /// Copy the block at this zero-based source position.
    Copy(Position),
    /// Exchange the destination and this source block.
    Swap(Position),
    /// Insert a new table with the given row alignment and indent.
    Table(TableChange<'a>, &'a TableFormat),
}

#[cold]
pub(super) fn boundary() -> Error {
    Error::unsupported_source(
        "cannot isolate this RTF body block, check the paragraph marks and table rows in Word",
    )
}

pub(super) fn body_segments(
    source: &Package,
) -> Result<(std::borrow::Cow<'_, [u8]>, Segments, Package), Error> {
    super::cut_source(source, super::Cut::Body)
}

impl Segments {
    fn row(&self, source: &Package, table: usize, row: usize) -> Result<usize, Error> {
        let at = source
            .model()
            .text_provenance()
            .cell((table, row, 0))
            .and_then(|cell| cell.terminator)
            .ok_or_else(boundary)?;
        let i = self.blocks.partition_point(|b| b.range.end <= at);
        self.blocks
            .get(i)
            .filter(|b| !b.paragraph && b.range.contains(&at))
            .map(|_| i)
            .ok_or_else(boundary)
    }

    // Removing the only intervening paragraph must not turn the outer
    // rows of two tables into one grid. A deleted or hidden mark between
    // the rows already separates them and needs no additional mark.
    pub(super) fn joins_tables(
        &self,
        source: &Package,
        bytes: &[u8],
        left: usize,
        right: usize,
    ) -> Result<bool, Error> {
        if source.tables().len() < 2 || self.blocks.get(left).is_none_or(|b| b.paragraph) {
            return Ok(false);
        }
        // A paragraph cut without structural marks can reuse the original
        // package. Only removing a paragraph between rows needs cell offsets.
        let normalized;
        let source = if source.source_bytes() == Some(bytes) {
            source
        } else {
            normalized = Package::from_bytes_with_options(bytes, source.options())?;
            &normalized
        };
        Ok(source.tables().windows(2).enumerate().any(|(i, pair)| {
            self.row(
                source,
                i,
                pair.first().map_or(0, |t| t.row_count().saturating_sub(1)),
            )
            .ok()
                == Some(left)
                && self.row(source, i + 1, 0).ok() == Some(right)
        }))
    }

    pub(super) fn before_table(&self, source: &Package, table: usize) -> Result<usize, Error> {
        self.blocks
            .get(self.row(source, table, 0)?)
            .map(|b| b.range.start)
            .ok_or_else(boundary)
    }
}

#[derive(Clone, Copy, PartialEq, Eq)]
enum Kind {
    Paragraph(usize),
    Table(usize),
    Insert,
    Fixed,
}

#[derive(Clone)]
struct Piece {
    kind: Kind,
    range: Range<usize>,
    separated: bool,
}

fn pieces(source: &Package, cut: &Segments) -> Result<Vec<Piece>, Error> {
    let mut pieces = Vec::new();
    let mut index = 0;
    let mut paragraph = 0;
    let mut table = 0;
    let mut next = if source.tables().is_empty() {
        None
    } else {
        Some(cut.row(source, 0, 0)?)
    };
    while let Some(first) = cut.blocks.get(index) {
        let mut range = first.range.clone();
        let mut separated = false;
        let kind = if first.paragraph {
            paragraph += 1;
            Kind::Paragraph(paragraph - 1)
        } else if next == Some(index) {
            let grid = source.tables().get(table).ok_or_else(boundary)?;
            if source.table_replay_position(table).map(|p| p.0) != Some(paragraph) {
                return Err(boundary());
            }
            let last = grid.row_count().checked_sub(1).ok_or_else(boundary)?;
            if index + last != cut.row(source, table, last)? {
                return Err(boundary());
            }
            index += last;
            // A hidden separator is consumed only after a table. Keep it
            // with its own grid when the next block changes.
            separated = source
                .model()
                .text_provenance()
                .table_starts
                .get(table)
                .ok_or_else(boundary)?
                .separator
                .is_some();
            index += usize::from(separated);
            range.end = cut
                .blocks
                .get(index)
                .filter(|b| !b.paragraph)
                .ok_or_else(boundary)?
                .range
                .end;
            table += 1;
            next = (table < source.tables().len())
                .then(|| cut.row(source, table, 0))
                .transpose()?;
            Kind::Table(table - 1)
        } else {
            Kind::Fixed
        };
        pieces.push(Piece {
            kind,
            range,
            separated,
        });
        index += 1;
    }
    if table != source.tables().len() {
        return Err(boundary());
    }
    Ok(pieces)
}

// Hidden separators and section boundaries have no user-facing slot.
#[inline(never)]
fn slot(items: &[Piece], n: Position, allow_end: bool) -> Result<usize, Error> {
    let mut count = 0;
    for (i, piece) in items.iter().enumerate() {
        if piece.kind != Kind::Fixed {
            if count == n.get() {
                return Ok(i);
            }
            count += 1;
        }
    }
    if allow_end && count == n.get() {
        Ok(items.len())
    } else {
        Err(boundary())
    }
}

/// Exact collection growth for a byte-for-byte block copy. The outer
/// segment scanner skips destinations, so count an object's own opaque
/// controls and preview pictures from the original parse.
#[derive(Default)]
pub(super) struct Copies {
    pub opaque: isize,
    pub markers: usize,
    pub objects: usize,
    pub pictures: usize,
}

impl Copies {
    fn paragraph(
        &mut self,
        source: &Package,
        bytes: &[u8],
        segment: &Range<usize>,
    ) -> Result<(), Error> {
        use crate::model::provenance::object::Location;
        if source.objects().is_empty() {
            return Ok(());
        }
        // The splice uses transport bytes. The parser's ranges use the
        // Latin-1 view, where each high byte occupies two UTF-8 bytes.
        let width = |s: &[u8]| s.len() + s.iter().filter(|b| !b.is_ascii()).count();
        let start = width(part(bytes, 0..segment.start)?);
        let end = start + width(part(bytes, segment.clone())?);
        for entry in &source.raw().text_provenance().objects {
            // Only body objects add entries to the native object and
            // picture collections. A story keeps its own destinations.
            if let Location::Body {
                index,
                opaque,
                markers,
            } = entry.location
                && start <= entry.range.start
                && entry.range.end <= end
            {
                let object = source.objects().get(index).ok_or_else(boundary)?;
                self.opaque += opaque as isize;
                self.markers += markers;
                self.objects += 1;
                self.pictures += object.result_picture_indices.len();
            }
        }
        Ok(())
    }
}

impl Edit {
    /// Splice a whole block at a zero-based position among paragraphs and
    /// tables. A move's destination counts the siblings after detaching it.
    ///
    /// # Errors
    /// Refuses invalid positions, incomplete blocks, protected documents
    /// and changes that do not preserve the other content and its formatting.
    pub fn commit_body_change(
        self,
        at: Position,
        change: &BodyChange<'_>,
    ) -> Result<Commit, Error> {
        if self.framed() {
            return self.edit_frame(&mut |edit| edit.commit_body_change(at, change));
        }
        self.ensure_lifecycle_room_for(1)?;
        let source = &self.source;
        if matches!(change, BodyChange::Move(from) | BodyChange::Swap(from) if *from == at)
            && at.get()
                < source.paragraph_count()
                    + source
                        .tables()
                        .iter()
                        .enumerate()
                        .filter(|(t, _)| source.table_body_offset(*t).is_some())
                        .count()
        {
            return Ok(Commit::new(source.clone(), self.source, 1, Vec::new()));
        }
        edit::ensure_changed_publication_allowed(source)?;
        let (bytes, mut cut, anchors) = body_segments(source)?;
        let mut items = pieces(&anchors, &cut)?;
        let start = items.first().ok_or_else(boundary)?.range.start;
        let end = items.last().ok_or_else(boundary)?.range.end;
        let mut inserted = Vec::new();
        let mut copied = Copies::default();
        let item = match change {
            BodyChange::Table(table, position) => {
                table.write_table(&self, &mut inserted, position.alignment, position.indent)?;
                Some(Piece {
                    kind: Kind::Insert,
                    range: 0..0,
                    separated: false,
                })
            },
            BodyChange::Move(from) | BodyChange::Copy(from) | BodyChange::Swap(from) => {
                let i = slot(&items, *from, false)?;
                match change {
                    BodyChange::Copy(_) => {
                        let item = items.get(i).ok_or_else(boundary)?.clone();
                        self.admit_replacement(item.range.len())?;
                        copied.opaque = cut
                            .unknown
                            .iter()
                            .filter(|p| item.range.contains(p))
                            .count() as isize;
                        if matches!(item.kind, Kind::Paragraph(_)) {
                            copied.paragraph(&anchors, &bytes, &item.range)?;
                        }
                        Some(item)
                    },
                    BodyChange::Swap(_) => {
                        let j = slot(&items, at, false)?;
                        items.swap(i, j);
                        None
                    },
                    _ => Some(items.remove(i)),
                }
            },
        };
        if let Some(item) = item {
            items.insert(slot(&items, at, true)?, item);
        }
        let mut paragraphs = Vec::with_capacity(source.paragraph_count() + 1);
        for p in &items {
            if let Kind::Paragraph(i) = p.kind {
                paragraphs.push(Slot::Source(i));
            }
        }
        let splice = |cut: &Segments, restore: bool| {
            let mut output = part(&bytes, 0..start)?.to_vec();
            let mut previous = Some(start);
            let mut row = false;
            for (i, p) in items.iter().enumerate() {
                let grid = matches!(p.kind, Kind::Table(_) | Kind::Insert);
                if grid && row && previous != Some(p.range.start) {
                    output.extend_from_slice(br"{\pard\v\par }");
                }
                if p.kind == Kind::Insert {
                    output.extend_from_slice(&inserted);
                    previous = None;
                } else {
                    if let Some(from) = previous
                        && from != p.range.start
                        && (!restore || p.kind == Kind::Fixed)
                    {
                        cut.inherit(&bytes, from, &p.range, false, &mut output)?;
                    }
                    if restore && Some(p.range.start) != previous && p.kind != Kind::Fixed {
                        output.extend_from_slice(br"\pard\plain ");
                        replay(&bytes, cut, p.range.start, &mut output)?;
                    } else if Some(p.range.start) != previous
                        && (output.ends_with(br"\par") || output.ends_with(br"\row"))
                        && (super::needs_delimiter(&bytes, p.range.start)
                            || bytes.get(p.range.start) == Some(&b' '))
                    {
                        output.push(b' ');
                    }
                    output.extend_from_slice(part(&bytes, p.range.clone())?);
                    if cut.unterminated_last && p.range.end == end && i + 1 < items.len() {
                        output.extend_from_slice(br"\par ");
                    }
                    previous = Some(p.range.end);
                }
                row = grid && !p.separated;
            }
            output.extend_from_slice(part(&bytes, end..bytes.len())?);
            let next = Package::from_owned_bytes_with_options(output, source.options())?;
            let next = labels::after_structure(source, next, &paragraphs)?;
            let mut i = 0;
            let mut paragraphs_seen = 0;
            for piece in &items {
                match piece.kind {
                    Kind::Paragraph(_) => paragraphs_seen += 1,
                    Kind::Fixed => {},
                    kind => {
                        let table = next.tables().get(i).ok_or_else(boundary)?;
                        let same = match kind {
                            Kind::Table(t) => source
                                .tables()
                                .get(t)
                                .is_some_and(|old| super::same_table(source, old, &next, table)),
                            _ => {
                                matches!(change, BodyChange::Table(seed, pos) if seed.matches_inserted(table, pos))
                            },
                        };
                        if !same
                            || next.table_replay_position(i).map(|at| at.0) != Some(paragraphs_seen)
                        {
                            return Err(boundary());
                        }
                        i += 1;
                    },
                }
            }
            if i != next.tables().len() {
                return Err(boundary());
            }
            super::verify_with_copies(source, &next, &paragraphs, None, &copied, true)?;
            edit::run_fields::verify_revisions(source, &next)?;
            Ok(next)
        };
        let next = match splice(&cut, false) {
            Err(first) if !cut.controls.is_empty() || !source.tables().is_empty() => {
                let reason = if matches!(first, Error::Rtf(crate::Error::MalformedDocument(_))) {
                    // Row definitions are not inherited paragraph formatting. Replaying
                    // them after the splice could start a second row or merge two grids.
                    let mut blocks = cut.blocks.iter().peekable();
                    cut.controls.retain(|(span, reset)| {
                        while blocks.next_if(|b| b.range.end <= span.start).is_some() {}
                        blocks.peek().is_some_and(|b| b.paragraph)
                            || matches!(
                                reset,
                                super::Reset::Character | super::Reset::CharacterProperty
                            )
                    });
                    boundary()
                } else {
                    first
                };
                splice(&cut, true).map_err(|_| reason)?
            },
            result => result?,
        };
        drop(bytes);
        Ok(Commit::new(self.source, next, 1, Vec::new()))
    }
}

// An end preceding its start disappears during parsing. The reader
// closes the remaining start at EOF, so a bookmark count alone cannot
// establish that the pair survived. Allow pre-existing unpaired starts.
pub(super) fn check_bookmarks(
    before: &crate::BookmarkTable<'_>,
    after: &crate::BookmarkTable<'_>,
) -> Result<(), Error> {
    fn unpaired<'a>(table: &'a crate::BookmarkTable<'_>) -> impl Iterator<Item = &'a str> {
        table
            .markers
            .iter()
            .zip(table.bookmarks())
            .filter_map(|(&(_, end), b)| (end == 0).then_some(b.name.as_ref()))
    }
    if after.markers.iter().all(|&(_, end)| end != 0) {
        return Ok(());
    }
    let mut existing = std::collections::HashMap::new();
    for name in unpaired(before) {
        *existing.entry(name).or_insert(0usize) += 1;
    }
    for name in unpaired(after) {
        let Some(n) = existing.get_mut(name).filter(|n| **n > 0) else {
            return Err(Error::SplitBookmark(name.to_owned()));
        };
        *n -= 1;
    }
    Ok(())
}

#[test]
fn splitting_paragraph_groups_reuses_unneeded_cell_anchors() {
    let source = Package::from_bytes(
        br"{\rtf1\ansi\pard {\b A\par B\par}\trowd\cellx2000\pard\intbl X\cell\row\pard C\par}",
    )
    .unwrap();
    let (bytes, cut, anchors) = super::cut_source(&source, super::Cut::Paragraph).unwrap();
    assert!(matches!(bytes, std::borrow::Cow::Owned(_)));
    assert_eq!(cut.ranges.len(), 3);
    assert!(std::ptr::eq(source.model(), anchors.model()));
}
