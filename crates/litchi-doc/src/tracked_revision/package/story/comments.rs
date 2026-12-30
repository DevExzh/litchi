//! Keep annotation references, range bookmarks, owners and dates in step
//! with the two stories. The order of bookmark starts need not be the order
//! of the references, or even the order of the bookmark ends.

use super::super::{
    FileInformationBlock, PLCFANDREF, PLCFATNBKF, PLCFATNBKL, Result, corrupted, put_fib_pair,
    u16_at, u32_at,
};
use super::{RevisionEditor, Splices, StorySlot, StoryText, read_units};
use crate::CpRange;
use crate::body_text::CommentUpdate;
use crate::parts::annotation_bookmarks::{self as bookmarks, Tag, TagId};
use crate::parts::comments::{CommentsTable, parse_owners};
use crate::tracked_revision::codec::pack_dttm;

const OWNERS: usize = 36;
const EXTRA: usize = 112;
const COMMENT: StorySlot = StorySlot::Comment;

fn xst(value: &str, out: &mut Vec<u8>) {
    out.extend_from_slice(&(value.encode_utf16().count() as u16).to_le_bytes());
    out.extend(value.encode_utf16().flat_map(u16::to_le_bytes));
}

fn write_descriptor(record: &mut [u8], patch: &CommentUpdate<'_>, owner: Option<u16>) {
    if let Some(initials) = patch.initials {
        let mut units = Vec::new();
        xst(initials, &mut units);
        record[..20].fill(0);
        record[..units.len()].copy_from_slice(&units);
    }
    if let Some(owner) = owner {
        record[20..22].copy_from_slice(&owner.to_le_bytes());
    }
}

enum Bookmark {
    Insert(CpRange),
    Remove(u32),
}

impl RevisionEditor {
    pub(crate) fn clear_annotations(&mut self) -> Result<()> {
        for index in [OWNERS, bookmarks::FIB_INDEX, PLCFATNBKF, PLCFATNBKL] {
            self.clear_comment_table(index)?;
        }
        if self.comment_dates()? {
            self.clear_comment_table(EXTRA)?;
        }
        Ok(())
    }

    pub(crate) fn comments(&self) -> Result<CommentsTable> {
        CommentsTable::parse(&FileInformationBlock::parse(&self.word)?, &self.table)
    }

    pub(crate) fn comment_dates(&self) -> Result<bool> {
        Ok(FileInformationBlock::parse(&self.word)?
            .get_table_pointer(EXTRA)
            .is_some())
    }

    fn clear_comment_table(&mut self, index: usize) -> Result<()> {
        self.cp_tables.retain(|t| t.index != index);
        put_fib_pair(&mut self.word, index, 0, 0)
    }

    /// Insert or remove one range. Only ibkl changes in existing FBKFs.
    fn bookmark(&mut self, work: &mut Splices, change: Bookmark) -> Result<u32> {
        let limits = crate::package::SourceLimits::default();
        let mut tags = bookmarks::parse(
            &FileInformationBlock::parse(&self.word)?,
            &self.table,
            &limits,
        )?
        .unwrap_or_default();
        let end = self.main_ccp.saturating_add(2);
        let starts = self.cp_table_mut(PLCFATNBKF, 4, end);
        let n = tags.len();
        if starts.cps.len() != n + 1 || starts.records.len() != n * 4 {
            return Err(corrupted("inconsistent annotation starts"));
        }
        let (i, tag, removed) = match change {
            Bookmark::Insert(range) => {
                let i = starts.cps[..n].partition_point(|&cp| cp < range.start());
                let used: std::collections::HashSet<_> =
                    tags.entries().iter().map(|t| t.id().raw()).collect();
                let id = (1..)
                    .find(|id| !used.contains(id))
                    .ok_or_else(|| corrupted("no annotation tag available"))?;
                tags.insert(i, Tag::new(TagId::new(id)))?;
                starts.cps.insert(i, range.start());
                (i, id, None)
            },
            Bookmark::Remove(tag) => {
                let i = tags
                    .entries()
                    .iter()
                    .position(|t| t.id().raw() == tag)
                    .ok_or_else(|| corrupted("missing annotation tag"))?;
                tags.remove(i)?;
                let j = u16_at(&starts.records, 4 * i)?;
                starts.cps.remove(i);
                starts.records.drain(4 * i..4 * i + 4);
                (i, tag, Some(j))
            },
        };
        if tags.is_empty() {
            for index in [bookmarks::FIB_INDEX, PLCFATNBKF, PLCFATNBKL] {
                self.clear_comment_table(index)?;
            }
            return Ok(tag);
        }
        let ends = self.cp_table_mut(PLCFATNBKL, 0, end);
        if ends.cps.len() != n + 1 {
            return Err(corrupted("inconsistent annotation ends"));
        }
        let j = match change {
            Bookmark::Insert(range) => {
                let j = ends.cps[..n].partition_point(|&cp| cp < range.end());
                ends.cps.insert(j, range.end());
                j as u16
            },
            Bookmark::Remove(_) => {
                let j = removed
                    .filter(|&j| usize::from(j) < n)
                    .ok_or_else(|| corrupted("invalid annotation end"))?;
                ends.cps.remove(usize::from(j));
                j
            },
        };
        let records = &mut self.cp_table_mut(PLCFATNBKF, 4, end).records;
        for record in records.chunks_exact_mut(4) {
            let old = u16_at(record, 0)?;
            if (removed.is_some() && old > j) || (removed.is_none() && old >= j) {
                let new = if removed.is_some() { old - 1 } else { old + 1 };
                record[..2].copy_from_slice(&new.to_le_bytes());
            }
        }
        if removed.is_none() {
            records.splice(4 * i..4 * i, u32::from(j).to_le_bytes());
        }
        work.blocks
            .push((bookmarks::FIB_INDEX, tags.to_bytes(&limits)?));
        Ok(tag)
    }

    /// A fresh replay with one section has no intervening positions to
    /// shift. Write all marks as one physical run, then interleave its
    /// pieces with the original text in a single pass over the CLX.
    pub(crate) fn restore_annotations(
        &mut self,
        work: &mut Splices,
        comments: &[(CpRange, CommentUpdate<'_>)],
        body: &StoryText,
        mut bounds: Vec<u32>,
    ) -> Result<()> {
        if self.document_mark().is_some()
            || self
                .cp_tables
                .iter()
                .any(|t| t.index != super::super::PLCFSED || t.cps.len() != 2)
            || self
                .table_slice(crate::parts::saved_selection::FIB_INDEX_WSS)?
                .is_some()
        {
            return Err(corrupted("comment marks need individual position updates"));
        }
        self.place_marks(work, comments)?;
        self.create_story(work, COMMENT, 0)?;
        let origin = self.main_ccp;
        self.splice_story(work, COMMENT, 0, (origin, origin), body)?;
        bounds.push(body.len()? + 3);
        Self::put_story_bounds(work, COMMENT, bounds);
        self.annotation_tables(work, comments, origin + body.len()? + 2)
    }

    fn place_marks(
        &mut self,
        work: &mut Splices,
        comments: &[(CpRange, CommentUpdate<'_>)],
    ) -> Result<()> {
        let count = comments.len() as u32;
        let original = read_units(&self.word, &self.pieces, 0, self.main_ccp)?;
        for (range, _) in comments {
            for cp in [range.start(), range.end()] {
                if original
                    .get(cp as usize)
                    .is_none_or(|c| (0xdc00..=0xdfff).contains(c))
                {
                    return Err(corrupted("invalid comment boundary"));
                }
            }
        }
        let mut marks = StoryText::default();
        for _ in comments {
            marks.annotation_mark();
        }
        self.splice_story(work, StorySlot::Main, 0, (0, 0), &marks)?;
        let mut pieces = std::mem::take(&mut self.pieces).into_iter();
        let mut marker = pieces
            .next()
            .ok_or_else(|| corrupted("missing comment marks"))?;
        let mut next = comments.iter().peekable();
        let mut left = count;
        for mut part in pieces {
            part.start -= left;
            while let Some((range, _)) = next.peek() {
                let at = range.end() + count - left;
                if at >= part.end - left {
                    break;
                }
                if part.start < at {
                    let mut before = part.clone();
                    before.end = at;
                    self.pieces.push(before);
                    part.fc += (at - part.start) * if part.unicode { 2 } else { 1 };
                }
                marker.start = at;
                marker.end = at + 1;
                self.pieces.push(marker.clone());
                marker.fc += 2;
                part.start = at + 1;
                left -= 1;
                next.next();
            }
            part.end -= left;
            self.pieces.push(part);
        }
        if left != 0 {
            return Err(corrupted("unplaced comment marks"));
        }
        crate::tracked_revision::codec::normalize_piece_cps(&self.pieces)
    }

    fn annotation_tables(
        &mut self,
        work: &mut Splices,
        comments: &[(CpRange, CommentUpdate<'_>)],
        terminal: u32,
    ) -> Result<()> {
        let mut owners = std::collections::HashMap::new();
        let mut names = Vec::new();
        let mut tags = Vec::new();
        let mut extra = Vec::new();
        let mut refs = Vec::new();
        let mut records = vec![0; 30 * comments.len()];
        let mut starts = Vec::new();
        let mut ends = Vec::new();
        let mut links = Vec::new();
        for (i, (range, patch)) in comments.iter().enumerate() {
            let author = patch.author.unwrap_or_default();
            let id = owners.len() as u16;
            let owner = owners.entry(author).or_insert_with(|| {
                xst(author, &mut names);
                id
            });
            let record = &mut records[i * 30..i * 30 + 30];
            write_descriptor(record, patch, Some(*owner));
            let at = range.end() + i as u32;
            refs.push(at);
            let tag = if range.is_empty() {
                u32::MAX
            } else {
                let id = tags.len() as u32 + 1;
                links.extend_from_slice(&(id - 1).to_le_bytes());
                tags.push(Tag::new(TagId::new(id)));
                starts.push(range.start() + i as u32);
                ends.push(at);
                id
            };
            record[26..].copy_from_slice(&tag.to_le_bytes());
            extra.extend_from_slice(&pack_dttm(patch.date)?.to_le_bytes());
            extra.extend_from_slice(&[0; 14]);
        }
        work.blocks.push((OWNERS, names));
        if comments.iter().any(|(_, p)| p.date.is_some()) {
            work.blocks.push((EXTRA, extra));
        }
        refs.push(terminal);
        self.cp_tables.push(super::CpTable {
            index: PLCFANDREF,
            cps: refs,
            records,
        });
        if !tags.is_empty() {
            let tags = bookmarks::Tags::try_new(tags)?;
            work.blocks.push((
                bookmarks::FIB_INDEX,
                tags.to_bytes(&crate::package::SourceLimits::default())?,
            ));
            starts.push(self.main_ccp + 2);
            ends.push(self.main_ccp + 2);
            self.cp_tables.push(super::CpTable {
                index: PLCFATNBKF,
                cps: starts,
                records: links,
            });
            self.cp_tables.push(super::CpTable {
                index: PLCFATNBKL,
                cps: ends,
                records: Vec::new(),
            });
        }
        Ok(())
    }

    pub(crate) fn add_annotation(
        &mut self,
        work: &mut Splices,
        range: CpRange,
        body: &StoryText,
    ) -> Result<usize> {
        for cp in [range.start(), range.end()] {
            let unit = read_units(&self.word, &self.pieces, cp, cp + 1)?;
            if unit.first().is_none_or(|c| (0xdc00..=0xdfff).contains(c)) {
                return Err(corrupted("comment boundary splits a UTF-16 character"));
            }
        }
        let mut mark = StoryText::default();
        mark.annotation_mark();
        let at = range.end();
        self.splice_story(work, StorySlot::Main, 0, (at, at), &mark)?;
        let mut record = [0; 30];
        let tag = if range.is_empty() {
            u32::MAX
        } else {
            self.bookmark(work, Bookmark::Insert(range))?
        };
        record[26..].copy_from_slice(&tag.to_le_bytes());
        self.insert_note_text(work, COMMENT, at, body, &record)
    }

    pub(crate) fn delete_annotation(
        &mut self,
        work: &mut Splices,
        index: usize,
        at: u32,
        tag: Option<u32>,
    ) -> Result<()> {
        if let Some(tag) = tag {
            self.bookmark(work, Bookmark::Remove(tag))?;
        }
        self.remove_note_text(work, COMMENT, index, at)
    }

    /// Do not let an appended name accidentally take over an unresolved
    /// owner reference in a source that Word repaired.
    pub(crate) fn annotation_owner(&self, work: &mut Splices, author: &str) -> Result<Option<u16>> {
        let bytes = self.table_slice(OWNERS)?.unwrap_or_default();
        let owners = parse_owners(bytes)?;
        if let Some(i) = owners.iter().position(|name| name == author) {
            return Ok(Some(i as u16));
        }
        let id = owners.len() as u16;
        if id >= 0x7fff
            || self
                .cp_tables
                .iter()
                .find(|t| t.index == PLCFANDREF)
                .is_some_and(|t| {
                    t.records
                        .chunks_exact(30)
                        .any(|r| u16::from_le_bytes([r[20], r[21]]) == id && id != 0)
                })
        {
            return Ok(None);
        }
        let mut bytes = bytes.to_vec();
        xst(author, &mut bytes);
        work.blocks.push((OWNERS, bytes));
        Ok(Some(id))
    }

    pub(crate) fn annotation_properties(
        &mut self,
        work: &mut Splices,
        index: usize,
        patch: &CommentUpdate<'_>,
        owner: Option<u16>,
        added: bool,
    ) -> Result<()> {
        let table = self.cp_table_mut(PLCFANDREF, 30, self.main_ccp);
        let n = table.records.len() / 30;
        let record = table
            .records
            .get_mut(index * 30..index * 30 + 30)
            .ok_or_else(|| corrupted("missing comment reference"))?;
        write_descriptor(record, patch, owner);
        if added || patch.date.is_some() {
            self.annotation_dates(work, index, n, if added { 1 } else { 0 }, patch.date)?;
        }
        Ok(())
    }

    pub(crate) fn annotation_removed(
        &mut self,
        work: &mut Splices,
        index: usize,
        remaining: usize,
    ) -> Result<()> {
        if remaining == 0 {
            self.clear_comment_table(OWNERS)?;
        }
        self.annotation_dates(work, index, remaining, -1, None)
    }

    fn annotation_dates(
        &mut self,
        work: &mut Splices,
        index: usize,
        n: usize,
        delta: i32,
        date: Option<crate::DateTime>,
    ) -> Result<()> {
        if !self.comment_dates()? {
            return Ok(());
        }
        let old = self.table_slice(EXTRA)?.unwrap_or_default();
        if old.is_empty() && date.is_none() {
            return Ok(());
        }
        if n == 0 {
            return self.clear_comment_table(EXTRA);
        }
        if !old.is_empty() && old.len() != n.saturating_add_signed(-(delta as isize)) * 18 {
            return Err(corrupted("annotation dates disagree with their references"));
        }
        let mut extra = old.to_vec();
        let at = index * 18;
        if extra.is_empty() {
            extra.resize(n * 18, 0);
        } else if delta > 0 {
            extra.splice(at..at, [0; 18]);
        } else if delta < 0 {
            // Replies of a removed parent move up a level. Recompute the
            // relative parent offsets from the surviving preorder.
            let depth = u32_at(&extra, at + 6)?;
            extra.drain(at..at + 18);
            let mut ancestors = Vec::new();
            let mut child = true;
            for (i, r) in extra.chunks_exact_mut(18).enumerate() {
                let mut d = u32_at(r, 6)?;
                if i >= index {
                    child &= d > depth;
                    d -= u32::from(child);
                    r[6..10].copy_from_slice(&d.to_le_bytes());
                }
                ancestors.truncate(d as usize);
                let parent = ancestors.last().copied().unwrap_or(i as i32);
                r[10..14].copy_from_slice(&(parent - i as i32).to_le_bytes());
                ancestors.push(i as i32);
            }
        }
        if date.is_some() {
            extra[at..at + 4].copy_from_slice(&pack_dttm(date)?.to_le_bytes());
        }
        work.blocks.push((EXTRA, extra));
        Ok(())
    }
}

impl StoryText {
    pub(crate) fn annotation_mark(&mut self) {
        let [a, b] = super::SPRM_C_F_SPEC.to_le_bytes();
        self.text("\u{5}", &[a, b, 1]);
    }
}
