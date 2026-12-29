//! Per-story revision inventory from the existing logical formatting runs.
use super::codec::{MAX_REVISIONS, infer_moves, kind_order, merge_adjacent};
use super::{Revision, RevisionKind};
use crate::package::{Error, Result};
use crate::parts::{chp_bin_table::ChpBinTable, pap_bin_table::PapBinTable};

pub(crate) fn inventory(
    characters: Option<&ChpBinTable>,
    paragraphs: Option<&PapBinTable>,
    authors: &[String],
    document: &crate::Document,
    stories: &[crate::body_text::Story],
) -> Result<Vec<Revision>> {
    let mut all = Vec::new();
    for &story in stories {
        if let Some(range) = document.story_range(story)? {
            // Merge runs and infer moves only within this story.
            let mut items = in_range(
                characters,
                paragraphs,
                authors,
                document,
                range,
                MAX_REVISIONS - all.len(),
            )?;
            if all.is_empty() {
                all = items;
            } else {
                all.append(&mut items);
            }
        }
    }
    Ok(all)
}

fn in_range(
    characters: Option<&ChpBinTable>,
    paragraphs: Option<&PapBinTable>,
    authors: &[String],
    document: &crate::Document,
    range: crate::CpRange,
    remaining: usize,
) -> Result<Vec<Revision>> {
    let mut revisions = Vec::new();
    let mut add = |start: u32,
                   end: u32,
                   kind,
                   author: Option<u16>,
                   time: Option<u32>,
                   reason,
                   rsid|
     -> Result<()> {
        let start = start.max(range.start());
        let end = end.min(range.end());
        if start >= end {
            return Ok(());
        }
        if revisions.len() == remaining {
            return Err(Error::Corrupted(
                "DOC revision count exceeds the revision limit".into(),
            ));
        }
        let author_index = author.unwrap_or(0);
        revisions.push(Revision {
            kind,
            start_cp: start,
            end_cp: end,
            author_index,
            author: authors
                .get(usize::from(author_index))
                .cloned()
                .unwrap_or_default(),
            timestamp: time
                .map(crate::revision::decode_dttm)
                .transpose()?
                .flatten(),
            reason,
            revision_save_id: rsid,
            move_pair_id: None,
        });
        Ok(())
    };
    if let Some(table) = characters {
        for run in table.stored_runs_in_range(range.start(), range.end()) {
            let p = &run.properties;
            if p.is_revision_inserted == Some(true) {
                add(
                    run.start_cp,
                    run.end_cp,
                    RevisionKind::Insertion,
                    p.revision_author_index,
                    p.revision_timestamp,
                    p.revision_id,
                    p.insertion_revision_save_id,
                )?;
            }
            if p.is_revision_deleted == Some(true) {
                add(
                    run.start_cp,
                    run.end_cp,
                    RevisionKind::Deletion,
                    p.deletion_author_index,
                    p.deletion_timestamp,
                    p.deletion_revision_id,
                    p.deletion_revision_save_id,
                )?;
            }
            if p.has_formatting_revision == Some(true) {
                add(
                    run.start_cp,
                    run.end_cp,
                    RevisionKind::CharacterFormatting,
                    p.formatting_revision_author_index,
                    p.formatting_revision_timestamp,
                    None,
                    p.formatting_revision_save_id,
                )?;
            }
        }
    }
    if let Some(table) = paragraphs {
        for run in table.stored_runs() {
            let p = &run.properties;
            if p.has_formatting_revision == Some(true) {
                add(
                    run.start_cp,
                    run.end_cp,
                    RevisionKind::ParagraphFormatting,
                    p.formatting_revision_author_index,
                    p.formatting_revision_timestamp,
                    None,
                    p.revision_save_id,
                )?;
            }
            if p.has_table_formatting_revision == Some(true) {
                add(
                    run.start_cp,
                    run.end_cp,
                    RevisionKind::TableRowFormatting,
                    p.table_formatting_revision_author_index,
                    p.table_formatting_revision_timestamp,
                    None,
                    p.revision_save_id,
                )?;
            }
        }
    }
    revisions.sort_by_key(|r| (r.start_cp, r.end_cp, kind_order(r.kind)));
    merge_adjacent(&mut revisions);
    infer_moves(&mut revisions, &|a, b| {
        document.revision_text(a) == document.revision_text(b)
    });
    Ok(revisions)
}
