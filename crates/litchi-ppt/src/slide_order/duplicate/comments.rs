//! A comment index belongs to its author across the entire presentation.
use super::{Resources, Result, Transaction, problem, resources, timing, wire};
use crate::{RecordType as T, comments::edit, slide_order::visit_raw_records_mut};
use std::collections::HashMap;

pub(super) fn reindex(tx: &Transaction, page: &mut [u8], resources: &mut Resources) -> Result<()> {
    let mut highest = HashMap::<Vec<u8>, i32>::new();
    let mut observe = |author: &str, index: i32| {
        let current = highest.entry(wire::utf16(author)).or_default();
        *current = (*current).max(index);
    };
    let reader = tx.working_presentation()?;
    let catalog = reader.comment_catalog()?;
    for author in catalog.authors().iter() {
        if let (Some(name), Some(seed)) = (&author.name, author.comment_index_seed) {
            observe(name, seed);
        }
    }
    for comment in catalog.comments() {
        observe(&comment.author, comment.index);
    }
    // Earlier copies in this native edit are still outside the live list.
    for bytes in tx.inserted_records.values() {
        let limits = tx.working.limits;
        let (root, _) = crate::Record::parse(bytes, 0, &limits)?;
        for comment in crate::comments::parse_slide_comments(&root, &limits)? {
            observe(&comment.author, comment.index);
        }
    }
    let data = resources::field(page, timing::PATH)?;
    visit_raw_records_mut(data, "slide comments", |_, _, ty, comment| {
        if ty != T::Comment2000 as u16 {
            return Ok(());
        }
        let name = if wire::record_type(comment)? == T::CString as u16
            && wire::record_instance(comment)? == 0
        {
            edit::author_key(wire::payload(comment)?)
        } else {
            &[]
        };
        let index = highest
            .get_mut(name)
            .ok_or_else(|| problem("repair the comment author in PowerPoint"))?;
        *index = index.checked_add(1).ok_or_else(|| {
            problem("the author's comment index is exhausted. Resolve the comments before copying")
        })?;
        visit_raw_records_mut(comment, "comment", |_, _, kind, atom| {
            if kind == T::Comment2000Atom as u16 {
                atom.get_mut(..4)
                    .ok_or_else(super::unsupported)?
                    .copy_from_slice(&index.to_le_bytes());
            }
            Ok(())
        })
    })?;
    let doc = resources
        .document
        .as_deref()
        .unwrap_or(tx.working.document.bytes());
    if let Some(updated) = edit::raise_seeds(doc, &|name| highest.get(name).copied())? {
        resources.document = Some(updated);
    }
    Ok(())
}
