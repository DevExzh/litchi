//! A comment index belongs to its author across the entire presentation.
use super::{Resources, Result, Transaction, problem, resources, timing, wire};
use crate::{RecordType as T, comments::edit, slide_order::visit_raw_records_mut};
use std::collections::HashMap;

pub(super) fn reindex(tx: &Transaction, page: &mut [u8], resources: &mut Resources) -> Result<()> {
    // Only the copied authors may have their seeds raised.
    let data = resources::field(page, timing::PATH)?;
    let mut highest = HashMap::<String, usize>::new();
    indexes(data, &mut |name, _| {
        highest.insert(name, 0);
        Ok(())
    })?;
    let mut observe = |author: &str, index: i32| {
        if let Some(current) = highest.get_mut(author) {
            *current = (*current).max(index as usize);
        }
    };
    tx.comment_indexes(&mut observe)?;
    // Earlier copies in this native edit are still outside the live list.
    for bytes in tx.inserted_records.values() {
        let limits = tx.working.limits;
        let (root, _) = crate::Record::parse(bytes, 0, &limits)?;
        for comment in crate::comments::parse_slide_comments(&root, &limits)? {
            observe(&comment.author, comment.index);
        }
    }
    indexes(data, &mut |name, field| {
        let index = highest
            .get_mut(&name)
            .ok_or_else(|| problem("repair the comment author in PowerPoint"))?;
        *index += 1;
        let next = i32::try_from(*index).map_err(|_| {
            problem("the author's comment index is exhausted. Resolve the comments before copying")
        })?;
        field.copy_from_slice(&next.to_le_bytes());
        Ok(())
    })?;
    let doc = resources
        .document
        .as_deref()
        .unwrap_or(tx.working.document.bytes());
    if let Some(updated) = edit::raise_seeds(doc, &|name| i32::try_from(*highest.get(name)?).ok())?
    {
        resources.document = Some(updated);
    }
    Ok(())
}

fn indexes(data: &mut [u8], visit: &mut dyn FnMut(String, &mut [u8]) -> Result<()>) -> Result<()> {
    visit_raw_records_mut(data, "slide comments", |_, _, ty, comment| {
        if ty != T::Comment2000 as u16 {
            return Ok(());
        }
        let mut name = if wire::record_type(comment)? == T::CString as u16
            && wire::record_instance(comment)? == 0
        {
            crate::odraw::utf16z_string(wire::payload(comment)?).unwrap_or_default()
        } else {
            String::new()
        };
        visit_raw_records_mut(comment, "comment", |_, _, kind, atom| {
            if kind == T::Comment2000Atom as u16 {
                visit(
                    std::mem::take(&mut name),
                    atom.get_mut(..4).ok_or_else(super::unsupported)?,
                )?;
            }
            Ok(())
        })
    })
}
