//! Copy a media node with the command or interactive sequence that starts it.
//! A playback branch referring to shapes outside the copy is not separable.
use super::{Edits, Index, Issue, Limits, Plan, ROOT, Sequence, number, replace_timing};
use crate::{Result, animations::unsupported};
use std::collections::HashMap;

pub(in crate::opened::transaction::animation) fn playback(
    source: &str,
    dest: &mut Vec<u8>,
    shapes: &HashMap<u32, u32>,
    limits: Limits,
) -> Result<bool> {
    if !source.contains("cMediaNode") {
        return Ok(false);
    }
    let ix = Index::read(source.as_bytes()).map_err(Issue::error)?;
    if !ix
        .media
        .iter()
        .any(|&i| ix.shapes(i).any(|id| shapes.contains_key(&id)))
    {
        return Ok(false);
    }
    // A slide without timing needs no playback projection. Its OLE preview
    // can legitimately use an ID of zero.
    let destination = super::has_timing(dest)
        .then(|| Sequence::parse_slide_xml(dest, limits))
        .transpose()?;
    let raw = destination
        .as_ref()
        .and_then(Sequence::preserved_timing_xml)
        .unwrap_or_default()
        .trim_start();
    let base = if matches!(raw, "" | "<p:timing/>" | "<p:timing></p:timing>") {
        ROOT
    } else {
        raw
    };
    let target = Index::read(base.as_bytes()).map_err(Issue::error)?;
    let xml = merge(&ix, &target, shapes, limits.max_output_bytes).map_err(Issue::error)?;
    Index::read(&xml).map_err(Issue::error)?;
    if dest
        .len()
        .saturating_sub(raw.len())
        .saturating_add(xml.len())
        > limits.max_output_bytes
    {
        return Err(unsupported());
    }
    *dest = replace_timing(dest, raw, &xml)?;
    Ok(true)
}

fn merge(
    src: &Index<'_>,
    dst: &Index<'_>,
    shapes: &HashMap<u32, u32>,
    limit: usize,
) -> Plan<Vec<u8>> {
    let mut edits = Edits::new();
    let mut times = HashMap::new();
    let mut last = dst.max_id;
    let mut groups = Vec::new();
    let root = dst.child(dst.root, b"p:childTnLst")?;
    let id = |index: &Index<'_>, i| number(index.attr(i, b"id").ok_or(Issue::Structure)?);
    for i in src.children(src.child(src.root, b"p:childTnLst")?) {
        if !src.shapes(i).any(|s| shapes.contains_key(&s)) {
            continue;
        }
        if src.shapes(i).any(|s| !shapes.contains_key(&s)) {
            return Err(Issue::Structure);
        }
        if src.main != 0 && src.tag(src.main).parent == i && dst.main != 0 {
            times.insert(id(src, src.main)?, id(dst, dst.main)?);
            groups.push((
                src.child(src.main, b"p:childTnLst")?,
                dst.child(dst.main, b"p:childTnLst")?,
                true,
            ));
        } else {
            groups.push((i, root, false));
        }
    }
    for &(i, _, _) in &groups {
        for j in i..src.tag(i).next {
            if src.tag(j).name == b"p:cTn" {
                last = last.checked_add(1).ok_or(Issue::Structure)?;
                times.insert(id(src, j)?, last);
            }
        }
    }
    for (i, parent, body) in groups {
        let tag = src.tag(i);
        let span = if body { tag.body() } else { tag.range() };
        let mut cursor = span.start;
        let mut bytes = Vec::new();
        let mut changes = Edits::new();
        for j in i..tag.next {
            let (attr, map) = match src.tag(j).name {
                b"p:cTn" => ("id", &times),
                b"p:tn" => ("val", &times),
                b"p:spTgt" => ("spid", shapes),
                _ => continue,
            };
            let old = number(src.attr(j, attr.as_bytes()).ok_or(Issue::Structure)?)?;
            src.set_number(
                &mut changes,
                j,
                attr,
                *map.get(&old).ok_or(Issue::Structure)?,
            );
        }
        for (range, value) in changes {
            bytes.extend_from_slice(&src.xml[cursor..range.start]);
            bytes.extend(value);
            cursor = range.end;
        }
        bytes.extend_from_slice(&src.xml[cursor..span.end]);
        dst.append(
            &mut edits,
            parent,
            String::from_utf8(bytes).map_err(|_| Issue::Structure)?,
        )?;
    }
    dst.finish(edits, limit)
}
