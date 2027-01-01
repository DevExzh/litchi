//! A transfer leaves a deletion in the original story and an insertion in
//! the receiving story. A paragraph exchange keeps both paragraph breaks.
use super::{
    ElementPath, ElementStep, Metadata, Reader, Result, Snapshot, change, element::refusal, mark,
};
use litchi_ooxml_common::mce::InScopeNamespaces;
use std::sync::Arc;

pub(in crate::format::docx::structure) enum Side<'a> {
    /// Whether an empty paragraph was added before and after the block.
    Add([bool; 2]),
    /// The paragraph mark stays when Word needs it between two tables.
    Remove {
        keep: bool,
    },
    Exchange(&'a [u8]),
}

pub(in crate::format::docx::structure) fn record(
    doc: &Snapshot,
    path: &ElementPath,
    side: Side<'_>,
    limits: &litchi_docx::SemanticLimits,
    budget: usize,
    ids: &mut dyn FnMut() -> Result<i64>,
) -> Result<Arc<Vec<u8>>> {
    let xml = doc.shared_xml()?;
    let ns = doc.word_namespace();
    let span = doc.element_range(path)?;
    let origin = litchi_core::xml::ReaderOrigin::of(&xml);
    let records = Reader::new(limits.revisions_value()).main_xml(&xml)?;
    if records.iter().any(|r| {
        r.source_offset()
            .and_then(|n| origin.offset(n as u64))
            .is_some_and(|i| span.contains(&i))
    }) {
        return Err(refusal(
            "accept or reject the changes in this block before moving it",
        ));
    }
    let meta = Metadata {
        key: String::new(),
        author: "OfficeCLI".into(),
        date: None,
        id: None,
    };
    meta.record(&xml, ns, limits, budget, &records, ids, &mut |writer| {
        if matches!(path.steps().last(), Some(ElementStep::Table(_))) {
            let mut rows = super::table::transfer(
                &xml,
                span.clone(),
                ns,
                matches!(side, Side::Add(_)),
                writer,
            )?;
            if let Side::Add([left, right]) = side {
                separators(&xml, &span, ns, left, right, writer, &mut rows)?;
            }
            if let Side::Exchange(incoming) = side {
                let added = super::table::transfer(incoming, 0..incoming.len(), ns, true, writer)?;
                let bytes = super::main_part::splice(incoming, added, budget)?;
                rows.push((span.start..span.start, Arc::unwrap_or_clone(bytes)));
            }
            return Ok(rows);
        }
        let mut edits = Vec::new();
        let [ElementStep::Paragraph(p)] = path.steps() else {
            return Err(refusal(
                "select direct story paragraphs or turn off Track Changes before moving this block",
            ));
        };
        let old = &xml[span.clone()];
        let label = doc.note_label(path)?;
        let mut runs = Vec::new();
        change::children(ns, old, &mut |name, run| {
            match name {
                b"pPr" => {},
                b"r" if Some(&run) == label.as_ref() => {},
                b"r" => runs.push(run),
                _ => return Err(complex()),
            }
            Ok(())
        })?;
        match side {
            Side::Add(_) => {
                let id = (writer.allocate)()?;
                mark::Cursor::new(doc, &[], &records).insert(
                    *p,
                    &writer.attributes,
                    mark::Break {
                        id,
                        author: &meta.author,
                        has_run: !runs.is_empty(),
                    },
                    writer.allocate,
                    &mut edits,
                )?;
            },
            Side::Remove { keep: false } if label.is_none() => {
                mark::delete(
                    doc,
                    &[(*p, false)],
                    &Default::default(),
                    &writer.attributes,
                    writer.allocate,
                    &mut edits,
                    &mut Vec::new(),
                )?;
            },
            _ => {},
        }
        let mut deleted = Vec::new();
        if !matches!(side, Side::Add(_)) {
            let mut prior = None;
            for run in &runs {
                if let Some(end) = prior {
                    deleted.extend_from_slice(&old[end..run.start]);
                }
                deleted.extend(writer.deleted_run(&old[run.clone()])?);
                prior = Some(run.end);
            }
        }
        let mut content = Vec::new();
        if let Side::Exchange(incoming) = side {
            let (props, added) = incoming_content(incoming, ns)?;
            let before = change::property(ns, old, b"pPr")?;
            let mut updated = Vec::new();
            change::insert(old, before.clone(), &props, &mut updated)?;
            let after = change::property(ns, &updated, b"pPr")?;
            let mut formatted = Vec::new();
            writer.format(
                span.start,
                old,
                &updated,
                (before.clone(), after),
                "pPr",
                &mut formatted,
            )?;
            let at = span.start + change::head(old)?;
            let range = if before.is_empty() {
                at..at
            } else {
                span.start + before.start..span.start + before.end
            };
            edits.push((
                range,
                formatted[change::property(ns, &formatted, b"pPr")?].to_vec(),
            ));
            if !added.is_empty() {
                writer.wrapper("ins", &added, &mut content)?;
            }
        }
        if let (Some(first), Some(last)) = (runs.first(), runs.last()) {
            let range = first.start..last.end;
            if matches!(side, Side::Add(_)) {
                writer.wrapper("ins", &old[range.clone()], &mut content)?;
            } else {
                writer.wrapper("del", &deleted, &mut content)?;
            }
            edits.push((span.start + range.start..span.start + range.end, content));
        } else if !content.is_empty() {
            let end = span.start
                + memchr::memrchr(b'<', old)
                    .filter(|i| *i > 0)
                    .ok_or_else(complex)?;
            edits.push((end..end, content));
        }
        if edits.is_empty() {
            return Err(refusal(
                "choose a paragraph with text to track the transfer",
            ));
        }
        Ok(edits)
    })
}

/// Rejecting an inserted table also removes the empty paragraphs that kept it
/// apart from its neighbours. The last paragraph of a cell has to stay.
fn separators(
    xml: &[u8],
    table: &std::ops::Range<usize>,
    ns: &str,
    left: bool,
    right: bool,
    writer: &mut change::Writer<'_>,
    edits: &mut Vec<(std::ops::Range<usize>, Vec<u8>)>,
) -> Result<()> {
    let empty = format!(r#"<w:p xmlns:w="{ns}"/>"#);
    let after = table.end + empty.len();
    let right = right
        && xml
            .get(after..)
            .is_some_and(|rest| !rest.trim_ascii_start().starts_with(b"</"));
    for (add, start) in [
        (left, table.start.checked_sub(empty.len())),
        (right, Some(table.end)),
    ] {
        let Some(start) = start.filter(|_| add) else {
            continue;
        };
        let range = start..start + empty.len();
        if xml.get(range.clone()) != Some(empty.as_bytes()) {
            return Err(complex());
        }
        let id = (writer.allocate)()?;
        let attributes = &writer.attributes;
        edits.push((
            range,
            format!(
                r#"<w:p xmlns:w="{ns}"><w:pPr><w:rPr><w:ins {attributes} w:id="{id}"/></w:rPr></w:pPr></w:p>"#
            )
            .into_bytes(),
        ));
    }
    Ok(())
}

fn complex() -> crate::Error {
    refusal("select a paragraph with direct text runs or turn off Track Changes before moving it")
}

// The original paragraph still owns its deletion. Lift only the incoming
// properties and runs out of their paragraph's namespace scope.
fn incoming_content(xml: &[u8], ns: &str) -> Result<(Vec<u8>, Vec<u8>)> {
    let scope = InScopeNamespaces::at_offset(xml, change::head(xml)?, &Default::default())
        .map_err(litchi_docx::Error::from)?;
    let mut props = Vec::new();
    let mut runs = Vec::new();
    change::children(ns, xml, &mut |name, range| {
        let bytes = scope
            .make_self_contained(&xml[range], &Default::default())
            .map_err(litchi_docx::Error::from)?;
        match name {
            b"pPr" if props.is_empty() => props = bytes.into_owned(),
            b"r" => runs.extend_from_slice(&bytes),
            _ => return Err(complex()),
        }
        Ok(())
    })?;
    Ok((props, runs))
}
