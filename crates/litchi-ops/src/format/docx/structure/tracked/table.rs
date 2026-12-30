//! Record row and cell changes at the structural owner's property set.
use super::change::{head, insert, property};
use super::{
    Commit, Docx, ElementPath, ElementStep, HashSet, Kind, Metadata, Node, Reader, Result,
    WorkEdit,
    element::{refusal, structural_path},
    identifiers, main_part,
};
use litchi_core::xml::ReaderOrigin;
use litchi_docx::revision::{Revision, RevisionType as R};
use std::{collections::HashMap, ops::Range, sync::Arc};

struct Member<'a> {
    xml: &'a [u8],
    props: Range<usize>,
    ns: &'static str,
    row: bool,
}

impl<'a> Member<'a> {
    fn new(xml: &'a [u8], ns: &'static str, row: bool) -> Result<Self> {
        let props = property(ns, xml, if row { b"trPr" } else { b"tcPr" })?;
        Ok(Self {
            xml,
            props,
            ns,
            row,
        })
    }

    fn mark(&self, add: bool, attributes: &str, id: i64) -> Result<(Range<usize>, Vec<u8>)> {
        let (props, marker, history) = if self.row {
            ("trPr", if add { "ins" } else { "del" }, b"trPrChange")
        } else {
            (
                "tcPr",
                if add { "cellIns" } else { "cellDel" },
                b"tcPrChange",
            )
        };
        let tag = format!(r#"<w:{marker} {attributes} w:id="{id}"/>"#);
        let xml = &self.xml[self.props.clone()];
        if xml.is_empty() {
            let mut at = head(self.xml)?;
            if self.row {
                at = at.max(property(self.ns, self.xml, b"tblPrEx")?.end);
            }
            let fresh = format!(r#"<w:{props} xmlns:w="{}">{tag}</w:{props}>"#, self.ns);
            return Ok((at..at, fresh.into_bytes()));
        }
        if xml.ends_with(b"/>") {
            let mut full = Vec::new();
            insert(xml, 0..0, tag.as_bytes(), &mut full)?;
            return Ok((self.props.clone(), full));
        }
        let change = property(self.ns, xml, history)?;
        let at = self.props.start
            + if change.is_empty() {
                memchr::memrchr(b'<', xml)
                    .ok_or_else(|| refusal("the table properties are incomplete"))?
            } else {
                change.start
            };
        Ok((at..at, tag.into_bytes()))
    }
}

pub(in crate::format::docx) fn add(
    docx: &Docx,
    edit: WorkEdit,
    budget: usize,
    meta: Option<Metadata>,
    parent: &ElementPath,
    step: ElementStep,
) -> Result<Commit> {
    let Some(meta) = meta else {
        return edit.commit(docx);
    };
    meta.change(docx, edit, budget, 1, &mut |writer, doc, work| {
        let projected = match work {
            WorkEdit::Eager(e) => e.projected()?,
            WorkEdit::Source(e) => e.projected()?,
        };
        let range = projected.element_range(&parent.child(step))?;
        // A normal cell addition may also extend the grid and pad other
        // rows. Only the inserted cell belongs to this pending change.
        let container = projected.element_range(parent)?;
        let original = doc.element_range(parent)?;
        let at = original.start + (range.start - container.start);
        let xml = projected.xml_bytes();
        if doc.xml_bytes().get(original.start..at) != Some(&xml[container.start..range.start]) {
            return Err(refusal(
                "the insertion would restructure the table. Review the grid first",
            ));
        }
        let member = Member::new(
            &xml[range],
            doc.word_namespace(),
            matches!(step, ElementStep::Row(_)),
        )?;
        let (slot, tag) = member.mark(true, &writer.attributes, (writer.allocate)()?)?;
        let mut added = member.xml.to_vec();
        added.splice(slot, tag);
        Ok(vec![(at..at, added)])
    })
}

pub(super) fn remove(
    docx: &Docx,
    doc: &super::Snapshot,
    nodes: &[Node<'_>],
    meta: &Metadata,
    records: &[Revision],
    reader: &Reader,
    budget: usize,
) -> Result<Arc<Vec<u8>>> {
    let xml = doc.xml_bytes();
    let ns = doc.word_namespace();
    let origin = ReaderOrigin::of(xml);
    let offset = |r: &Revision| origin.offset(r.source_offset()? as u64);
    let mut ids = identifiers(records);
    let mut requested = meta.id.as_ref();
    let attributes = meta.attributes(doc);
    let mut ranges = Vec::with_capacity(nodes.len());
    for node in nodes {
        ranges.push((
            doc.element_range(&structural_path(node)?)?,
            node.kind == Kind::Row,
        ));
    }
    ranges.sort_unstable_by_key(|(r, _)| r.start);
    let mut cancel = HashMap::new();
    let mut added = HashSet::new();
    let mut edits = Vec::new();
    let mut shift = 0;
    for (range, row) in ranges {
        let member = Member::new(&xml[range.clone()], ns, row)?;
        let props = range.start + member.props.start..range.start + member.props.end;
        let first = records.partition_point(|r| offset(r).is_some_and(|at| at < props.start));
        let mut inserted = false;
        for record in &records[first..] {
            let Some(at) = offset(record).filter(|at| props.contains(at)) else {
                break;
            };
            if record.is_historical() {
                continue;
            }
            match record.revision_type() {
                R::RowInsert | R::CellInsert => {
                    if record.author() != Some(meta.author.as_str()) {
                        return Err(refusal(
                            "review the other author's table insertion before removing it",
                        ));
                    }
                    cancel.insert(at + shift, record.revision_type());
                    inserted = true;
                },
                R::RowDelete | R::CellDelete => {
                    return Err(refusal(
                        "this row or cell is already marked for deletion. Review it first",
                    ));
                },
                _ => {},
            }
        }
        if inserted {
            continue;
        }
        let id = ids(requested.take())?;
        let (slot, tag) = member.mark(false, &attributes, id)?;
        added.insert(id.to_string());
        shift += tag.len() - slot.len();
        edits.push((range.start + slot.start..range.start + slot.end, tag));
    }
    let mut after = main_part::splice(xml, edits, budget)?;
    if !cancel.is_empty() {
        after = docx.review_table(&after, &cancel, false, budget)?;
    }
    let written = reader.main_xml(&after)?;
    if !added.is_empty() {
        let selected = written
            .iter()
            .filter(|r| {
                added.contains(r.id()) && matches!(r.revision_type(), R::RowDelete | R::CellDelete)
            })
            .filter_map(|r| Some((offset(r)?, r.revision_type())))
            .collect::<HashMap<_, _>>();
        if selected.len() != added.len() {
            return Err(refusal(
                "the selected row and cell changes overlap. Review them separately",
            ));
        }
        // An acceptance must not strand a field delimiter or range endpoint.
        docx.review_table(&after, &selected, true, budget)?;
    }
    Ok(after)
}
