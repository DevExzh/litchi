//! Record row and cell changes at the structural owner's property set.
use super::change::{head, insert, property};
use super::{
    Commit, Docx, ElementPath, ElementStep, HashSet, Insertion, Kind, Metadata, Node, Props,
    Reader, Result, WorkEdit,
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

pub(in crate::format::docx) fn prepare<'a>(
    parent: &Node<'_>,
    props: &'a Props<'_>,
) -> Result<(ElementPath, Option<Insertion<'a>>)> {
    let request = Insertion::parse(props)?;
    let owner = if let Some(Insertion {
        metadata: Some(meta),
        props,
    }) = &request
    {
        use crate::format::docx::spec::{CELL_REGISTRY, ROW_PROPS, ROW_REGISTRY, index_of};
        let mut seen = 0_u64;
        for (key, _) in props.iter() {
            let entry = if parent.kind == Kind::Table {
                ROW_REGISTRY.lookup(key.as_str())
            } else {
                CELL_REGISTRY.lookup(key.as_str())
            };
            let Some((index, entry)) = entry else {
                continue;
            };
            let slot = if matches!(entry.spec.name, "height.exact" | "height.atLeast") {
                const { index_of(ROW_PROPS, "height") }
            } else {
                index
            };
            if seen & (1 << slot) != 0 {
                return Err(crate::Error::new(
                    crate::Code::InvalidValue,
                    "use only one value for each property on a tracked addition",
                )
                .with_property_wire(key.as_str()));
            }
            seen |= 1 << slot;
        }
        structural_path(parent).map_err(|e| meta.refusal(e))?
    } else {
        super::element::element_path(parent)?
    };
    Ok((owner, request))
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

// A selector can address thousands of cells in one table. The reader
// retains each fragment as a slice of the visible block. Reuse those
// offsets only after proving that the block is the exact source table.
fn ranges(
    docx: &Docx,
    doc: &super::Snapshot,
    nodes: &[Node<'_>],
) -> Result<Vec<(Range<usize>, bool)>> {
    use crate::format::docx::{nav, node::Value};
    use litchi_core::Position;
    let mut ranges = Vec::with_capacity(nodes.len());
    let mut table = None;
    for node in nodes {
        let path = structural_path(node)?;
        if nodes.len() > 1
            && let [ElementStep::Table(pos), ElementStep::Row(_), rest @ ..] = path.steps()
            && matches!(rest, [] | [ElementStep::Cell(_)])
        {
            let ordinal = Position::new(node.address.steps()[1].ordinal as usize);
            if !matches!(&table,Some((id,_)) if id==pos) {
                let raw = doc.element_range(&ElementPath::new([ElementStep::Table(*pos)]))?;
                let block = nav::load_body(docx)?
                    .nth(litchi_docx::BlockKind::Table, ordinal)
                    .ok_or_else(|| refusal("the selected table has no source block"))?;
                let bytes = block.xml_bytes();
                let same = bytes == &doc.xml_bytes()[raw.clone()]
                    && memchr::memmem::find(bytes, b"sdt").is_none()
                    && memchr::memmem::find(bytes, b"customXml").is_none();
                table = Some((*pos, same.then_some((block, raw.start))));
            }
            if let Some((_, Some((block, start)))) = &table {
                let child = match &node.value {
                    Value::Row(r) => r.xml_bytes(),
                    Value::Cell(c) => c.xml_bytes(),
                    _ => unreachable!(),
                };
                let bytes = block.xml_bytes();
                if let Some(offset) = child.as_ptr().addr().checked_sub(bytes.as_ptr().addr())
                    && offset.saturating_add(child.len()) <= bytes.len()
                {
                    let at = start + offset;
                    ranges.push((at..at + child.len(), node.kind == Kind::Row));
                    continue;
                }
            }
        }
        ranges.push((doc.element_range(&path)?, node.kind == Kind::Row));
    }
    ranges.sort_unstable_by_key(|(r, _)| r.start);
    Ok(ranges)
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
    let ranges = ranges(docx, doc, nodes)?;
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
