//! Record row and cell changes at the structural owner's property set.
use super::change::{head, insert};
use super::{
    Commit, Docx, ElementPath, ElementStep, HashSet, Insertion, Kind, Metadata, Node, Props,
    Reader, Result, WorkEdit,
    element::{refusal, structural_path},
    identifiers, main_part,
};
use crate::format::docx::review::Grid;
use litchi_core::xml::ReaderOrigin;
use litchi_docx::revision::{Revision, RevisionType as R};
use std::{collections::HashMap, ops::Range, sync::Arc};

struct Member<'a> {
    xml: &'a [u8],
    props: Range<usize>,
    offset: usize,
    grid: &'a Grid<'a>,
    ns: &'static str,
    row: bool,
}

impl<'a> Member<'a> {
    fn new(
        grid: &'a Grid<'a>,
        offset: usize,
        xml: &'a [u8],
        ns: &'static str,
        row: bool,
    ) -> Result<Self> {
        let props = grid.properties(offset, if row { "trPr" } else { "tcPr" })?;
        Ok(Self {
            grid,
            offset,
            xml,
            props,
            ns,
            row,
        })
    }

    fn mark(&self, add: bool, attributes: &str, id: i64) -> Result<(Range<usize>, Vec<u8>)> {
        let (props, marker, history) = if self.row {
            ("trPr", if add { "ins" } else { "del" }, "trPrChange")
        } else {
            (
                "tcPr",
                if add { "cellIns" } else { "cellDel" },
                "tcPrChange",
            )
        };
        let tag = format!(r#"<w:{marker} {attributes} w:id="{id}"/>"#);
        let xml = &self.xml[self.props.clone()];
        if xml.is_empty() {
            let mut at = head(self.xml)?;
            if self.row {
                at = at.max(self.grid.properties(self.offset, "tblPrEx")?.end);
            }
            let fresh = format!(r#"<w:{props} xmlns:w="{}">{tag}</w:{props}>"#, self.ns);
            return Ok((at..at, fresh.into_bytes()));
        }
        if xml.ends_with(b"/>") {
            let mut full = Vec::new();
            insert(xml, 0..0, tag.as_bytes(), &mut full)?;
            return Ok((self.props.clone(), full));
        }
        let change = self
            .grid
            .properties(self.offset + self.props.start, history)?;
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
        let grid = Grid::read(&projected)?;
        let range = grid.range(&projected, &parent.child(step))?;
        let container = grid.range(&projected, parent)?;
        let source = Grid::read(doc)?;
        let original = source.range(doc, parent)?;
        let mut edits = Vec::new();
        source.insert_slot(original.start, &grid, range.start, &mut edits)?;
        let at = original.start + (range.start - container.start);
        let xml = projected.xml_bytes();
        if doc.xml_bytes().get(original.start..at) != Some(&xml[container.start..range.start])
            || doc.xml_bytes().get(at..original.end) != Some(&xml[range.end..container.end])
        {
            return Err(refusal(
                "the insertion would restructure the table. Review the grid first",
            ));
        }
        let member = Member::new(
            &grid,
            range.start,
            &xml[range],
            doc.word_namespace(),
            matches!(step, ElementStep::Row(_)),
        )?;
        let (slot, tag) = member.mark(true, &writer.attributes, (writer.allocate)()?)?;
        let mut added = member.xml.to_vec();
        added.splice(slot, tag);
        edits.push((at..at, added));
        Ok(edits)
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
    let grid = Grid::read(doc)?;
    let mut ranges = Vec::with_capacity(nodes.len());
    for node in nodes {
        ranges.push((
            grid.range(doc, &structural_path(node)?)?,
            node.kind == Kind::Row,
        ));
    }
    litchi_core::private::sort_by_key(&mut ranges, |(r, _)| r.start);
    grid.check_cells(&ranges)?;
    if records
        .iter()
        .any(|r| matches!(r.revision_type(), R::RowDelete | R::CellDelete))
    {
        let targets = ranges.iter().map(|(r, _)| r.start).collect::<Vec<_>>();
        grid.check_deletions(records, &targets)?;
    }
    let mut cancel = HashMap::new();
    let mut added = HashSet::new();
    let mut edits = Vec::new();
    let mut shift = 0;
    for (range, row) in ranges {
        let member = Member::new(&grid, range.start, &xml[range.clone()], ns, row)?;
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
            super::deletion::check_cancellation(records, origin, &range, &meta.author)?;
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
    if !cancel.is_empty() {
        // Canceling the last cell can consume a row, and the last row
        // can consume the table. No new marker belongs to another author.
        let foreign = |records: &[Revision]| {
            records
                .iter()
                .filter(|r| !r.is_historical() && r.author() != Some(meta.author.as_str()))
                .count()
        };
        if foreign(&written) != foreign(records) {
            return Err(refusal(
                "review the other author's changes in the containing row or table before canceling this insertion",
            ));
        }
    }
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

/// Word represents a whole table insertion or deletion on its outer rows.
/// Nested tables travel with the cell that owns them.
pub(super) fn transfer(
    xml: &[u8],
    table: Range<usize>,
    ns: &'static str,
    add: bool,
    writer: &mut super::change::Writer<'_>,
) -> Result<Vec<(Range<usize>, Vec<u8>)>> {
    let grid = Grid::from_xml(xml)?;
    let mut edits = Vec::new();
    super::change::children(ns, &xml[table.clone()], &mut |name, row| {
        match name {
            b"tblPr" | b"tblGrid" => return Ok(()),
            b"tr" => {},
            _ => {
                return Err(refusal(
                    "unwrap the table rows or turn off Track Changes before moving the table",
                ));
            },
        }
        let at = table.start + row.start;
        let member = Member::new(&grid, at, &xml[at..table.start + row.end], ns, true)?;
        let (slot, tag) = member.mark(add, &writer.attributes, (writer.allocate)()?)?;
        edits.push((at + slot.start..at + slot.end, tag));
        Ok(())
    })?;
    if edits.is_empty() {
        return Err(refusal("choose a table with rows to track the transfer"));
    }
    Ok(edits)
}
