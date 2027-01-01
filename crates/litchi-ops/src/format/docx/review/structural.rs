//! Physical owners of structural revisions. The scan retains paragraph and
//! table boundaries and selected markers, without building a document DOM.

use super::{R, bad_xml, splice, unsupported, unsupported_kind, word};
use crate::{Error, Result};
use litchi_core::xml::ReaderOrigin;
use litchi_ooxml_common::{mce::InScopeNamespaces, private::in_scope_declarations};
use quick_xml::{events::Event, reader::NsReader};
use std::{
    collections::{HashMap, HashSet},
    ops::Range,
    sync::Arc,
};

mod bookmarks;
mod layout;
mod paragraphs;
pub(super) mod tables;
use paragraphs::{merge_paragraphs, surviving_paragraphs};

type Edits = Vec<(Range<usize>, Vec<u8>)>;

struct Element {
    start: usize,
    head: usize,
    tail: usize,
    end: usize,
    after: usize,
    kind: &'static str,
    parent: Option<usize>,
    parent_start: usize,
    ordinal: usize,
    name: Range<usize>,
    strict: bool,
    attributes: Vec<(Vec<u8>, String)>,
}
impl Element {
    fn range(&self) -> Range<usize> {
        self.start..self.end
    }
    fn empty(&self) -> bool {
        self.head == self.end
    }
    fn namespace(&self) -> &'static str {
        if self.strict {
            "http://purl.oclc.org/ooxml/wordprocessingml/main"
        } else {
            "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
        }
    }
}

struct Frame {
    start: usize,
    index: Option<usize>,
    children: usize,
}

struct Index<'a> {
    xml: &'a [u8],
    elements: Vec<Element>,
    positions: Vec<(usize, R)>,
}

fn kind(local: &[u8], fields: bool) -> Option<&'static str> {
    Some(match local {
        b"p" => "p",
        b"body" => "body",
        b"tbl" => "tbl",
        b"tblPr" => "tblPr",
        b"tblW" => "tblW",
        b"tblGrid" => "tblGrid",
        b"gridCol" => "gridCol",
        b"gridBefore" => "gridBefore",
        b"gridAfter" => "gridAfter",
        b"tr" => "tr",
        b"tc" => "tc",
        b"pPr" => "pPr",
        b"rPr" => "rPr",
        b"moveFrom" => "moveFrom",
        b"moveTo" => "moveTo",
        b"moveFromRangeStart" => "fromRange",
        b"moveToRangeStart" => "toRange",
        b"del" | b"cellDel" => "deletion",
        b"cellIns" => "cellIns",
        b"trPr" => "trPr",
        b"tcPr" => "tcPr",
        b"numPr" => "numPr",
        b"sectPr" => "sectPr",
        b"pPrChange" => "pPrChange",
        b"tcPrChange" => "tcPrChange",
        b"trPrChange" => "trPrChange",
        b"tblPrEx" => "tblPrEx",
        b"sdtContent" => "sdtContent",
        b"sdt" => "sdt",
        b"customXml" => "customXml",
        b"hMerge" => "hMerge",
        b"gridSpan" => "gridSpan",
        b"tcW" => "tcW",
        b"cnfStyle" => "cnfStyle",
        b"vMerge" => "vMerge",
        b"fldChar" => "fldChar",
        b"bookmarkStart" => "bookmarkStart",
        b"bookmarkEnd" => "bookmarkEnd",
        b"commentRangeStart" => "commentRangeStart",
        b"commentRangeEnd" => "commentRangeEnd",
        b"permStart" => "permStart",
        b"permEnd" => "permEnd",
        b"numId" => "numId",
        b"ilvl" => "ilvl",
        b"instrText" if fields => "instrText",
        b"t" if fields => "t",
        _ => return None,
    })
}

impl<'a> Index<'a> {
    fn read(xml: &'a [u8], selected: &HashMap<usize, R>, paragraphs_only: bool) -> Result<Self> {
        let mut reader = NsReader::from_reader(xml);
        let origin = ReaderOrigin::of(xml);
        let mut frames = Vec::<Frame>::new();
        let mut elements = Vec::<Element>::new();
        let mut positions = Vec::with_capacity(selected.len());
        let fields = selected.values().any(|r| *r == R::NumberingChange);
        loop {
            let at = origin
                .offset(reader.buffer_position())
                .ok_or_else(|| unsupported("invalid review offset"))?;
            let e = reader.read_event().map_err(bad_xml)?;
            let end = origin
                .offset(reader.buffer_position())
                .ok_or_else(|| unsupported("invalid review extent"))?;
            let empty = matches!(e, Event::Empty(_));
            match e {
                Event::Start(e) | Event::Empty(e) => {
                    let (ns, local) = reader.resolver().resolve_element(e.name());
                    let strict = matches!(&ns,quick_xml::name::ResolveResult::Bound(n) if n.as_ref()==b"http://purl.oclc.org/ooxml/wordprocessingml/main");
                    let is_word = word(ns);
                    let (parent_start, parent_id, ordinal) =
                        frames.last_mut().map_or((usize::MAX, None, 0), |p| {
                            let n = p.children;
                            p.children += 1;
                            (p.start, p.index, n)
                        });
                    let role = if !is_word {
                        None
                    } else if !paragraphs_only {
                        kind(local.as_ref(), fields)
                            .or_else(|| selected.contains_key(&at).then_some("marker"))
                    } else {
                        match local.as_ref() {
                            b"body" | b"p" | b"tbl" | b"tr" | b"tc" | b"tcPr" => {
                                kind(local.as_ref(), false)
                            },
                            b"pPr" if parent_id.is_some_and(|i| elements[i].kind == "p") => {
                                Some("pPr")
                            },
                            _ => paragraphs::role(local.as_ref()),
                        }
                    };
                    let index = if let Some(kind) = role {
                        let mut attributes = Vec::new();
                        if selected.contains_key(&at)
                            || matches!(
                                kind,
                                "tblW"
                                    | "gridCol"
                                    | "tcW"
                                    | "gridBefore"
                                    | "gridAfter"
                                    | "gridSpan"
                                    | "vMerge"
                                    | "fldChar"
                                    | "bookmarkStart"
                                    | "bookmarkEnd"
                                    | "commentRangeStart"
                                    | "commentRangeEnd"
                                    | "permStart"
                                    | "permEnd"
                                    | "numId"
                                    | "ilvl"
                            )
                        {
                            for attr in e.attributes().with_checks(false) {
                                let attr =
                                    attr.map_err(|e| litchi_docx::Error::Xml(e.to_string()))?;
                                let (ns, local) = reader.resolver().resolve_attribute(attr.key);
                                if word(ns)
                                    && matches!(
                                        local.as_ref(),
                                        b"id"
                                            | b"fldCharType"
                                            | b"original"
                                            | b"vMerge"
                                            | b"vMergeOrig"
                                            | b"w"
                                            | b"type"
                                            | b"val"
                                    )
                                {
                                    let value = attr
                                        .decoded_and_normalized_value(
                                            quick_xml::XmlVersion::Explicit1_0,
                                            reader.decoder(),
                                        )
                                        .map_err(bad_xml)?;
                                    attributes.push((local.as_ref().to_vec(), value.into_owned()));
                                }
                            }
                        }
                        let i = elements.len();
                        elements.push(Element {
                            start: at,
                            head: end,
                            tail: end,
                            end,
                            after: i + 1,
                            kind,
                            parent: parent_id,
                            parent_start,
                            ordinal,
                            name: at + 1..at + 1 + e.name().as_ref().len(),
                            strict,
                            attributes,
                        });
                        if let Some(&kind) = selected.get(&at) {
                            positions.push((i, kind));
                        }
                        Some(i)
                    } else {
                        None
                    };
                    if !empty {
                        frames.push(Frame {
                            start: at,
                            index,
                            children: 0,
                        });
                    }
                },
                Event::End(_) => {
                    let frame = frames
                        .pop()
                        .ok_or_else(|| unsupported("unbalanced document structure"))?;
                    if let Some(i) = frame.index {
                        let after = elements.len();
                        let n = &mut elements[i];
                        n.tail = at;
                        n.end = end;
                        n.after = after;
                    }
                },
                Event::Eof => break,
                _ => {},
            }
        }
        Ok(Self {
            xml,
            elements,
            positions,
        })
    }
    fn children(&self, i: usize) -> impl Iterator<Item = usize> + '_ {
        let mut next = i + 1;
        let end = self.elements[i].after;
        std::iter::from_fn(move || {
            while next < end {
                let at = next;
                next = self.elements[at].after;
                if self.elements[at].parent == Some(i) {
                    return Some(at);
                }
            }
            None
        })
    }
    fn child(&self, i: usize, name: &str) -> Option<usize> {
        self.children(i).find(|j| self.elements[*j].kind == name)
    }
    fn paragraph_content(&self, p: usize) -> Range<usize> {
        let node = &self.elements[p];
        let start = self
            .child(p, "pPr")
            .map_or(node.head, |i| self.elements[i].end);
        start..node.tail
    }
    fn parent(&self, i: usize, name: &str, r: R) -> Result<usize> {
        self.elements[i]
            .parent
            .filter(|p| self.elements[*p].kind == name)
            .ok_or_else(|| unsupported_kind(r, "the marker has no matching structural owner"))
    }
    fn attr(&self, i: usize, key: &[u8]) -> Option<&str> {
        self.elements[i]
            .attributes
            .iter()
            .find(|(name, _)| name == key)
            .map(|(_, v)| v.as_str())
    }
}

/// Deleted containers subsume their selected descendants. All other edits
/// must be disjoint and still refer to the immutable input.
fn combine(mut edits: Edits, mut drops: Vec<Range<usize>>) -> Result<Edits> {
    drops.sort_by_key(|r| (r.start, std::cmp::Reverse(r.end)));
    let mut disjoint = Vec::<Range<usize>>::new();
    for r in drops {
        if let Some(last) = disjoint.last()
            && r.start < last.end
        {
            if r.end <= last.end {
                continue;
            }
            return Err(unsupported("overlapping structural revision owners"));
        }
        disjoint.push(r);
    }
    edits.retain(|(r, _)| !contains(&disjoint, r));
    // Restoring an entire historical child (for example numPr) also
    // consumes selected annotations inside the current version of that child.
    let mut restored: Vec<_> = edits
        .iter()
        .filter(|(r, _)| !r.is_empty())
        .map(|(r, _)| r.clone())
        .collect();
    restored.sort_by_key(|r| r.start);
    edits.extend(
        disjoint
            .into_iter()
            .filter(|r| !contains(&restored, r))
            .map(|r| (r, Vec::new())),
    );
    edits.sort_by_key(|(r, _)| (r.start, r.end));
    Ok(edits)
}

fn contains(ranges: &[Range<usize>], r: &Range<usize>) -> bool {
    let i = ranges.partition_point(|d| d.start <= r.start);
    i > 0
        && (!r.is_empty() || r.start > ranges[i - 1].start)
        && r.start < ranges[i - 1].end
        && r.end <= ranges[i - 1].end
}

fn deleted_at(edits: &[(Range<usize>, Vec<u8>)], at: usize) -> bool {
    let n = edits.partition_point(|(r, _)| r.start <= at);
    n > 0 && edits[n - 1].1.is_empty() && at < edits[n - 1].0.end
}

pub(super) fn apply(
    docx: &super::Docx,
    xml: &Arc<Vec<u8>>,
    selected: &HashMap<usize, R>,
    formats: &HashSet<usize>,
    accept: bool,
    mut edits: Edits,
    trial: &mut super::bulk::Trial,
) -> Result<Arc<Vec<u8>>> {
    if selected.is_empty() {
        return Ok(Arc::clone(xml));
    }
    let index = Index::read(xml, selected, false)?;
    let mut drops = Vec::new();
    let mut merges = Vec::new();
    let mut historical_merges = HashMap::new();
    let mut removed_cells = HashSet::new();
    let mut removed_rows = HashSet::new();
    let mut inserted_rows = HashSet::new();
    if index.positions.len() != selected.len()
        && let Some((_, &revision)) = selected
            .iter()
            .filter(|(at, _)| {
                index
                    .positions
                    .binary_search_by_key(at, |(i, _)| &index.elements[*i].start)
                    .is_err()
            })
            .min_by_key(|(at, _)| *at)
    {
        return Err(unsupported_kind(revision, "the source marker is missing"));
    }
    // The scanner recorded the selected revisions in document order.
    for &(i, revision) in &index.positions {
        let node = &index.elements[i];
        match revision {
            R::ParagraphMarkInsert | R::ParagraphMarkDelete => {
                let mark = index.parent(i, "rPr", revision)?;
                let properties = index.parent(mark, "pPr", revision)?;
                let para = index.parent(properties, "p", revision)?;
                drops.push(node.range());
                if accept == (revision == R::ParagraphMarkDelete) {
                    merges.push((index.elements[para].start, revision, node.start));
                }
            },
            R::RowInsert | R::RowDelete => {
                let props = index.parent(i, "trPr", revision)?;
                let row = index.parent(props, "tr", revision)?;
                if accept == (revision == R::RowDelete) {
                    removed_rows.insert(row);
                } else {
                    if accept {
                        inserted_rows.insert(row);
                    }
                    drops.push(node.range());
                }
            },
            R::CellInsert | R::CellDelete => {
                let props = index.parent(i, "tcPr", revision)?;
                let cell = index.parent(props, "tc", revision)?;
                if accept == (revision == R::CellDelete) {
                    removed_cells.insert(cell);
                } else {
                    drops.push(node.range());
                }
            },
            R::CellMerge => {
                let props = index.parent(i, "tcPr", revision)?;
                let state = index.attr(i, if accept { b"vMerge" } else { b"vMergeOrig" });
                let token = match state {
                    Some("rest") => Some("restart"),
                    Some("cont") => Some("continue"),
                    None => None,
                    _ => return Err(unsupported_kind(revision, "unknown vertical merge value")),
                };
                let new = token.map(|v| {
                    format!(r#"<w:vMerge xmlns:w="{}" w:val="{v}"/>"#, node.namespace())
                        .into_bytes()
                });
                if !accept
                    && index
                        .child(props, "tcPrChange")
                        .is_some_and(|c| formats.contains(&index.elements[c].start))
                {
                    // Restore this state in the historical tcPr, whose formatting
                    // children will replace the current vMerge in the same edit.
                    historical_merges.insert(index.elements[props].start, new.unwrap_or_default());
                } else if let Some(old) = index.child(props, "vMerge") {
                    edits.push((index.elements[old].range(), new.unwrap_or_default()));
                } else if let Some(new) = new {
                    let at = index
                        .children(props)
                        .filter(|j| {
                            matches!(
                                index.elements[*j].kind,
                                "cnfStyle" | "tcW" | "gridSpan" | "hMerge"
                            )
                        })
                        .map(|j| index.elements[j].end)
                        .last()
                        .unwrap_or(index.elements[props].head);
                    edits.push((at..at, new));
                }
                drops.push(node.range());
            },
            R::NumberingInsert => {
                let props = index.parent(i, "numPr", revision)?;
                if !accept {
                    let para = index.parent(props, "pPr", revision)?;
                    if index
                        .child(para, "pPrChange")
                        .is_some_and(|c| formats.contains(&index.elements[c].start))
                    {
                        // Rejection of pPrChange restores the whole previous numPr.
                        continue;
                    }
                }
                drops.push(if accept {
                    node.range()
                } else {
                    index.elements[props].range()
                });
            },
            R::NumberingChange => {
                numbering(docx, &index, i, accept, selected, &mut edits)?;
                drops.push(node.range());
            },
            _ => {},
        }
    }
    edits.extend(super::properties::property_edits(
        xml,
        formats,
        accept,
        &historical_merges,
    )?);
    index.drop_members(
        &removed_cells,
        &mut removed_rows,
        &inserted_rows,
        &mut drops,
        &mut edits,
    )?;
    // Content, cell and paragraph property changes can overlap a discarded
    // row, cell, numbering override, or inline wrapper.
    let mut remaining = Vec::new();
    for (r, b) in edits {
        if b.is_empty() {
            drops.push(r);
        } else {
            remaining.push((r, b));
        }
    }
    let mut edits = combine(remaining, drops)?;
    let bookmarks = check_ranges(&index, &edits, selected)?;
    // The content editor pairs both ranges by name. Either selected run
    // or mark can therefore remove the paragraph mark on the opposite side.
    if selected.values().any(|r| {
        matches!(
            r,
            R::MoveFrom | R::MoveTo | R::ParagraphMarkMoveFrom | R::ParagraphMarkMoveTo
        )
    }) {
        let removed = if accept { "moveFrom" } else { "moveTo" };
        for node in &index.elements {
            if node.kind == removed
                && deleted_at(&edits, node.start)
                && let Some(run) = node.parent.filter(|&i| index.elements[i].kind == "rPr")
                && let Some(props) = index.elements[run]
                    .parent
                    .filter(|&i| index.elements[i].kind == "pPr")
                && let Some(p) = index.elements[props]
                    .parent
                    .filter(|&i| index.elements[i].kind == "p")
                && !deleted_at(&edits, index.elements[p].start)
            {
                let revision = if accept {
                    R::ParagraphMarkMoveFrom
                } else {
                    R::ParagraphMarkMoveTo
                };
                // The paired range ends just after this paragraph. Earlier
                // inline moves can have their own starts in the same paragraph.
                let start = if accept { "fromRange" } else { "toRange" };
                let at = index
                    .children(p)
                    .map(|i| &index.elements[i])
                    .filter(|n| n.kind == start && deleted_at(&edits, n.start))
                    .map(|n| n.start)
                    .last()
                    .ok_or_else(|| unsupported_kind(revision, "the move has no range start"))?;
                merges.push((index.elements[p].start, revision, at));
            }
        }
    }
    bookmarks::retain(&index, &mut edits, bookmarks, trial.budget)?;
    let merged = surviving_paragraphs(merges, &edits);
    let updated = splice(xml, edits, trial.budget)?;
    if merged.is_empty() {
        Ok(updated)
    } else {
        merge_paragraphs(&updated, &merged, trial)
    }
}

fn check_ranges(
    index: &Index<'_>,
    edits: &[(Range<usize>, Vec<u8>)],
    selected: &HashMap<usize, R>,
) -> Result<Vec<(usize, usize)>> {
    let mut bookmarks = Vec::new();
    // Keep the offset of a removed delimiter so that a refusal identifies
    // its particular revision even when the request selected many changes.
    let failure = |at, reason| {
        let owner = index
            .positions
            .iter()
            .filter_map(|&(i, kind)| {
                let marker = &index.elements[i];
                let node = match kind {
                    R::Insert | R::Delete | R::MoveFrom | R::MoveTo => marker,
                    R::RowInsert | R::RowDelete | R::CellInsert | R::CellDelete => {
                        &index.elements[index.elements[marker.parent?].parent?]
                    },
                    _ => return None,
                };
                node.range()
                    .contains(&at)
                    .then(|| (node.end - node.start, kind))
            })
            .min_by_key(|(length, _)| *length)
            .map(|(_, kind)| kind)
            .or_else(|| {
                index
                    .positions
                    .iter()
                    .map(|&(_, r)| r)
                    .find(|r| matches!(r, R::MoveFrom | R::MoveTo))
            });
        owner.map_or_else(
            || unsupported(reason),
            |kind| unsupported_kind(kind, reason),
        )
    };
    let mut fields = Vec::<(Option<usize>, bool)>::new();
    let mut ranges = HashMap::new();
    for (i, node) in index.elements.iter().enumerate() {
        let gone = deleted_at(edits, node.start);
        match node.kind {
            "fldChar" => {
                let kind = index.attr(i, b"fldCharType");
                if kind == Some("begin") {
                    fields.push((None, false));
                }
                if let Some((removed, kept)) = fields.last_mut() {
                    if gone {
                        removed.get_or_insert(node.start);
                    } else {
                        *kept = true;
                    }
                }
                if kind == Some("end")
                    && let Some((Some(removed), true)) = fields.pop()
                {
                    return Err(failure(
                        removed,
                        "removing this delimiter would split a complex field",
                    ));
                }
            },
            name if name.ends_with("Start") || name.ends_with("End") => {
                let id = index.attr(i, b"id");
                let family = name.trim_end_matches("Start").trim_end_matches("End");
                if let Some((earlier, first)) = ranges.insert((family, id), (i, gone))
                    && (first || gone)
                {
                    let ends = [(earlier, first), (i, gone)];
                    if node.kind == "bookmarkEnd"
                        && id.is_some()
                        && let Some(lost) = bookmarks::lost(index, edits, selected, ends)
                    {
                        bookmarks.extend(lost);
                        continue;
                    }
                    if first != gone {
                        let at = index.elements[if gone { i } else { earlier }].start;
                        return Err(failure(
                            at,
                            "removing this endpoint would split a document range",
                        ));
                    }
                }
            },
            _ => {},
        }
    }
    if let Some(at) = fields.iter().find_map(|(removed, _)| *removed) {
        return Err(failure(
            at,
            "removing this delimiter would discard an unclosed field",
        ));
    }
    Ok(bookmarks)
}

fn text_content(xml: &[u8]) -> Result<String> {
    let mut r = quick_xml::Reader::from_reader(xml);
    let mut text = String::new();
    loop {
        match r.read_event().map_err(bad_xml)? {
            Event::Text(t) => text.push_str(
                &t.xml_content(quick_xml::XmlVersion::Explicit1_0)
                    .map_err(|e| litchi_docx::Error::Xml(e.to_string()))?,
            ),
            Event::GeneralRef(v) => text.push_str(
                &litchi_ooxml_common::xml::decode_xml_reference(&v)
                    .map_err(|e| litchi_docx::Error::Xml(e.to_string()))?,
            ),
            Event::CData(t) => text.push_str(
                &t.decode()
                    .map_err(|e| litchi_docx::Error::Xml(e.to_string()))?,
            ),
            Event::Eof => break,
            _ => {},
        }
    }
    Ok(text)
}

fn numbering(
    docx: &super::Docx,
    index: &Index<'_>,
    i: usize,
    accept: bool,
    selected: &HashMap<usize, R>,
    edits: &mut Edits,
) -> Result<()> {
    if accept {
        return Ok(());
    }
    let n = &index.elements[i];
    let Some(parent) = n.parent else {
        return Err(unsupported_kind(
            R::NumberingChange,
            "missing numbering owner",
        ));
    };
    if index.elements[parent].kind == "numPr" {
        if index
            .children(parent)
            .any(|j| selected.get(&index.elements[j].start) == Some(&R::NumberingInsert))
        {
            return Ok(());
        }
        let props = index.parent(parent, "pPr", R::NumberingChange)?;
        if let Some(change) = index.child(props, "pPrChange") {
            if selected.contains_key(&index.elements[change].start) {
                // Rejection of the complete property snapshot already restores numPr.
                return Ok(());
            }
            let previous = index.child(change, "pPr").ok_or_else(|| {
                unsupported_kind(R::NumberingChange, "missing previous paragraph properties")
            })?;
            let history = index.child(previous, "numPr");
            let mut restored = Vec::new();
            if let Some(num) = history {
                for child in index
                    .children(num)
                    .filter(|&j| matches!(index.elements[j].kind, "ilvl" | "numId"))
                {
                    restored.extend_from_slice(&index.scoped_fragment(child, parent)?);
                }
            }
            let at = index.elements[parent].head;
            edits.push((at..at, restored));
            for j in index
                .children(parent)
                .filter(|&j| matches!(index.elements[j].kind, "ilvl" | "numId"))
            {
                edits.push((index.elements[j].range(), Vec::new()));
            }
            return Ok(());
        }
        return restore_list_definition(docx, index, parent, i, edits);
    }
    if index.elements[parent].kind != "fldChar" {
        return Err(unsupported_kind(
            R::NumberingChange,
            "unknown numbering owner",
        ));
    }
    let Some(original) = index.attr(i, b"original") else {
        return Ok(());
    };
    let mut code = String::new();
    let mut result = false;
    let mut texts = Vec::new();
    let mut closed = false;
    for (j, item) in index.elements.iter().enumerate().skip(n.after) {
        match item.kind {
            "fldChar" => match index.attr(j, b"fldCharType") {
                Some("separate") => result = true,
                Some("end") => {
                    closed = true;
                    break;
                },
                Some("begin") => {
                    return Err(unsupported_kind(R::NumberingChange, "nested LISTNUM field"));
                },
                _ => {},
            },
            "instrText" if !result => {
                code.push_str(&text_content(&index.xml[item.head..item.tail])?)
            },
            "t" if result && !item.empty() => texts.push(item.head..item.tail),
            _ => {},
        }
    }
    if code
        .split_whitespace()
        .next()
        .is_some_and(|s| s.eq_ignore_ascii_case("LISTNUM"))
    {
        if !closed || texts.is_empty() {
            return Err(unsupported_kind(
                R::NumberingChange,
                "the LISTNUM field has no complete cached result",
            ));
        }
        let mut value = quick_xml::escape::escape(original).as_bytes().to_vec();
        for t in texts {
            edits.push((t, std::mem::take(&mut value)));
        }
    }
    Ok(())
}

/// Resolve the Transitional cached label against existing list instances. A cache
/// has no numId, so guessing between equally matching lists could change counters.
fn restore_list_definition(
    docx: &super::Docx,
    index: &Index<'_>,
    num: usize,
    marker: usize,
    edits: &mut Edits,
) -> Result<()> {
    let unsupported = |reason| unsupported_kind(R::NumberingChange, reason);
    let current = index.child(num, "numId");
    let Some(original) = index.attr(marker, b"original").filter(|s| !s.is_empty()) else {
        if current.is_none() {
            return Ok(());
        }
        return Err(unsupported("the previous numbering definition is absent"));
    };
    let mut pieces = original.split('%');
    let mut template = pieces.next().unwrap_or_default().to_owned();
    let mut levels = Vec::new();
    for piece in pieces {
        let mut fields = piece.splitn(4, ':');
        let level = fields
            .next()
            .and_then(|v| v.parse::<u8>().ok())
            .filter(|n| (1..=9).contains(n));
        let value = fields.next().and_then(|v| v.parse::<i32>().ok());
        let token = fields
            .next()
            .and_then(|v| v.parse::<u8>().ok())
            .and_then(|n| litchi_docx::compose::NumberFormat(n).word_token());
        let (Some(level), Some(_), Some(token), Some(separator)) =
            (level, value, token, fields.next())
        else {
            return Err(unsupported("unrecognized cached paragraph numbering"));
        };
        template.push('%');
        template.push(char::from(b'0' + level));
        template.push_str(separator);
        levels.push((level - 1, token));
    }
    let existing_level = index.child(num, "ilvl");
    let current_level = existing_level
        .and_then(|n| index.attr(n, b"val"))
        .and_then(|v| v.parse::<u8>().ok())
        .unwrap_or(0);
    // Word also writes the level text verbatim for a literal bullet.
    let level = if let Some(&(level, _)) = levels.last() {
        level
    } else {
        levels.push((current_level, "bullet"));
        current_level
    };
    let catalog = super::super::parts::numbering(docx)?
        .ok_or_else(|| unsupported("the cached numbering has no corresponding numbering part"))?;
    let mut instances = catalog
        .nums()
        .iter()
        .filter(|instance| {
            instance.overrides().is_empty()
                && levels
                    .iter()
                    .all(|&(l, token)| catalog.format_of(instance.id(), l) == Some(token))
                && catalog
                    .level_of(instance.id(), level)
                    .and_then(|l| l.text())
                    == Some(template.as_str())
        })
        .map(|instance| instance.id());
    let current_id = current
        .and_then(|n| index.attr(n, b"val"))
        .and_then(|v| v.parse::<u32>().ok());
    let id = if let Some(id) =
        current_id.filter(|id| instances.clone().any(|candidate| candidate == *id))
    {
        id
    } else {
        let first = instances
            .next()
            .ok_or_else(|| unsupported("the previous list definition is unavailable"))?;
        if instances.next().is_some() {
            return Err(unsupported(
                "the cached numbering matches more than one list",
            ));
        }
        first
    };
    if current_id != Some(id) || current_level != level {
        let ns = index.elements[num].namespace();
        let restored = format!(
            r#"<w:ilvl xmlns:w="{ns}" w:val="{level}"/><w:numId xmlns:w="{ns}" w:val="{id}"/>"#
        )
        .into_bytes();
        let at = index.elements[num].head;
        edits.push((at..at, restored));
        for j in existing_level.into_iter().chain(current) {
            edits.push((index.elements[j].range(), Vec::new()));
        }
    }
    Ok(())
}

impl Index<'_> {
    fn scope(&self, offset: usize) -> Result<InScopeNamespaces> {
        InScopeNamespaces::at_offset(self.xml, offset, &Default::default())
            .map_err(|e| Error::from(litchi_docx::Error::from(e)))
    }
    fn declares_namespaces(&self, i: usize) -> bool {
        let node = &self.elements[i];
        self.xml[node.start..node.head]
            .windows(5)
            .any(|s| s == b"xmlns")
    }
    fn content_scope(&self, i: usize) -> Result<InScopeNamespaces> {
        let node = &self.elements[i];
        if !node.empty() || !self.declares_namespaces(i) {
            return self.scope(node.head);
        }
        // A self-closing tag that will receive children has no original
        // interior offset. Resolve its own declarations on the inherited scope.
        let outer = self.scope(node.start)?;
        let tag = outer
            .make_self_contained(&self.xml[node.range()], &Default::default())
            .map_err(litchi_docx::Error::from)?;
        let mut reader = NsReader::from_reader(tag.as_ref());
        reader.read_event().map_err(bad_xml)?;
        Ok(InScopeNamespaces::from_declarations(in_scope_declarations(
            reader.resolver(),
        )))
    }
    fn difference(&self, inherited_at: usize, dest: usize) -> Result<InScopeNamespaces> {
        let old = self.scope(inherited_at)?;
        let new = self.content_scope(dest)?;
        let mut declarations: Vec<_> = old
            .iter()
            .filter(|(k, v)| new.namespace(k) != Some(*v))
            .map(|(k, v)| (k.into(), v.into()))
            .collect();
        if old.namespace(b"").is_none() && new.namespace(b"").is_some() {
            declarations.push((Box::from(&b""[..]), Box::from(&b""[..])));
        }
        Ok(InScopeNamespaces::from_declarations(declarations))
    }
    fn scoped_fragment(&self, i: usize, dest: usize) -> Result<std::borrow::Cow<'_, [u8]>> {
        let node = &self.elements[i];
        self.difference(node.start, dest)?
            .make_self_contained(&self.xml[node.range()], &Default::default())
            .map_err(|e| Error::from(litchi_docx::Error::from(e)))
    }
    // A table, row or cell between the paragraphs can also rebind a prefix.
    fn destination_rebinds(&self, i: usize, dest: usize) -> bool {
        let parent = self.elements[i].parent_start;
        std::iter::successors(Some(dest), |&j| {
            let element = &self.elements[j];
            element.parent.filter(|_| element.parent_start != parent)
        })
        .any(|j| self.declares_namespaces(j))
    }

    fn lift_content(
        &self,
        i: usize,
        dest: usize,
        range: Range<usize>,
    ) -> Result<std::borrow::Cow<'_, [u8]>> {
        let n = &self.elements[i];
        let content = &self.xml[range];
        if !self.declares_namespaces(i) && !self.destination_rebinds(i, dest) {
            return Ok(content.into());
        }
        let context = self.difference(n.head, dest)?;
        if context.is_empty() {
            return Ok(content.into());
        }
        let mut reader = quick_xml::Reader::from_reader(content);
        let mut depth = 0;
        let mut start = 0;
        let mut cursor = 0;
        let mut out = Vec::new();
        loop {
            let at = reader.buffer_position() as usize;
            let e = reader.read_event().map_err(bad_xml)?;
            let end = reader.buffer_position() as usize;
            match e {
                Event::Start(_) => {
                    if depth == 0 {
                        start = at;
                    }
                    depth += 1;
                    continue;
                },
                Event::Empty(_) if depth == 0 => start = at,
                Event::End(_) => {
                    depth -= 1;
                    if depth != 0 {
                        continue;
                    }
                },
                Event::Eof => break,
                _ => continue,
            };
            out.extend_from_slice(&content[cursor..start]);
            out.extend_from_slice(
                &context
                    .make_self_contained(&content[start..end], &Default::default())
                    .map_err(litchi_docx::Error::from)?,
            );
            cursor = end;
        }
        out.extend_from_slice(&content[cursor..]);
        Ok(out.into())
    }
}
