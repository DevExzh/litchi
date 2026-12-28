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
    has_inline_content: bool,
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
    content: ParagraphContent,
}

/// Track surviving text and inline objects after applying the selected revisions.
/// The index in each active frame identifies the paragraph with a removed mark.
#[derive(Clone, Copy)]
enum ParagraphContent {
    Outside,
    Inline(usize),
    Text(usize),
}

impl ParagraphContent {
    fn child(self, word: bool, local: &[u8], elements: &mut [Element]) -> Self {
        let Self::Inline(p) = self else {
            return Self::Outside;
        };
        if elements[p].has_inline_content {
            return Self::Outside;
        }
        match (word, local) {
            (
                true,
                b"r" | b"hyperlink" | b"ins" | b"moveTo" | b"smartTag" | b"customXml" | b"sdt"
                | b"sdtContent" | b"dir" | b"bdo",
            ) => self,
            (true, b"t") => Self::Text(p),
            (
                true,
                b"pPr"
                | b"rPr"
                | b"sdtPr"
                | b"sdtEndPr"
                | b"customXmlPr"
                | b"smartTagPr"
                | b"del"
                | b"moveFrom"
                | b"proofErr"
                | b"bookmarkStart"
                | b"bookmarkEnd"
                | b"permStart"
                | b"permEnd"
                | b"lastRenderedPageBreak",
            ) => Self::Outside,
            (true, name) if name.ends_with(b"RangeStart") || name.ends_with(b"RangeEnd") => {
                Self::Outside
            },
            _ => {
                elements[p].has_inline_content = true;
                Self::Outside
            },
        }
    }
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
        b"tr" => "tr",
        b"tc" => "tc",
        b"pPr" => "pPr",
        b"rPr" => "rPr",
        b"trPr" => "trPr",
        b"tcPr" => "tcPr",
        b"numPr" => "numPr",
        b"sectPr" => "sectPr",
        b"pPrChange" => "pPrChange",
        b"tcPrChange" => "tcPrChange",
        b"sdtContent" => "sdtContent",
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
    fn read(xml: &'a [u8], selected: &HashMap<usize, R>, merging: &HashSet<usize>) -> Result<Self> {
        let mut reader = NsReader::from_reader(xml);
        let origin = ReaderOrigin::of(xml);
        let mut frames = Vec::<Frame>::new();
        let mut elements = Vec::<Element>::new();
        let mut positions = Vec::with_capacity(selected.len());
        let fields = selected.values().any(|r| *r == R::NumberingChange);
        let paragraphs_only = !merging.is_empty();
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
                    let (parent_start, parent_id, ordinal, inherited) = frames.last_mut().map_or(
                        (usize::MAX, None, 0, ParagraphContent::Outside),
                        |p| {
                            let n = p.children;
                            p.children += 1;
                            (p.start, p.index, n, p.content)
                        },
                    );
                    let role = if !is_word {
                        None
                    } else if !paragraphs_only {
                        kind(local.as_ref(), fields)
                            .or_else(|| selected.contains_key(&at).then_some("marker"))
                    } else {
                        // The disposition pass has already resolved structural revisions.
                        // Only paragraph boundaries and their direct properties are needed here.
                        match (local.as_ref(), parent_id.map(|i| elements[i].kind)) {
                            (b"p", _) => Some("p"),
                            (b"pPr", Some("p")) => Some("pPr"),
                            (b"rPr", Some("pPr")) => Some("rPr"),
                            (b"sectPr", Some("pPr")) => Some("sectPr"),
                            (b"pPrChange", Some("pPr")) => Some("pPrChange"),
                            _ => None,
                        }
                    };
                    let index = if let Some(kind) = role {
                        let mut attributes = Vec::new();
                        if selected.contains_key(&at)
                            || matches!(
                                kind,
                                "fldChar"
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
                            has_inline_content: false,
                            attributes,
                        });
                        if let Some(&kind) = selected.get(&at) {
                            positions.push((i, kind));
                        }
                        Some(i)
                    } else {
                        None
                    };
                    let content = match (role, index) {
                        (Some("p"), Some(i)) if merging.contains(&at) => {
                            ParagraphContent::Inline(i)
                        },
                        _ => inherited.child(is_word, local.as_ref(), &mut elements),
                    };
                    if !empty {
                        frames.push(Frame {
                            start: at,
                            index,
                            children: 0,
                            content,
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
                Event::CData(data) if data.is_empty() => {},
                Event::Text(_) | Event::GeneralRef(_) | Event::CData(_) => {
                    if let Some(Frame {
                        content: ParagraphContent::Text(p),
                        ..
                    }) = frames.last()
                    {
                        elements[*p].has_inline_content = true;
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

fn mapped(edits: &[(Range<usize>, Vec<u8>)], at: usize) -> Option<usize> {
    let mut offset = at;
    for (range, bytes) in edits {
        if range.start > at {
            break;
        }
        if at < range.end {
            return None;
        }
        offset = offset.checked_sub(range.len())?.checked_add(bytes.len())?;
    }
    Some(offset)
}

pub(super) fn apply(
    docx: &super::Docx,
    xml: &Arc<Vec<u8>>,
    selected: &HashMap<usize, R>,
    formats: &HashSet<usize>,
    accept: bool,
    mut edits: Edits,
    budget: usize,
) -> Result<Arc<Vec<u8>>> {
    if selected.is_empty() {
        return Ok(Arc::clone(xml));
    }
    let index = Index::read(xml, selected, &HashSet::new())?;
    let mut drops = Vec::new();
    let mut merges = Vec::new();
    let mut historical_merges = HashMap::new();
    let mut removed_cells = HashSet::new();
    let mut removed_rows = HashSet::new();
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
                    merges.push(index.elements[para].start);
                }
            },
            R::RowInsert | R::RowDelete => {
                let props = index.parent(i, "trPr", revision)?;
                let row = index.parent(props, "tr", revision)?;
                if accept == (revision == R::RowDelete) {
                    removed_rows.insert(row);
                } else {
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
            R::ParagraphMarkMoveFrom | R::ParagraphMarkMoveTo | R::Unknown => {
                return Err(unsupported_kind(
                    revision,
                    "a paired paragraph-boundary disposition cannot be proven",
                ));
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
    for &cell in &removed_cells {
        let row = index.parent(cell, "tr", R::CellDelete)?;
        if index
            .children(row)
            .filter(|c| index.elements[*c].kind == "tc")
            .all(|c| removed_cells.contains(&c))
        {
            removed_rows.insert(row);
        }
        drops.push(index.elements[cell].range());
    }
    for &row in &removed_rows {
        let tbl = index.parent(row, "tbl", R::RowDelete)?;
        let all = index
            .children(tbl)
            .filter(|c| index.elements[*c].kind == "tr")
            .all(|c| removed_rows.contains(&c));
        drops.push(index.elements[if all { tbl } else { row }].range());
    }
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
    let edits = combine(remaining, drops)?;
    check_ranges(&index, &edits)?;
    let merged = merges
        .into_iter()
        .filter_map(|p| mapped(&edits, p))
        .collect::<HashSet<_>>();
    let updated = splice(xml, edits, budget)?;
    if merged.is_empty() {
        Ok(updated)
    } else {
        merge_paragraphs(&updated, &merged, budget)
    }
}

fn check_ranges(index: &Index<'_>, edits: &[(Range<usize>, Vec<u8>)]) -> Result<()> {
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
                if let Some((earlier, first)) = ranges.insert((family, id), (node.start, gone))
                    && first != gone
                {
                    return Err(failure(
                        if gone { node.start } else { earlier },
                        "removing this endpoint would split a document range",
                    ));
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
    Ok(())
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

/// The first paragraph with surviving inline content supplies the paragraph
/// formatting. The final paragraph supplies the surviving mark and section.
fn merge_paragraphs(
    xml: &Arc<Vec<u8>>,
    merge: &HashSet<usize>,
    budget: usize,
) -> Result<Arc<Vec<u8>>> {
    let index = Index::read(xml, &HashMap::new(), merge)?;
    let mut edits = Vec::new();
    let mut consumed = HashSet::new();
    for (first, _) in index
        .elements
        .iter()
        .enumerate()
        .filter(|(_, n)| n.kind == "p" && merge.contains(&n.start))
    {
        if consumed.contains(&first) {
            continue;
        }
        let mut last = first;
        let mut group = vec![first];
        while merge.contains(&index.elements[last].start) {
            let owner = &index.elements[last];
            // Skip the whole paragraph subtree, including nested text boxes.
            // The physical ordinal also detects unindexed intervening siblings.
            let next = owner.after;
            if !index.elements.get(next).is_some_and(|p| {
                p.kind == "p"
                    && p.parent_start == owner.parent_start
                    && p.ordinal == owner.ordinal + 1
            }) {
                break;
            }
            consumed.insert(next);
            group.push(next);
            last = next;
        }
        if first == last {
            continue;
        }
        let preceding = &group[..group.len() - 1];
        let owner = preceding
            .iter()
            .copied()
            .find(|&p| index.elements[p].has_inline_content)
            .unwrap_or(last);
        if owner == last
            && preceding.iter().all(|&p| {
                xml[index.paragraph_content(p)]
                    .iter()
                    .all(u8::is_ascii_whitespace)
            })
        {
            // Removing only these paragraphs leaves the survivor and the XML
            // between siblings byte-for-byte intact.
            edits.extend(
                preceding
                    .iter()
                    .map(|&p| (index.elements[p].range(), Vec::new())),
            );
            continue;
        }
        let head = &index.elements[owner];
        let mut out = xml[head.start..head.head].to_vec();
        if head.empty() {
            out.truncate(out.len() - 2);
            out.push(b'>');
        }
        index.write_merged_properties(owner, last, &mut out)?;
        for (k, &j) in group.iter().enumerate() {
            let p = &index.elements[j];
            if let Some(prev) = k.checked_sub(1) {
                out.extend_from_slice(&xml[index.elements[group[prev]].end..p.start]);
            }
            let content = index.paragraph_content(j);
            if j == owner {
                out.extend_from_slice(&xml[content]);
            } else if !content.is_empty() {
                out.extend_from_slice(&index.lift_content(j, owner, content)?);
            }
        }
        out.extend_from_slice(b"</");
        out.extend_from_slice(&xml[head.name.clone()]);
        out.push(b'>');
        edits.push((index.elements[first].start..index.elements[last].end, out));
    }
    if edits.is_empty() {
        Ok(xml.clone())
    } else {
        splice(xml, edits, budget)
    }
}

impl Index<'_> {
    fn write_merged_properties(&self, owner: usize, last: usize, out: &mut Vec<u8>) -> Result<()> {
        let head_props = self.child(owner, "pPr");
        if owner == last {
            if let Some(p) = head_props {
                out.extend_from_slice(&self.xml[self.elements[p].range()]);
            }
            return Ok(());
        }
        let last_props = self.child(last, "pPr");
        let mut end_props = Vec::new();
        if let Some(p) = last_props {
            let same_scope = [Some(owner), Some(last), head_props, Some(p)]
                .into_iter()
                .flatten()
                .all(|i| !self.declares_namespaces(i));
            for c in self
                .children(p)
                .filter(|c| matches!(self.elements[*c].kind, "rPr" | "sectPr"))
            {
                if same_scope {
                    end_props.extend_from_slice(&self.xml[self.elements[c].range()]);
                } else {
                    end_props
                        .extend_from_slice(&self.scoped_fragment(c, head_props.unwrap_or(owner))?);
                }
            }
        }
        if let Some(p) = head_props {
            let pp = &self.elements[p];
            let mut from = pp.head;
            let mut opening = self.xml[pp.start..pp.head].to_vec();
            if pp.empty() {
                opening.truncate(opening.len() - 2);
                opening.push(b'>');
            }
            out.extend(opening);
            for c in self
                .children(p)
                .filter(|c| matches!(self.elements[*c].kind, "rPr" | "sectPr" | "pPrChange"))
            {
                let n = &self.elements[c];
                out.extend_from_slice(&self.xml[from..n.start]);
                if n.kind == "pPrChange" {
                    out.append(&mut end_props);
                    out.extend_from_slice(&self.xml[n.range()]);
                }
                from = n.end;
            }
            out.extend_from_slice(&self.xml[from..pp.tail]);
            out.append(&mut end_props);
            out.extend_from_slice(b"</");
            out.extend_from_slice(&self.xml[pp.name.clone()]);
            out.push(b'>');
        } else if !end_props.is_empty() {
            out.extend_from_slice(
                format!(r#"<w:pPr xmlns:w="{}">"#, self.elements[owner].namespace()).as_bytes(),
            );
            out.append(&mut end_props);
            out.extend_from_slice(b"</w:pPr>");
        }
        Ok(())
    }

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
    fn lift_content(
        &self,
        i: usize,
        dest: usize,
        range: Range<usize>,
    ) -> Result<std::borrow::Cow<'_, [u8]>> {
        let n = &self.elements[i];
        let content = &self.xml[range];
        if !self.declares_namespaces(i) && !self.declares_namespaces(dest) {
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
