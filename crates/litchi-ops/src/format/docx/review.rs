//! Review changes in the main story. The native authoring editor groups
//! paired moves and owns the namespace and deleted-text rewrites.

use std::{
    collections::{BTreeSet, HashMap, HashSet},
    ops::Range,
    sync::Arc,
};

use litchi_docx::revision::{Reader, Revision, RevisionType as R};
use litchi_opc::{BlobPart, OpcPackage, PackURI};
use quick_xml::{events::Event, name::ResolveResult, reader::NsReader};

use super::{Docx, DocxEditor, Node, marks::MarkValue, node::Value, write::Commit};
use crate::{Code, Error, Result, props::Props, registry::Operation, value::Scalar};

fn unsupported(message: &'static str) -> Error {
    super::element::refusal(message)
}

impl Docx {
    pub(super) fn review(
        &self,
        editor: DocxEditor,
        nodes: &[Node<'_>],
        props: &Props<'_>,
        budget: usize,
    ) -> Result<Commit> {
        let mut accept = None;
        for (key, value) in props.iter() {
            let (_, entry) = super::objects::REVISION_REGISTRY.resolve(
                key.as_str()
                    .strip_prefix("revision.")
                    .unwrap_or(key.as_str()),
            )?;
            accept = entry.prepare(Operation::Set, value, |_, scalar| match scalar {
                Some(Scalar::Token("accept")) => Ok(Some(true)),
                Some(Scalar::Token("reject")) => Ok(Some(false)),
                _ => Err(Error::new(
                    Code::InvalidValue,
                    "a revision action is accept or reject",
                )),
            })?;
        }
        self.change_main(editor, budget, nodes.len(), |before, limits, _, _| {
            let Some(accept) = accept else {
                return Ok(Arc::clone(before));
            };
            let reader = Reader::new(limits.revisions_value());
            let all = reader.main_xml(before)?;
            let mut format = HashSet::new();
            let mut content = BTreeSet::new();
            let bom = usize::from(before.starts_with(b"\xef\xbb\xbf")) * 3;
            for node in nodes {
                let Value::Mark(mark) = &node.value else {
                    return Err(unsupported("expected a revision"));
                };
                let MarkValue::Revision(visible) = mark.as_ref() else {
                    return Err(unsupported("expected a revision"));
                };
                let index = node
                    .address
                    .steps()
                    .last()
                    .ok_or_else(|| unsupported("revision position is missing"))?
                    .ordinal as usize;
                let raw = all
                    .get(index)
                    .filter(|raw| {
                        raw.revision_type() == visible.revision_type()
                            && raw.id() == visible.id()
                            && raw.author() == visible.author()
                            && raw.date() == visible.date()
                    })
                    .ok_or_else(|| unsupported("the revision has no proven source position"))?;
                match raw.revision_type() {
                    R::Insert | R::Delete | R::MoveFrom | R::MoveTo => {
                        content.insert(index);
                    },
                    R::FormatChange
                    | R::SectionPropertiesChange
                    | R::TablePropertiesChange
                    | R::RowPropertiesChange
                    | R::CellPropertiesChange
                    | R::TablePropertyExceptionsChange
                    | R::TableGridChange => {
                        format.insert(offset(raw)? + bom);
                    },
                    _ => {
                        return Err(unsupported(
                            "the tracked structural change has no supported disposition",
                        ));
                    },
                }
            }
            let xml = if format.is_empty() {
                Arc::clone(before)
            } else {
                format_changes(before, &format, accept, budget)?
            };
            if content.is_empty() {
                return Ok(xml);
            }
            let contains_format = all
                .iter()
                .any(|r| super::objects::revision_type(r) == "format");
            // The direct-paragraph editor also works when unrelated property
            // histories elsewhere in the document cannot be reviewed as a group.
            if contains_format
                && content
                    .iter()
                    .all(|i| matches!(all[*i].revision_type(), R::Insert | R::Delete))
            {
                let remaining = reader.main_xml(&xml)?;
                let selected = selected_content(&all, &content, &remaining)?;
                if let Some(result) = direct_changes(&xml, &selected, accept, limits)? {
                    return Ok(result);
                }
            }
            // Only the main story participates in these dispositions. Share
            // that payload with the native editor and publish its validated
            // result through the original package, keeping media and other stories cold.
            let (package, name) = main_story(Arc::clone(&xml), limits)?;
            let mut edit = package.edit_tracked_revisions();
            let changes = edit.snapshot_changes()?;
            let selected = if format.is_empty() {
                content
                    .iter()
                    .map(|i| offset(&all[*i]).map(|n| n + bom))
                    .collect::<Result<HashSet<_>>>()?
            } else {
                selected_content(&all, &content, &reader.main_xml(&xml)?)?
                    .into_iter()
                    .map(|byte| byte + bom)
                    .collect()
            };
            let mut matched = 0;
            let mut groups = BTreeSet::new();
            for (group, byte) in changes.wrapper_positions() {
                if selected.contains(&byte) {
                    groups.insert(group);
                    matched += 1;
                }
            }
            if matched != selected.len() {
                return Err(unsupported(
                    "the selected revisions cannot be matched to their tracked groups",
                ));
            }
            if groups.len() == changes.changes().len() {
                if accept {
                    edit.accept_all()?;
                } else {
                    edit.reject_all()?;
                }
            } else {
                for group in groups {
                    if accept {
                        edit.accept(group)?;
                    } else {
                        edit.reject(group)?;
                    }
                }
            }
            Ok(edit
                .commit()?
                .into_package()
                .opc_package()
                .get_part(&name)?
                .blob_arc())
        })
    }
}

/// The native reviewer only needs the main story. A shared part in a
/// transient catalog avoids promoting a positional file and reading its media.
fn main_story(
    xml: Arc<Vec<u8>>,
    limits: &litchi_docx::SemanticLimits,
) -> Result<(litchi_docx::Package, PackURI)> {
    let name = PackURI::new("/word/document.xml").map_err(litchi_docx::Error::InvalidUri)?;
    let mut opc = OpcPackage::new();
    opc.relate_to(
        "word/document.xml",
        litchi_opc::constants::relationship_type::OFFICE_DOCUMENT,
    );
    opc.try_add_part(Box::new(BlobPart::new_shared(
        name.clone(),
        litchi_opc::constants::content_type::WML_DOCUMENT_MAIN.to_owned(),
        xml,
    )))?;
    Ok((
        litchi_docx::Package::from_opc_package(opc)?.with_semantic_limits(limits.clone()),
        name,
    ))
}

fn offset(rev: &Revision) -> Result<usize> {
    rev.source_offset()
        .ok_or_else(|| unsupported("the tracked revision has no source position"))
}

fn selected_content(
    before: &[Revision],
    selected: &BTreeSet<usize>,
    after: &[Revision],
) -> Result<HashSet<usize>> {
    let inline = |r: &Revision| {
        matches!(
            r.revision_type(),
            R::Insert | R::Delete | R::MoveFrom | R::MoveTo
        )
    };
    let mut current = after.iter().filter(|r| inline(r));
    let mut offsets = HashSet::new();
    for (i, r) in before.iter().enumerate().filter(|(_, r)| inline(r)) {
        let n = current
            .next()
            .filter(|n| n.revision_type() == r.revision_type() && n.id() == r.id())
            .ok_or_else(|| unsupported("a property disposition changed another revision"))?;
        if selected.contains(&i) {
            offsets.insert(offset(n)?);
        }
    }
    if current.next().is_some() {
        return Err(unsupported(
            "a property disposition introduced tracked content",
        ));
    }
    Ok(offsets)
}

fn word(ns: ResolveResult<'_>) -> bool {
    matches!(ns, ResolveResult::Bound(ns) if matches!(ns.as_ref(), b"http://schemas.openxmlformats.org/wordprocessingml/2006/main" | b"http://purl.oclc.org/ooxml/wordprocessingml/main"))
}

fn bad_xml(error: quick_xml::Error) -> Error {
    litchi_docx::Error::Xml(error.to_string()).into()
}

fn direct_changes(
    xml: &Arc<Vec<u8>>,
    selected: &HashSet<usize>,
    accept: bool,
    limits: &litchi_docx::SemanticLimits,
) -> Result<Option<Arc<Vec<u8>>>> {
    use litchi_core::Position;
    use litchi_docx::document::{RevisionAction, RevisionKind, RevisionSelector};
    let mut reader = NsReader::from_reader(xml.as_slice());
    let mut depth = 0usize;
    let (mut body, mut p) = (None, None);
    let (mut paragraphs, mut inserts, mut deletes) = (0, 0, 0);
    let mut selectors = Vec::new();
    loop {
        let byte = reader.buffer_position() as usize;
        let event = reader.read_event().map_err(bad_xml)?;
        let empty = matches!(event, Event::Empty(_));
        match event {
            Event::Start(e) | Event::Empty(e) => {
                let (ns, name) = reader.resolver().resolve_element(e.name());
                if word(ns) {
                    match name.as_ref() {
                        b"body" if depth == 1 && !empty => body = Some(depth + 1),
                        b"p" if body == Some(depth) => {
                            p = (!empty).then_some(depth + 1);
                            paragraphs += 1;
                            inserts = 0;
                            deletes = 0;
                        },
                        b"ins" | b"del" if p == Some(depth) => {
                            let (kind, counter) = if name.as_ref() == b"ins" {
                                (RevisionKind::Insertion, &mut inserts)
                            } else {
                                (RevisionKind::Deletion, &mut deletes)
                            };
                            if selected.contains(&byte) {
                                selectors.push(RevisionSelector::new(
                                    Position::new(paragraphs - 1),
                                    kind,
                                    Position::new(*counter),
                                ));
                            }
                            *counter += 1;
                        },
                        _ => {},
                    }
                }
                if !empty {
                    depth += 1;
                }
            },
            Event::End(_) => {
                if p == Some(depth) {
                    p = None;
                }
                if body == Some(depth) {
                    body = None;
                }
                depth -= 1;
            },
            Event::Eof => break,
            _ => {},
        }
    }
    if selectors.len() != selected.len() {
        return Ok(None);
    }
    let (package, _) = main_story(Arc::clone(xml), limits)?;
    let mut tree = package.edit()?;
    for selector in selectors.into_iter().rev() {
        tree.apply_revision(
            selector,
            if accept {
                RevisionAction::Accept
            } else {
                RevisionAction::Reject
            },
        )?;
    }
    Ok(Some(tree.projected()?.shared_xml()?))
}

struct Frame {
    start: usize,
    name: Range<usize>,
    word: bool,
    history: Option<Range<usize>>,
    selected: bool,
    mark: Option<Range<usize>>,
    section: Option<Range<usize>>,
}

fn format_changes(
    xml: &[u8],
    selected: &HashSet<usize>,
    accept: bool,
    budget: usize,
) -> Result<Arc<Vec<u8>>> {
    let mut reader = NsReader::from_reader(xml);
    let origin = litchi_core::xml::ReaderOrigin::of(xml);
    let mut stack: Vec<Frame> = Vec::new();
    let mut replacements = Vec::with_capacity(selected.len());
    let mut pending = HashMap::new();
    loop {
        let byte = origin
            .offset(reader.buffer_position())
            .ok_or_else(|| unsupported("invalid revision offset"))?;
        let event = reader.read_event().map_err(bad_xml)?;
        let end = origin
            .offset(reader.buffer_position())
            .ok_or_else(|| unsupported("invalid revision extent"))?;
        let empty = matches!(event, Event::Empty(_));
        let frame = match event {
            Event::Start(e) | Event::Empty(e) => {
                let (ns, local) = reader.resolver().resolve_element(e.name());
                let is_word = word(ns);
                let frame = Frame {
                    start: byte,
                    name: byte + 1 + e.name().as_ref().len() - local.as_ref().len()
                        ..byte + 1 + e.name().as_ref().len(),
                    word: is_word,
                    history: None,
                    selected: selected.contains(&byte),
                    mark: None,
                    section: None,
                };
                if frame.selected
                    && !stack.last().is_some_and(|p| {
                        p.word
                            && frame.word
                            && xml[frame.name.clone()].strip_suffix(b"Change")
                                == Some(&xml[p.name.clone()])
                    })
                {
                    return Err(unsupported(
                        "the previous properties have no matching owner",
                    ));
                }
                if !empty {
                    stack.push(frame);
                    continue;
                }
                frame
            },
            Event::End(_) => stack
                .pop()
                .ok_or_else(|| unsupported("invalid revision owner nesting"))?,
            Event::Eof => break,
            _ => continue,
        };
        if let Some(parent) = stack.last_mut()
            && parent.selected
        {
            if !frame.word
                || xml[parent.name.clone()].strip_suffix(b"Change")
                    != Some(&xml[frame.name.clone()])
                || parent.history.is_some()
            {
                return Err(unsupported(
                    "the formatting revision requires one previous property set",
                ));
            }
            parent.history = Some(frame.start..end);
        }
        if !accept
            && frame.word
            && let Some(parent) = stack.last_mut()
            && parent.word
            && &xml[parent.name.clone()] == b"pPr"
        {
            match &xml[frame.name.clone()] {
                b"rPr" => parent.mark = Some(frame.start..end),
                b"sectPr" => parent.section = Some(frame.start..end),
                _ => {},
            }
        }
        if frame.selected {
            let parent = stack
                .last()
                .ok_or_else(|| unsupported("the formatting revision has no parent"))?;
            if accept {
                replacements.push((frame.start..end, Vec::new()));
            } else {
                let history = frame.history.ok_or_else(|| {
                    unsupported("the formatting revision has no previous properties")
                })?;
                let old = litchi_ooxml_common::mce::self_contained_fragment(
                    xml,
                    history.start,
                    history.len(),
                    &Default::default(),
                )
                .map_err(litchi_docx::Error::from)?;
                if pending.insert(parent.start, old.into_owned()).is_some() {
                    return Err(unsupported("duplicate property changes have one owner"));
                }
            }
        }
        if let Some(mut old) = pending.remove(&frame.start) {
            // CT_PPrChange holds CT_PPrBase. The current paragraph mark
            // and section are outside that history and retain their own scope.
            let mut children = Vec::new();
            for range in [frame.mark, frame.section].into_iter().flatten() {
                let child = litchi_ooxml_common::mce::self_contained_fragment(
                    xml,
                    range.start,
                    range.len(),
                    &Default::default(),
                )
                .map_err(litchi_docx::Error::from)?;
                children.extend_from_slice(&child);
            }
            if !children.is_empty() {
                let mut reader = quick_xml::Reader::from_reader(old.as_slice());
                if let Event::Empty(root) = reader.read_event().map_err(bad_xml)? {
                    let name = root.name().as_ref().to_vec();
                    old.truncate(old.len() - 2);
                    old.push(b'>');
                    old.extend(children);
                    old.extend_from_slice(b"</");
                    old.extend(name);
                    old.push(b'>');
                } else {
                    let at = old.iter().rposition(|c| *c == b'<').ok_or_else(|| {
                        unsupported("the previous paragraph properties have no end tag")
                    })?;
                    old.splice(at..at, children);
                }
            }
            replacements.push((frame.start..end, old));
        }
    }
    if replacements.len() != selected.len() {
        return Err(unsupported(
            "not every formatting revision has a source range",
        ));
    }
    splice(xml, replacements, budget)
}

pub(super) fn splice(
    xml: &[u8],
    mut replacements: Vec<(Range<usize>, Vec<u8>)>,
    budget: usize,
) -> Result<Arc<Vec<u8>>> {
    replacements.sort_unstable_by_key(|r| r.0.start);
    let length = replacements
        .iter()
        .try_fold(xml.len(), |length, (range, data)| {
            if range.end < range.start || range.end > xml.len() {
                return Err(unsupported("invalid document edit range"));
            }
            length
                .checked_sub(range.len())
                .and_then(|n| n.checked_add(data.len()))
                .ok_or_else(|| unsupported("the edited main part exceeds the addressable range"))
        })?;
    let maximum = budget
        .saturating_sub(xml.len())
        .min(litchi_docx::document::raw::Limits::default().max_xml_bytes());
    if length > maximum {
        return Err(crate::transaction::Error::Limit {
            kind: crate::transaction::LimitKind::SnapshotBytes,
            observed: xml.len().saturating_add(length),
            maximum: maximum.saturating_add(xml.len()),
        }
        .into());
    }
    let mut bytes = Vec::new();
    bytes
        .try_reserve_exact(length)
        .map_err(|source| crate::transaction::Error::Allocation { source })?;
    let mut cursor = 0;
    for (range, new) in replacements {
        let between = xml
            .get(cursor..range.start)
            .ok_or_else(|| unsupported("overlapping document edits"))?;
        bytes.extend_from_slice(between);
        bytes.extend(new);
        cursor = range.end;
    }
    bytes.extend_from_slice(
        xml.get(cursor..)
            .ok_or_else(|| unsupported("invalid document edit range"))?,
    );
    Ok(Arc::new(bytes))
}
