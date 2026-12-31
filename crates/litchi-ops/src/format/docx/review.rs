//! Review changes in Word stories. The native authoring editor groups
//! paired moves and owns the namespace and deleted-text rewrites.

use super::{Docx, DocxEditor, Node, marks::MarkValue, node::Value, write::Commit};
use crate::{Code, Error, Result, props::Props, registry::Operation, value::Scalar};
use litchi_docx::revision::{
    Reader, RevisionType as R,
    authoring::{Disposition, content_splices_with_boxes},
};
use quick_xml::name::ResolveResult;
use std::{
    collections::{HashMap, HashSet},
    ops::Range,
    sync::Arc,
};

pub(super) mod boxes;
mod bulk;
pub(super) mod selection;
pub(super) mod stories;
mod structural;
pub(super) use structural::tables::Grid;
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
        all: bool,
        warnings: Option<(&mut Vec<Error>, usize)>,
    ) -> Result<Commit> {
        let mut accept = None;
        for (key, value) in props.iter() {
            let name = key.as_str();
            let (_, entry) = super::objects::REVISION_REGISTRY
                .resolve(name.strip_prefix("revision.").unwrap_or(name))
                .map_err(|e| e.with_property_wire(name))?;
            let action = entry
                .prepare(Operation::Set, value, |_, scalar| match scalar {
                    Some(Scalar::Token("accept")) => Ok(true),
                    Some(Scalar::Token("reject")) => Ok(false),
                    _ => Err(Error::new(
                        Code::InvalidValue,
                        "a revision action is accept or reject",
                    )),
                })
                .map_err(|e| e.with_property_wire(name))?;
            if accept
                .replace(action)
                .is_some_and(|previous| previous != action)
            {
                return Err(
                    Error::new(Code::InvalidValue, "conflicting revision actions")
                        .with_property_wire(name),
                );
            }
        }
        let review = accept.is_some() && !nodes.is_empty();
        let mut bulk = bulk::Review::new(
            self,
            props,
            all,
            warnings.filter(|_| all || nodes.len() > 1),
        );
        self.publish_stories(
            editor,
            budget,
            nodes.len(),
            review,
            |before, limits, _, _| {
                let Some(accept) = accept else {
                    return Ok((Arc::clone(before), Vec::new()));
                };
                // The visible revision already has a source offset when the projection
                // preserved the bytes. Only rebind ordinals after an MCE transformation.
                let matches_source = match self.owner() {
                    super::DocxOwner::Source(p) => p.document()?.matches_visible_xml(before)?,
                    super::DocxOwner::Eager(p) => {
                        p.document()?.part().xml_bytes() == before.as_slice()
                    },
                };
                let origin = litchi_core::xml::ReaderOrigin::of(before);
                let physical = if matches_source {
                    None
                } else {
                    let mut raw = Reader::new(limits.revisions_value()).main_xml(before)?;
                    raw.retain(|r| !r.is_historical());
                    let visible = super::objects::revisions(self)?;
                    bulk.boxes = boxes::possible(before, &raw);
                    if bulk.boxes {
                        let active = boxes::active(before, &raw)?;
                        raw.retain(|r| {
                            let Some(at) = r.source_offset().and_then(|n| origin.offset(n as u64))
                            else {
                                return false;
                            };
                            let keep = active.binary_search(&(at as u32)).is_ok();
                            if !keep && all {
                                bulk.hidden.push(at);
                            }
                            keep
                        });
                    }
                    if raw.len() != visible.len()
                        || !raw.iter().zip(visible).all(|(r, v)| {
                            r.revision_type() == v.revision_type()
                                && r.id() == v.id()
                                && r.author() == v.author()
                                && r.date() == v.date()
                                // An enclosing run contributes both stories to the raw
                                // text but only the active copy to the projection. Its
                                // physical offset was proved by branch selection above.
                                && (r.text() == v.text() || bulk.boxes && r.contains_text_box())
                                && r.original_numbering() == v.original_numbering()
                        })
                    {
                        return Err(unsupported(
                            "markup compatibility selected a different revision inventory",
                        ));
                    }
                    Some(raw)
                };
                let mut selected = HashMap::with_capacity(nodes.len());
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
                    let raw = match &physical {
                        Some(records) => records.get(index).ok_or_else(|| {
                            unsupported("the revision has no proven source position")
                        })?,
                        None => visible,
                    };
                    let at = raw
                        .source_offset()
                        .and_then(|n| origin.offset(n as u64))
                        .ok_or_else(|| {
                            unsupported("the tracked revision has no source position")
                        })?;
                    selected.insert(at, raw.revision_type());
                }
                let after = bulk.apply(before, limits, selected, accept, budget, "document")?;
                // The main story has first claim on the transaction budget.
                let stories = if all {
                    let remaining = budget.saturating_sub(before.len() + after.len());
                    self.review_stories(&mut bulk, accept, remaining)?
                } else {
                    Vec::new()
                };
                Ok((after, stories))
            },
        )
    }

    pub(super) fn review_table(
        &self,
        xml: &Arc<Vec<u8>>,
        selected: &HashMap<usize, R>,
        accept: bool,
        budget: usize,
    ) -> Result<Arc<Vec<u8>>> {
        structural::apply(
            self,
            xml,
            selected,
            &HashSet::new(),
            accept,
            Vec::new(),
            &mut bulk::Trial::new(budget),
        )
    }

    fn review_xml(
        &self,
        before: &Arc<Vec<u8>>,
        limits: &litchi_docx::SemanticLimits,
        selected: &HashMap<usize, R>,
        accept: bool,
        trial: &mut bulk::Trial,
    ) -> Result<Arc<Vec<u8>>> {
        let mut formats = HashSet::new();
        let mut content = Vec::new();
        let mut moves = false;
        for (&at, &kind) in selected {
            match kind {
                R::Insert
                | R::Delete
                | R::MoveFrom
                | R::MoveTo
                | R::ParagraphMarkMoveFrom
                | R::ParagraphMarkMoveTo => {
                    content.push(at);
                    moves |= !matches!(kind, R::Insert | R::Delete);
                },
                R::FormatChange
                | R::SectionPropertiesChange
                | R::RowPropertiesChange
                | R::CellPropertiesChange
                | R::TablePropertiesChange
                | R::TablePropertyExceptionsChange
                | R::TableGridChange => {
                    formats.insert(at);
                },
                R::Unknown => return Err(unsupported_kind(kind, "unknown revision owner")),
                _ => {},
            }
        }
        let mut edits = Vec::new();
        if !content.is_empty() {
            let action = if accept {
                Disposition::Accept
            } else {
                Disposition::Reject
            };
            let result = content_splices_with_boxes(
                before,
                &content,
                moves,
                action,
                limits.tracked_revisions_value(),
                &trial.boxes,
            );
            let owner = if moves {
                "tracked move"
            } else if selected.values().any(|r| *r == R::Delete)
                && selected.values().any(|r| *r == R::Insert)
            {
                "content insert/delete"
            } else if selected.values().any(|r| *r == R::Delete) {
                "content deletion"
            } else {
                "content insertion"
            };
            edits.extend(result.map_err(|error| {
                match error {
                    litchi_docx::Error::InvalidFormat(reason) => Error::new(
                        Code::UnsupportedCapability,
                        format!("cannot review {owner}: {reason}"),
                    )
                    .with_format(litchi_core::FileFormat::Docx),
                    other => Error::from(other),
                }
            })?);
        }
        // Keeping every wrapper's children cannot split a field or a
        // paired range. Only structural or content-removing dispositions
        // need the paragraph/table boundary scan.
        if selected.iter().all(|(at, kind)| {
            formats.contains(at) || matches!((kind, accept), (R::Insert, true) | (R::Delete, false))
        }) {
            edits.extend(properties::property_edits(
                before,
                &formats,
                accept,
                &HashMap::new(),
            )?);
            return splice(before, edits, trial.budget);
        }
        structural::apply(self, before, selected, &formats, accept, edits, trial)
    }
}

fn unsupported_kind(kind: R, reason: &str) -> Error {
    Error::new(
        Code::UnsupportedCapability,
        format!("cannot review {kind}: {reason}"),
    )
    .with_format(litchi_core::FileFormat::Docx)
}

pub(super) fn word(ns: ResolveResult<'_>) -> bool {
    matches!(ns, ResolveResult::Bound(ns) if matches!(ns.as_ref(), b"http://schemas.openxmlformats.org/wordprocessingml/2006/main" | b"http://purl.oclc.org/ooxml/wordprocessingml/main"))
}

fn bad_xml(error: quick_xml::Error) -> Error {
    litchi_docx::Error::Xml(error.to_string()).into()
}

mod properties;

pub(super) fn splice(
    xml: &[u8],
    mut replacements: Vec<(Range<usize>, Vec<u8>)>,
    budget: usize,
) -> Result<Arc<Vec<u8>>> {
    replacements.sort_by_key(|r| (r.0.start, r.0.end));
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
