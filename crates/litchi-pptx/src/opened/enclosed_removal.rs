//! Remove shapes whose source contains enclosed markup compatibility choices.
//!
//! For example, an embedded OLE object's `a:graphicData` can contain an
//! `mc:AlternateContent` with a VML choice and a picture fallback. The
//! shape reader resolves the choice, so its spans refer to processed XML.
//! The processed and source shape trees must match in order before mapping
//! the selected span back to the source. The candidate drops that subtree
//! and refits its surviving ancestor groups. Replay verifies the same edits
//! and the identities and order of the remaining shapes.

use std::collections::BTreeSet;
use std::ops::Range;

use litchi_core::xml::ReaderOrigin;
use quick_xml::events::Event;
use quick_xml::reader::NsReader;

use super::xml::{
    MAX_XML_DEPTH, is_presentation_namespace, position, shape_removal_plan_in, span_bytes,
    validate_shape_removal_dependencies,
};
use crate::presentation::transition::{SlideMce, admit_source_with_limits, enclosed_edit_refusal};
use crate::{Error, Result};

/// The source spans of the shape children of `p:sld/p:cSld/p:spTree`, in
/// document order. The tree's own properties and extension list are not
/// shapes.
fn shape_tree_children(xml: &[u8], nested: bool) -> Result<Vec<Range<usize>>> {
    let mut reader = NsReader::from_reader(xml);
    let origin = ReaderOrigin::of(xml);
    let mut depth = 0usize;
    // Whether the open elements at depths 2 and 3 are `p:cSld` and its
    // `p:spTree`.
    let mut common_slide = false;
    let mut shape_tree = false;
    let mut open: Vec<(usize, usize, bool)> = Vec::new();
    let mut children = Vec::new();
    loop {
        let start = position(&reader, origin)?;
        let (namespace, event) = reader
            .read_resolved_event()
            .map_err(|error| Error::Xml(error.to_string()))?;
        let pml = is_presentation_namespace(&namespace);
        let end = position(&reader, origin)?;
        match event {
            Event::Start(element) => {
                depth += 1;
                if depth > MAX_XML_DEPTH {
                    return Err(Error::Limit {
                        kind: crate::opened::LimitKind::Codec(
                            crate::opened::CodecLimitKind::XmlDepth,
                        ),
                        observed: depth,
                        maximum: MAX_XML_DEPTH,
                    });
                }
                let local = element.local_name();
                match depth {
                    2 => common_slide = pml && local.as_ref() == b"cSld",
                    3 => shape_tree = common_slide && pml && local.as_ref() == b"spTree",
                    _ if (depth == 4 && shape_tree
                        || nested
                            && open
                                .last()
                                .is_some_and(|&(at, _, group)| group && at + 1 == depth))
                        && !is_tree_property(pml, local.as_ref()) =>
                    {
                        open.push((depth, children.len(), pml && local.as_ref() == b"grpSp"));
                        children.push(start..end);
                    },
                    _ => {},
                }
            },
            Event::Empty(element) => {
                if (depth == 3 && shape_tree
                    || nested
                        && open
                            .last()
                            .is_some_and(|&(at, _, group)| group && at == depth))
                    && !is_tree_property(pml, element.local_name().as_ref())
                {
                    children.push(start..end);
                }
            },
            Event::End(_) => {
                match depth {
                    2 => common_slide = false,
                    3 => shape_tree = false,
                    _ if open.last().is_some_and(|&(at, _, _)| at == depth) => {
                        if let Some((_, index, _)) = open.pop() {
                            children[index].end = end;
                        }
                    },
                    _ => {},
                }
                depth = depth
                    .checked_sub(1)
                    .ok_or_else(|| Error::Xml("unbalanced slide XML".to_owned()))?;
            },
            Event::Eof => break,
            _ => {},
        }
    }
    Ok(children)
}

/// `p:nvGrpSpPr`, `p:grpSpPr` and `p:extLst` of the shape tree.
fn is_tree_property(pml: bool, local: &[u8]) -> bool {
    pml && matches!(local, b"nvGrpSpPr" | b"grpSpPr" | b"extLst")
}

fn without(xml: &[u8], spans: &[Range<usize>]) -> Result<Vec<u8>> {
    let mut output = Vec::new();
    output
        .try_reserve_exact(xml.len())
        .map_err(|source| Error::Allocation {
            resource: "enclosed shape removal XML",
            source,
        })?;
    let mut cursor = 0usize;
    for span in spans {
        if span.start < cursor {
            return Err(refusal("removed shape-tree children overlap"));
        }
        output.extend_from_slice(span_bytes(xml, cursor..span.start)?);
        cursor = span.end;
    }
    output.extend_from_slice(span_bytes(xml, cursor..xml.len())?);
    Ok(output)
}

fn refusal(reason: &'static str) -> Error {
    Error::refused(
        litchi_core::edit::RefusalKind::UnsupportedContent,
        "remove_shape",
        reason,
    )
}

pub(crate) fn stage_enclosed_shape_removal_with_limits(
    xml: &[u8],
    key: crate::shape::Key<'_>,
    max_output_bytes: usize,
    shape_limits: crate::shape::Limits,
    reference: Option<&[u8]>,
) -> Result<(Option<Vec<u8>>, usize)> {
    let scene = crate::shape::Scene::read(xml, shape_limits)?;
    if !scene.is_rewritten() {
        return super::xml::stage_shape_removal_from(
            xml,
            key,
            max_output_bytes,
            shape_limits,
            reference,
        );
    }
    // The removed source span may itself contain a malformed binding.
    crate::namespace::reader::referenced_declarations(xml)?;
    let processed = scene.owner_xml();
    let (processed_span, removed, shape_count) = shape_removal_plan_in(&scene, processed, key)?;
    let nested = !scene.roots().any(|root| {
        root.common()
            .span()
            .and_then(|span| span.range(processed.len()))
            .is_ok_and(|span| span == processed_span)
    });
    let spans = source_spans(&scene, xml, nested)?;
    let span = spans
        .into_iter()
        .find(|(part, _)| *part == processed_span)
        .map(|(_, raw)| raw)
        .ok_or_else(|| refusal("the selected shape has no unique source span"))?;
    if xml.len() - span.len() > max_output_bytes {
        return Err(Error::Limit {
            kind: crate::opened::LimitKind::Codec(crate::opened::CodecLimitKind::XmlBytes),
            observed: xml.len() - span.len(),
            maximum: max_output_bytes,
        });
    }
    let candidate = super::group_bounds::remove_from(
        xml,
        &scene,
        std::slice::from_ref(&span),
        &removed,
        max_output_bytes,
        reference.map(|bytes| (bytes, shape_limits)),
    )?;
    let candidate =
        super::transaction::animation::remove_targets(xml, candidate, &removed, max_output_bytes)?;
    // The deleted source child must carry exactly the removed shapes: the
    // candidate's shapes are the source's shapes without them, in order.
    let published = crate::shape::Scene::read(&candidate, shape_limits)?;
    let mut retained = scene
        .iter()
        .filter(|shape| shape.id().is_none_or(|id| !removed.contains(&id)));
    for shape in published.iter() {
        if retained.next().map(|previous| previous.id()) != Some(shape.id()) {
            return Err(refusal(
                "removing the source shape does not remove exactly its processed shape",
            ));
        }
    }
    if retained.next().is_some() || published.len().checked_add(removed.len()) != Some(shape_count)
    {
        return Err(refusal(
            "removing the source shape does not remove exactly its processed shape",
        ));
    }
    Ok((Some(candidate), 1))
}

/// Corresponding whole-child spans in the processed and original trees.
pub(super) fn source_spans(
    scene: &crate::shape::Scene<'_>,
    xml: &[u8],
    nested: bool,
) -> Result<Vec<(Range<usize>, Range<usize>)>> {
    let processed = scene.owner_xml();
    let spans = shape_tree_children(processed, nested)?;
    let raw = shape_tree_children(xml, nested)?;
    let indices = if nested {
        scene.iter().collect::<Vec<_>>()
    } else {
        scene.roots().collect()
    };
    if raw.len() != spans.len() || indices.len() != spans.len() {
        return Err(refusal("markup compatibility changes the shape tree"));
    }
    for (shape, span) in indices.into_iter().zip(&spans) {
        if shape.common().span()?.range(processed.len())? != *span {
            return Err(refusal(
                "the processed drawing contains an unindexed shape-tree child",
            ));
        }
    }
    Ok(spans.into_iter().zip(raw).collect())
}

/// The shape identities of a scene.
fn identities(scene: &crate::shape::Scene<'_>) -> Result<BTreeSet<u32>> {
    let mut ids = BTreeSet::new();
    for shape in scene.iter() {
        let id = shape
            .id()
            .ok_or_else(|| refusal("shape removal requires identifiable shapes"))?;
        if !ids.insert(id) {
            return Err(refusal("shape removal requires unique shape identities"));
        }
    }
    Ok(ids)
}

/// Prove a pair of slide images where at least one encloses markup
/// compatibility in shape-tree children: the smaller image must be the
/// larger with whole top-level shape-tree children deleted, and nothing left
/// in it may target a removed shape. Returns `false` when neither image
/// encloses markup compatibility, so ordinary proofs apply.
///
/// # Errors
///
pub(crate) fn validate_enclosed_removal_pair_with_limits(
    before: &[u8],
    after: &[u8],
    operation: &'static str,
    shape_limits: crate::shape::Limits,
    transition_limits: crate::transition::Limits,
) -> Result<bool> {
    let before_mce = admit_source_with_limits(before, operation, shape_limits, transition_limits)?;
    let after_mce = admit_source_with_limits(after, operation, shape_limits, transition_limits)?;
    if before_mce == SlideMce::Plain && after_mce == SlideMce::Plain {
        return Ok(false);
    }
    if before_mce == SlideMce::ShapeTree || after_mce == SlideMce::ShapeTree {
        return Err(enclosed_edit_refusal(operation));
    }
    // Adding an explicit transform to a formerly implicit group can make
    // the part larger even though it contains fewer shapes.
    let before_scene = crate::shape::Scene::read(before, shape_limits)?;
    let after_scene = crate::shape::Scene::read(after, shape_limits)?;
    let (larger, smaller, complete, remaining) = match before_scene.len().cmp(&after_scene.len()) {
        std::cmp::Ordering::Greater => (before, after, before_scene, after_scene),
        std::cmp::Ordering::Less => (after, before, after_scene, before_scene),
        std::cmp::Ordering::Equal => return Err(enclosed_edit_refusal(operation)),
    };
    let larger_children = shape_tree_children(larger, false)?;
    let smaller_children = shape_tree_children(smaller, false)?;
    // Match the retained children in order by their exact bytes; the
    // unmatched children are the removed ones.
    let mut removed = Vec::new();
    let mut retained = smaller_children.iter().peekable();
    for child in &larger_children {
        let bytes = span_bytes(larger, child.clone())?;
        match retained.peek() {
            Some(next) if span_bytes(smaller, (*next).clone())? == bytes => {
                retained.next();
            },
            _ => removed.push(child.clone()),
        }
    }
    let larger_ids = identities(&complete)?;
    let smaller_ids = identities(&remaining)?;
    let gone: BTreeSet<u32> = larger_ids.difference(&smaller_ids).copied().collect();
    let matches = |bytes: Vec<u8>| {
        bytes == smaller
            || (memchr::memmem::find(larger, b"timing").is_some()
                && super::transaction::animation::remove(
                    larger,
                    &bytes,
                    &gone,
                    shape_limits.output_bytes(),
                )
                .is_ok_and(|xml| xml == smaller))
    };
    if retained.next().is_some() || removed.is_empty() || !matches(without(larger, &removed)?) {
        let spans = source_spans(&complete, larger, true)?;
        removed.clear();
        let mut end = 0;
        for (shape, (_, span)) in complete.iter().zip(spans) {
            if span.start >= end && shape.id().is_some_and(|id| !smaller_ids.contains(&id)) {
                end = span.end;
                removed.push(span);
            }
        }
        if removed.is_empty()
            || !matches(super::group_bounds::remove(
                larger,
                &complete,
                &removed,
                &gone,
                larger.len().saturating_add(smaller.len()),
            )?)
        {
            return Err(enclosed_edit_refusal(operation));
        }
    }
    if gone.is_empty() || !smaller_ids.is_subset(&larger_ids) {
        return Err(enclosed_edit_refusal(operation));
    }
    validate_shape_removal_dependencies(smaller, &gone)?;
    Ok(true)
}
