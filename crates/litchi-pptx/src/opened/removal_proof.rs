//! Lexical proof for reversible shape removal and group refitting, and canonical text-box additions.
use super::model::invalid;
use super::xml::{shape_tree_boundary, span_bytes, validate_shape_removal_dependencies};
use crate::{Error, Result};
use std::collections::BTreeSet;
use std::ops::Range;

pub(crate) struct NormalizedPair {
    pub(crate) before: Vec<u8>,
    pub(crate) after: Vec<u8>,
}

pub(crate) fn normalize_shape_removal_pair_with_limits(
    before: &[u8],
    after: &[u8],
    forward: bool,
    replacements: bool,
    shape_limits: crate::shape::Limits,
) -> Result<Option<NormalizedPair>> {
    let (complete, candidate) = if forward {
        (before, after)
    } else {
        (after, before)
    };
    let scene = crate::shape::Scene::read(complete, shape_limits)?;
    let next = crate::shape::Scene::read(candidate, shape_limits)?;
    if scene.is_rewritten() || next.is_rewritten() {
        return Ok(None);
    }
    let mut ids = BTreeSet::new();
    for value in [&scene, &next] {
        ids.clear();
        for shape in value.iter() {
            let Some(id) = shape.id() else {
                return Ok(None);
            };
            if !ids.insert(id) {
                return Ok(None);
            }
        }
    }
    // Keep the root sequences as values so that we can first match the
    // retained subsequence by identity and then peel off a canonical suffix.
    // The latter is needed when a removed highest root is replaced by the
    // source authoring path and therefore reuses its identity.
    let mut complete_roots = Vec::new();
    complete_roots
        .try_reserve_exact(scene.roots().count())
        .map_err(allocation)?;
    complete_roots.extend(scene.roots());
    let mut candidate_roots = Vec::new();
    candidate_roots
        .try_reserve_exact(next.roots().count())
        .map_err(allocation)?;
    candidate_roots.extend(next.roots());

    let mut retained_indices = Vec::new();
    retained_indices
        .try_reserve_exact(candidate_roots.len())
        .map_err(allocation)?;
    let mut complete_cursor = 0;
    for candidate_root in &candidate_roots {
        while complete_cursor < complete_roots.len()
            && complete_roots[complete_cursor].id() != candidate_root.id()
        {
            complete_cursor += 1;
        }
        if complete_cursor == complete_roots.len() {
            break;
        }
        retained_indices.push(complete_cursor);
        complete_cursor += 1;
    }

    // A candidate root with the same identity as an old root is normally a
    // retained root. If it is the boundary root and has exactly the fragment
    // emitted by the native text-box authoring path, classify it as an
    // authored suffix instead. This admits delete-and-append replacement
    // while keeping arbitrary metadata edits outside the proof.
    let mut retained_count = retained_indices.len();
    if replacements {
        let conformance = crate::media_parts::document_conformance(candidate)?;
        while retained_count > 0 {
            let candidate_root = candidate_roots[retained_count - 1];
            let complete_root = complete_roots[retained_indices[retained_count - 1]];
            if candidate_root.xml()? == complete_root.xml()? {
                break;
            }
            if canonical_text_box(candidate_root, conformance)?.is_none() {
                break;
            }
            retained_count -= 1;
            retained_indices.pop();
        }
    }

    let mut spans = Vec::new();
    spans
        .try_reserve_exact(scene.roots().count())
        .map_err(allocation)?;
    let mut retained_cursor = 0;
    for (index, root) in complete_roots.iter().enumerate() {
        if retained_indices.get(retained_cursor) == Some(&index) {
            retained_cursor += 1;
        } else {
            spans.push(root.common().span()?.range(complete.len())?);
        }
    }
    // A newly authored root may reuse the ID of a removed group child.
    // Its canonical bytes and identity floor are checked below. Only the
    // retained part of the candidate can prove a child survived.
    for root in &candidate_roots[retained_count..] {
        if let Some(id) = root.id() {
            ids.remove(&id);
        }
    }
    // A retained group may also have lost children. Use the outermost
    // missing spans so a removed group's descendants are stripped only once.
    let mut nested = Vec::new();
    let mut root_cursor = 0;
    let mut removed_end = 0;
    for shape in scene.iter() {
        let range = shape.common().span()?.range(complete.len())?;
        while spans
            .get(root_cursor)
            .is_some_and(|span| span.end <= range.start)
        {
            root_cursor += 1;
        }
        if range.start < removed_end
            || spans
                .get(root_cursor)
                .is_some_and(|span| span.start <= range.start && range.end <= span.end)
        {
            continue;
        }
        if shape.id().is_some_and(|id| !ids.contains(&id)) {
            removed_end = range.end;
            nested.push(range);
        }
    }
    if !nested.is_empty() {
        spans.extend(nested);
        spans.sort_unstable_by_key(|span| span.start);
    }
    if spans.is_empty() {
        return Ok(None);
    }
    drop(ids);
    validate_removal_source(complete, &scene)?;
    let mut removed_ids = BTreeSet::new();
    let mut range_index = 0;
    let mut retained_max = 0;
    for shape in scene.iter() {
        let Some(id) = shape.id() else {
            return Ok(None);
        };
        let range = shape.common().span()?.range(complete.len())?;
        while spans
            .get(range_index)
            .is_some_and(|removed| removed.end <= range.start)
        {
            range_index += 1;
        }
        if spans
            .get(range_index)
            .is_some_and(|removed| removed.start <= range.start && range.end <= removed.end)
        {
            removed_ids.insert(id);
        } else {
            retained_max = retained_max.max(id);
        }
    }
    let normalized_complete = match super::group_bounds::remove(
        complete,
        &scene,
        &spans,
        &removed_ids,
        shape_limits.output_bytes(),
    ) {
        Ok(xml) => xml,
        Err(Error::Refused(_)) => return Ok(None),
        Err(error) => return Err(error),
    };
    // Reproduce the timing deletion from the original tree alone. The
    // remaining bytes must still pass the ordinary pair comparison.
    let normalized_complete = if memchr::memmem::find(complete, b"timing").is_some()
        && let Ok(next) = super::transaction::animation::remove(
            complete,
            &normalized_complete,
            &removed_ids,
            shape_limits.output_bytes(),
        ) {
        next
    } else {
        normalized_complete
    };
    let Some(normalized_candidate) = strip_text_box_suffix(
        candidate,
        &candidate_roots[retained_count..],
        retained_max,
        None,
    )?
    else {
        return Ok(None);
    };

    // Check the real candidate, including the authored suffix. An unsafe
    // direction is not a proof; the caller may still prove its inverse.
    match validate_shape_removal_dependencies(candidate, &removed_ids) {
        Ok(()) => {},
        Err(Error::Refused(_)) => return Ok(None),
        Err(error) => return Err(error),
    }
    Ok(Some(if forward {
        NormalizedPair {
            before: normalized_complete,
            after: normalized_candidate,
        }
    } else {
        NormalizedPair {
            before: normalized_candidate,
            after: normalized_complete,
        }
    }))
}

/// A reversible removal must also be able to restore the entire source
/// tree, including identities outside the visible scene.
pub(super) fn validate_removal_source(xml: &[u8], scene: &crate::shape::Scene<'_>) -> Result<()> {
    if let Some(last) = scene.roots().last() {
        check_tree_order(xml, last.span()?.range(xml.len())?.end)?;
    }
    let mut ids = BTreeSet::new();
    let mut unique = true;
    super::transaction::visit_shape_ids(xml, |id| unique &= ids.insert(id), |_| {})?;
    if !unique {
        return Err(super::mixed::ambiguous(
            "shape removal would restore duplicate non-visual IDs",
        ));
    }
    Ok(())
}

pub(super) fn check_tree_order(
    xml: &[u8],
    end: usize,
) -> Result<(usize, usize, quick_xml::encoding::Decoder)> {
    let boundary = shape_tree_boundary(xml)?;
    if end > boundary.0 {
        return Err(invalid(
            "a shape follows the shape tree's p:extLst. Please regenerate the edit from the original presentation",
        ));
    }
    Ok(boundary)
}

#[derive(Clone, Copy, PartialEq, Eq)]
enum TextBoxEncoding {
    Current,
    Legacy,
}

/// Both plain append and remove-and-replace must prove the exact authored
/// suffix. For replacements, stripping the new boxes gives the surviving
/// identities and references against which the allocator ran.
pub(super) fn strip_text_box_suffix(
    candidate: &[u8],
    added: &[crate::shape::Shape<'_>],
    retained_max: u32,
    append_source: Option<&[u8]>,
) -> Result<Option<Vec<u8>>> {
    let Some(first) = added.first() else {
        return Ok(Some(strip_ranges(candidate, &[])?));
    };
    let conformance = crate::media_parts::document_conformance(candidate)?;
    let Some(encoding) = canonical_text_box(*first, conformance)? else {
        return Ok(None);
    };
    let legacy = encoding == TextBoxEncoding::Legacy;
    let mut span = first.span()?.range(candidate.len())?;
    let Some(first_id) = first.id() else {
        return Ok(None);
    };
    let mut last_id = first_id;
    // A replacement can remove an original or a temporary shape after
    // allocating its successors. Only pure appends require consecutive IDs.
    let consecutive = append_source.is_some();
    for shape in &added[1..] {
        let next = shape.span()?.range(candidate.len())?;
        let Some(id) = shape.id() else {
            return Ok(None);
        };
        if next.start != span.end
            || id <= last_id
            || (consecutive && last_id.checked_add(1) != Some(id))
            || canonical_text_box(*shape, conformance)? != Some(encoding)
        {
            return Ok(None);
        }
        span.end = next.end;
        last_id = id;
    }
    let boundary = check_tree_order(candidate, span.end)?.0;
    if span.end != boundary {
        return Ok(None);
    }
    if let Some(before) = append_source
        && before[shape_tree_boundary(before)?.0..] != candidate[boundary..]
    {
        return Ok(None);
    }
    let stripped = strip_ranges(candidate, &[span])?;
    let retained = append_source.unwrap_or(&stripped);
    let mut floor = retained_max.max(1);
    // A replacement can leave gaps, so compare actual IDs rather than
    // the interval containing them. A decoded reference must not acquire
    // a newly added target that the lexical reader could not see.
    let added_id = |id| {
        added
            .binary_search_by_key(&Some(id), |shape| shape.id())
            .is_ok()
    };
    let mut identities = BTreeSet::new();
    let mut collision = false;
    let mut referenced = false;
    let decoded_max = super::transaction::visit_shape_ids(
        retained,
        |id| {
            if legacy {
                collision |= !identities.insert(id) || added_id(id);
            } else {
                floor = floor.max(id);
            }
        },
        |id| referenced |= legacy && added_id(id),
    )?;
    if collision || referenced {
        return Ok(None);
    }
    let reference = if legacy {
        super::transaction::lexical_reference_max(retained)?
    } else {
        decoded_max
    };
    floor = floor.max(reference.unwrap_or(1));
    if first_id <= floor || (consecutive && floor.checked_add(1) != Some(first_id)) {
        return Ok(None);
    }
    Ok(Some(stripped))
}

fn canonical_text_box(
    shape: crate::shape::Shape<'_>,
    conformance: crate::media_parts::Conformance,
) -> Result<Option<TextBoxEncoding>> {
    let crate::shape::Shape::Auto(_) = shape else {
        return Ok(None);
    };
    let Some(id) = shape.id() else {
        return Ok(None);
    };
    if shape.placeholder().is_some() {
        return Ok(None);
    }
    let (Some(bounds), Some(text)) = (shape.bounds(), shape.text()) else {
        return Ok(None);
    };
    let xml = shape.xml()?;
    let preset = if shape.name() == Some(&format!("Text Box {id}")) {
        None
    } else if shape.name() == Some(&format!("Shape {id}")) {
        let marker = b"<a:prstGeom prst=\"";
        let Some(start) = memchr::memmem::find(xml, marker) else {
            return Ok(None);
        };
        let token = &xml[start + marker.len()..];
        let Some(end) = memchr::memchr(b'"', token) else {
            return Ok(None);
        };
        let Some(preset) = std::str::from_utf8(&token[..end])
            .ok()
            .and_then(|s| s.parse().ok())
        else {
            return Ok(None);
        };
        Some(preset)
    } else {
        return Ok(None);
    };
    let fragment = super::text_shape_fragment(
        preset,
        text,
        (bounds.x(), bounds.y(), bounds.width(), bounds.height()),
        id,
        conformance,
        super::Limits::default(),
    )?;
    if xml == fragment.as_bytes() {
        return Ok(Some(TextBoxEncoding::Current));
    }
    // Older durable patches used this exact start tag on the generated run.
    // Match the rest byte for byte in either direction, without normalizing
    // unrelated attributes or changing the writer.
    Ok(fragment
        .split_once("<a:t>")
        .is_some_and(|(prefix, suffix)| {
            xml.strip_prefix(prefix.as_bytes())
                .and_then(|tail| tail.strip_prefix(br#"<a:t xml:space="preserve">"#))
                == Some(suffix.as_bytes())
        })
        .then_some(TextBoxEncoding::Legacy))
}

fn strip_ranges(xml: &[u8], spans: &[Range<usize>]) -> Result<Vec<u8>> {
    let mut output = Vec::new();
    output.try_reserve_exact(xml.len()).map_err(allocation)?;
    let mut end = 0;
    for span in spans {
        output.extend_from_slice(span_bytes(xml, end..span.start)?);
        end = span.end;
    }
    output.extend_from_slice(span_bytes(xml, end..xml.len())?);
    Ok(output)
}

fn allocation(source: std::collections::TryReserveError) -> Error {
    Error::Allocation {
        resource: "source shape-removal proof",
        source,
    }
}
