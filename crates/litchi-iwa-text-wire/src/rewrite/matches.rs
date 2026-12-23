//! Validate literal replacements and map storage attributes to their new positions.

use super::{
    BorrowedIndexEntry, EntryKind, PreparedStorageRewrite, Range, RawFieldPolicy, RawFields,
    RewriteBehavior, RewriteError, RewriteLimits, RewriteResult, StorageRewrite,
    StorageRewriteExecutionLimits, StorageRewritePrepareReport, TABLE_ENTRY_FIELD, TextPlan,
    TextPreflight, adjust_index, arithmetic, checked_add, checked_mul, enforce_limit,
    insertion_anchor, inspect_index_entry, invalid, invalid_owned, preflight_rewrite_work,
    preflight_root_text, preflight_source_work, selected_text_equals,
    storage_execution_requirements, text_lengths, text_projection_source, text_storage_codec,
    utf16_to_utf8, validate_and_plan_root,
};

/// Rewrite a selection while preserving the runs between literal matches.
/// The matches are ordered UTF-16 ranges relative to the original selection.
/// Each match receives the same replacement, with gaps copied verbatim.
///
/// # Errors
///
/// As for [`prepare_storage_text_matches`].
pub fn rewrite_storage_text_matches(
    source: &[u8],
    range: Range<usize>,
    replacement: &str,
    behavior: RewriteBehavior,
    limits: RewriteLimits,
    matches: &[Range<usize>],
) -> RewriteResult<StorageRewrite> {
    let prepared =
        prepare_storage_text_matches(source, range, replacement, behavior, limits, matches)?;
    let requirements = prepared.execution_requirements();
    prepared.execute(StorageRewriteExecutionLimits {
        max_output_bytes: requirements.output_bytes,
        max_retained_elements: requirements.retained_elements,
        max_retained_bytes: requirements.retained_bytes,
        max_peak_scratch_bytes: requirements.peak_scratch_bytes,
        max_allocations: requirements.allocations,
        max_work: requirements.work,
    })
}

/// Plan [`rewrite_storage_text_matches`]. An empty match list requests
/// ordinary single-selection semantics.
///
/// # Errors
///
/// As for [`crate::prepare_storage_text_rewrite_with_behavior`]. Also rejects
/// inconsistent offsets or a match in a smart field.
pub fn prepare_storage_text_matches<'source, 'replacement>(
    source: &'source [u8],
    range: Range<usize>,
    replacement: &'replacement str,
    behavior: RewriteBehavior,
    limits: RewriteLimits,
    matches: &'replacement [Range<usize>],
) -> RewriteResult<PreparedStorageRewrite<'source, 'replacement>> {
    let text_preflight = preflight_root_text(source, limits)?;
    let (text, offsets) =
        decode_text_plan(source, &range, replacement, text_preflight, limits, matches)?;
    let root =
        validate_and_plan_root(source, &range, text, replacement, behavior, limits, offsets)?;
    let prepare_work =
        preflight_source_work(source.len(), text_preflight, root.tree_bytes, limits)?;
    let work = preflight_rewrite_work(
        source.len(),
        text_preflight,
        text,
        replacement,
        &root,
        prepare_work,
        limits,
    )?;
    let prepare_report = StorageRewritePrepareReport {
        input_bytes: source.len(),
        output_bytes: root.output_len,
        fields: root.fields,
        work: prepare_work,
        max_depth: root.max_depth,
        table_entries: root.table_entries,
        references: root.reference_occurrences,
        text_bytes: text_preflight.text_bytes,
        text_units: text_preflight.utf16_len,
        fragments: text_preflight.fragments,
        has_unknown_wire_fields: root.has_unknown_wire_fields,
    };
    let requirements = storage_execution_requirements(&root, work)?;
    Ok(PreparedStorageRewrite {
        source,
        range,
        offsets,
        replacement,
        text,
        root,
        limits,
        prepare_report,
        requirements,
    })
}

// Each ordered attribute table walks the matches once. Offsets are
// relative to the enclosing selection, which may itself start in a section.
#[derive(Clone, Copy)]
pub(super) struct Offsets<'a> {
    pub(super) remaining: &'a [Range<usize>],
    width: Option<usize>,
    removed: usize,
    added: usize,
    consumed: usize,
}

impl<'a> Offsets<'a> {
    fn new(range: &Range<usize>, units: usize, matches: &'a [Range<usize>]) -> RewriteResult<Self> {
        let mut previous = 0;
        let mut gaps = range.len();
        for span in matches {
            if span.is_empty() || span.start < previous || span.end > range.len() {
                return Err(invalid("invalid text match offsets"));
            }
            previous = span.end;
            gaps -= span.len();
        }
        let width = if matches.is_empty() {
            None
        } else {
            let inserted = units
                .checked_sub(gaps)
                .filter(|n| n.is_multiple_of(matches.len()))
                .ok_or_else(|| invalid("inconsistent replacement length"))?;
            Some(inserted / matches.len())
        };
        Ok(Self {
            remaining: matches,
            width,
            removed: 0,
            added: 0,
            consumed: 0,
        })
    }

    // Overlapping ranges are not runs. A range wholly inside a copied
    // gap moves with the gap and retains its length.
    pub(super) fn annotation(
        &mut self,
        start: u32,
        length: u32,
        range: &Range<usize>,
        units: usize,
    ) -> RewriteResult<Option<u32>> {
        let Some(width) = self.width else {
            return super::adjust_native_range(start, length, range, units);
        };
        let at = start as usize;
        if at < self.consumed {
            return Err(RewriteError::ProtectedObject("annotation"));
        }
        while let Some((span, rest)) = self.remaining.split_first() {
            if range.start + span.start >= at + length as usize {
                break;
            }
            if range.start + span.end > at {
                return Err(RewriteError::ProtectedObject("annotation"));
            }
            self.consumed = range.start + span.end;
            self.removed += span.len();
            self.added += width;
            self.remaining = rest;
        }
        u32::try_from(at - self.removed + self.added)
            .map(Some)
            .map_err(|_| arithmetic("adjusted annotation position"))
    }

    pub(super) fn adjust(
        &mut self,
        entry: BorrowedIndexEntry<'_>,
        range: &Range<usize>,
        units: usize,
        retain_start: bool,
        tail: &[u8],
        limits: RewriteLimits,
    ) -> RewriteResult<Option<u32>> {
        let index = entry.index;
        let Some(width) = self.width else {
            return adjust_index(index, range, units, retain_start);
        };
        let mut at = index as usize;
        while let Some((span, rest)) = self.remaining.split_first() {
            let start = range.start + span.start;
            let end = range.start + span.end;
            if at < start || (at == start && width != 0) {
                break;
            }
            if at < end {
                // A match takes its first run's style. Restore the final
                // run at the new end, unless a later boundary supersedes it.
                if !retain_start && (at != start || entry.object.is_some()) {
                    return Err(RewriteError::ProtectedObject("text object"));
                }
                // For a deletion, an empty boundary at the left must
                // yield to the surviving object at the right edge.
                let mut fields = RawFields::new(tail, limits)?;
                while let Some(field) = fields.next()? {
                    if field.number() == TABLE_ENTRY_FIELD {
                        let entry = field.canonical_payload(2, "TSWP table entry")?;
                        let next = inspect_index_entry(entry, EntryKind::Para, limits)?.index;
                        if !retain_start && (next as usize) < end {
                            return Err(RewriteError::ProtectedObject("text object"));
                        }
                        if next as usize <= end {
                            return Ok(None);
                        }
                        break;
                    }
                }
                at = end;
            }
            self.removed += span.len();
            self.added += width;
            self.remaining = rest;
        }
        u32::try_from(at - self.removed + self.added)
            .map(Some)
            .map_err(|_| arithmetic("adjusted match position"))
    }
}

fn reserved(value: Result<char, std::char::DecodeUtf16Error>) -> bool {
    matches!(value, Err(_) | Ok('\u{fffc}' | '\u{e}' | '\u{4}'))
}

pub(super) fn decode_text_plan<'m>(
    source: &[u8],
    range: &Range<usize>,
    replacement: &str,
    preflight: TextPreflight,
    limits: RewriteLimits,
    matches: &'m [Range<usize>],
) -> RewriteResult<(TextPlan, Offsets<'m>)> {
    let element_memory = checked_mul(
        preflight.fragments,
        size_of::<&str>(),
        "Buffa fragment metadata",
    )?;
    let options =
        text_storage_codec::DecodeOptions::new(limits.max_message_bytes(), 0, element_memory, 1);
    let projection_source = text_projection_source(source, preflight.has_groups, limits)?;
    let view = text_storage_codec::decode_storage_text(projection_source.as_ref(), options)
        .map_err(|error| RewriteError::Projection(error.to_string()))?;
    if view.len() != preflight.fragments {
        return Err(invalid_owned(format!(
            "Buffa returned {} fragments after raw preflight counted {}",
            view.len(),
            preflight.fragments
        )));
    }
    let (before_utf16_len, observed_text_bytes) =
        text_lengths(view.fragments(), limits.max_text_bytes())?;
    if observed_text_bytes != preflight.text_bytes {
        return Err(invalid("Buffa text length disagrees with raw preflight"));
    }
    if before_utf16_len != preflight.utf16_len {
        return Err(invalid("Buffa UTF-16 length disagrees with raw preflight"));
    }
    if range.start > range.end {
        return Err(RewriteError::ReversedRange {
            start: range.start,
            end: range.end,
        });
    }
    if range.end > before_utf16_len {
        return Err(RewriteError::RangeOutOfBounds {
            index: range.end,
            length: before_utf16_len,
        });
    }
    let start_byte = utf16_to_utf8(view.fragments(), range.start)?;
    let end_byte = utf16_to_utf8(view.fragments(), range.end)?;
    let replacement_units = replacement.encode_utf16().count();
    let removed_units = range
        .end
        .checked_sub(range.start)
        .ok_or_else(|| arithmetic("removed UTF-16 length"))?;
    let after_utf16_len = before_utf16_len
        .checked_sub(removed_units)
        .and_then(|length| length.checked_add(replacement_units))
        .ok_or_else(|| arithmetic("rewritten UTF-16 length"))?;
    let _after_u32 = u32::try_from(after_utf16_len)
        .map_err(|_error| arithmetic("rewritten UTF-16 u32 length"))?;
    let removed_bytes = end_byte
        .checked_sub(start_byte)
        .ok_or_else(|| arithmetic("removed UTF-8 bytes"))?;
    let result_bytes = preflight
        .text_bytes
        .checked_sub(removed_bytes)
        .and_then(|length| length.checked_add(replacement.len()))
        .ok_or_else(|| arithmetic("rewritten UTF-8 length"))?;
    enforce_limit("text bytes", result_bytes, limits.max_text_bytes())?;
    let no_op = selected_text_equals(
        view.fragments(),
        start_byte,
        end_byte,
        replacement.as_bytes(),
    );
    let anchor_fragment = if no_op {
        None
    } else {
        insertion_anchor(view.fragments(), start_byte, preflight.fragments)
    };
    let offsets = Offsets::new(range, replacement_units, matches)?;
    if let Some(width) = offsets.width {
        // Verify the unchanged gaps and all scalar boundaries before
        // trusting caller-supplied positions to move native attributes.
        let mut before = view
            .fragments()
            .flat_map(str::encode_utf16)
            .skip(range.start)
            .take(range.len());
        let mut after = replacement.encode_utf16();
        let mut previous = 0;
        let mut first = None;
        for span in matches {
            let gap = span.start - previous;
            if !before.by_ref().take(gap).eq(after.by_ref().take(gap)) {
                return Err(invalid("changed text between matches"));
            }
            let inserted = after.clone().take(width);
            if !inserted
                .clone()
                .eq(first.get_or_insert_with(|| inserted.clone()).clone())
                || char::decode_utf16(before.by_ref().take(span.len())).any(reserved)
                || char::decode_utf16(after.by_ref().take(width)).any(reserved)
            {
                return Err(invalid("invalid match or replacement boundaries"));
            }
            previous = span.end;
        }
        if !before.eq(after) {
            return Err(invalid("changed text after the last match"));
        }
    }
    Ok((
        TextPlan {
            before_utf16_len,
            after_utf16_len,
            start_byte,
            end_byte,
            replacement_units,
            result_bytes,
            anchor_fragment,
            no_op,
        },
        offsets,
    ))
}

pub(super) fn validate_normalized_source(
    table: &[u8],
    limits: RewriteLimits,
    origin: usize,
    mut matches: &[Range<usize>],
) -> RewriteResult<()> {
    let mut ordinal = 0usize;
    let mut first_index = None;
    let mut linked = false;
    let mut first_has_object = false;
    let mut first_object_ordinal = None;
    let mut fields = RawFields::new(table, limits)?;
    while let Some(field) = fields.next()? {
        if field.number() != TABLE_ENTRY_FIELD {
            continue;
        }
        let entry = inspect_index_entry(
            field.canonical_payload(2, "ranged object table entry")?,
            EntryKind::Object,
            limits,
        )?;
        // A smart field covers the text from its object-bearing entry
        // until the next entry. A link entirely in a copied gap survives.
        let boundary = entry.index as usize;
        while let Some((span, rest)) = matches.split_first() {
            if origin + span.start >= boundary {
                break;
            }
            if linked || (origin + span.end > boundary && entry.object.is_some()) {
                return Err(RewriteError::SmartField);
            }
            matches = rest;
        }
        linked = entry.object.is_some();
        if ordinal == 0 {
            first_index = Some(entry.index);
            first_has_object = entry.object.is_some();
        }
        if first_object_ordinal.is_none() && entry.object.is_some() {
            first_object_ordinal = Some(ordinal);
        }
        ordinal = checked_add(ordinal, 1, "ranged object entry ordinal")?;
    }
    if linked && !matches.is_empty() {
        return Err(RewriteError::SmartField);
    }
    let Some(required_first_object_ordinal) = first_object_ordinal else {
        return Err(invalid(
            "ranged object table has no object-bearing entry and cannot be safely rewritten",
        ));
    };
    let normalized = match required_first_object_ordinal {
        0 => first_has_object && first_index == Some(0),
        1 => !first_has_object && first_index == Some(0),
        _ => false,
    };
    if !normalized {
        return Err(invalid(
            "ranged object table is not normalized; refusing global normalization",
        ));
    }
    Ok(())
}

impl StorageRewrite {
    /// Return the rewritten payload and obsolete character-style references.
    /// A plain splice must preserve all references. A literal replacement
    /// may consume entire character runs, but every other field must retain
    /// its ordered references. Only identifiers absent from the entire
    /// result can be pruned from the archive header.
    #[must_use]
    pub fn into_text_edit(self) -> Option<(Vec<u8>, Vec<u64>)> {
        if !self.styles_only
            && (!self.removed_object_references_by_field.is_empty()
                || self.object_reference_occurrences_before
                    != self.object_reference_occurrences_after)
        {
            return None;
        }
        Some((self.bytes, self.removed_object_references))
    }
}
