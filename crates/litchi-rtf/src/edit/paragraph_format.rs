//! RTF paragraph formatting controls shared by individual edits and bulk replay.

use super::producer_paragraphs::{Property, PropertyChange, appearance};
use super::{Commit, Error, Package};

#[inline(never)]
pub(super) fn default_paragraph(source: &Package) -> crate::types::Paragraph {
    crate::types::Paragraph {
        widow_control: source.model().document_widow_control,
        ..crate::types::Paragraph::default()
    }
}

pub(super) fn paragraph_start(
    group: &mut super::BoundedVec,
    source: &Package,
    alignment: Option<crate::Alignment>,
    layout: super::ParagraphLayoutPatch,
) -> Result<super::ParagraphLayout, Error> {
    group.append(br"{\pard\plain\uc1")?;
    let default = default_paragraph(source);
    let before = super::ParagraphLayout::from_raw(&default);
    let mut after = before;
    layout.apply(&mut after);
    let (changes, _) = layout_controls(default, before, after)?;
    for change in changes {
        group.append(&change.control)?;
    }
    group.append(b" ")?;
    if alignment.is_some() {
        super::write_alignment(group, alignment)?;
    }
    Ok(after)
}

// A replayed run belongs beside the preceding run group, not inside it.
// Use the same paragraph axis as the table writer, which excludes cells
// and the empty marks that delimit tables.
pub(super) fn replay_end(
    source: &Package,
    index: usize,
    empty: bool,
) -> Option<(usize, Option<std::ops::Range<usize>>)> {
    let input = std::str::from_utf8(source.source_bytes()?).ok()?;
    let ranges = super::producer_paragraphs::paragraph_ranges(source, input).ok()?;
    if ranges.len() != source.paragraph_count() {
        return None;
    }
    let range = ranges.get(index)?;
    let paragraph = input.get(range.clone())?;
    if !paragraph.starts_with(r"{\pard\plain\uc1") {
        return None;
    }
    let prefix = paragraph.trim_end().strip_suffix(r"\par}")?;
    // A standalone empty paragraph immediately after a table needed an
    // extra mark. Retire just that generated marker with its first run.
    let separator = if empty
        && input.get(..range.start)?.ends_with(r"\row {\pard\par }")
        && source
            .model()
            .text_provenance()
            .table_starts
            .iter()
            .any(|t| t.body == Some(index) && t.separator.is_some())
    {
        Some(range.start - br"{\pard\par }".len()..range.start)
    } else {
        None
    };
    Some((range.start + prefix.len(), separator))
}

impl super::RunTables {
    /// Populate a new document with formatted paragraphs and runs.
    /// Insertions use the boundaries of the initially empty paragraphs.
    ///
    /// # Errors
    /// Refuses a nonempty source, invalid boundaries, limits or a readback mismatch.
    pub fn commit_body(
        self,
        paragraphs: &[(Option<crate::Alignment>, super::ParagraphLayoutPatch)],
        runs: &[super::RunTextInsertion],
        options: super::EditOptions,
    ) -> Result<Commit, Error> {
        self.commit_body_with_appearance(paragraphs, runs, &[], options)
    }

    /// Populate an empty body with optional direct formatting indexed in paragraph order.
    ///
    /// # Errors
    /// Refuses inconsistent formatting, invalid positions and failed readback.
    pub fn commit_body_with_appearance(
        self,
        paragraphs: &[(Option<crate::Alignment>, super::ParagraphLayoutPatch)],
        runs: &[super::RunTextInsertion],
        overrides: &[(usize, super::ParagraphAppearance)],
        options: super::EditOptions,
    ) -> Result<Commit, Error> {
        self.commit_body_with_tables(
            paragraphs,
            runs,
            overrides,
            options,
            super::BodyTables::default(),
        )
    }

    /// Populate a blank body with formatted text and interleaved tables.
    ///
    /// # Errors
    /// Refuses invalid table positions and the same inconsistencies as
    /// [Self::commit_body_with_appearance].
    pub fn commit_body_with_tables(
        self,
        paragraphs: &[(Option<crate::Alignment>, super::ParagraphLayoutPatch)],
        runs: &[super::RunTextInsertion],
        overrides: &[(usize, super::ParagraphAppearance)],
        options: super::EditOptions,
        tables: super::BodyTables,
    ) -> Result<Commit, Error> {
        let before = self.source.clone();
        super::ensure_changed_publication_allowed(&before)?;
        if before.paragraph_count() != 0 || (paragraphs.is_empty() && tables.is_empty()) {
            return Err(Error::unsupported_source(
                "RTF body creation requires a blank document",
            ));
        }
        let count = paragraphs
            .len()
            .saturating_add(runs.len())
            .saturating_add(tables.len());
        before
            .edit_with_options(options)
            .ensure_operation_room_for(count)?;
        let source = if self.is_empty() {
            before.clone()
        } else {
            self.extend()?
        };
        let bytes = source
            .source_bytes()
            .ok_or(Error::unsupported_source("missing RTF source"))?;
        let at =
            super::ordinary_paragraph_body_source_span(bytes, source.text(), source.options())?
                .start;
        let mut body = super::BoundedVec::new(source.limits().max_input_bytes());
        let mut expected = Vec::with_capacity(paragraphs.len());
        let mut marks = Vec::with_capacity(paragraphs.len());
        let mut extras = overrides.iter().peekable();
        let default = default_paragraph(&source);
        for (i, &(align, layout)) in paragraphs.iter().enumerate() {
            if let Some((_, patch)) = extras.next_if(|(n, _)| *n == i) {
                if patch.style.is_some() || patch.alignment != align || patch.layout != layout {
                    return Err(Error::unsupported_operation(
                        "inconsistent RTF paragraph overrides",
                    ));
                }
                let (p, run) = patch.apply(&source, &default, None)?;
                body.append(br"{\pard\plain\uc1")?;
                appearance::write_controls(&mut body, &p, run.new, &source)?;
                expected.push(super::ParagraphLayout::from_raw(&p));
            } else {
                expected.push(paragraph_start(&mut body, &source, align, layout)?);
            }
            // The individual paragraph editor leaves an empty run group
            // before the mark, even when a later command supplies the text.
            body.append(b"{}")?;
            marks.push(at + body.bytes.len());
            body.append(br"\par}")?;
        }
        if extras.next().is_some() {
            return Err(Error::unsupported_operation(
                "expected ordered RTF paragraph overrides",
            ));
        }
        let output = super::splice_body(bytes, at..at, &body.bytes, source.limits())?;
        let mut snapshot = Package::from_bytes_with_options(&output, source.options())?;
        if snapshot.paragraph_count() != paragraphs.len()
            || snapshot
                .body()
                .paragraphs()
                .zip(paragraphs)
                .zip(expected)
                .any(|((p, (align, _)), layout)| {
                    !p.is_empty()
                        || p.format().layout() != layout
                        || align.is_some_and(|a| a != p.format().alignment())
                })
        {
            return Err(Error::unsupported_source(
                "inserted RTF paragraph layout failed readback",
            ));
        }
        let mut paragraphs = snapshot.body().paragraphs().enumerate();
        for (index, patch) in overrides {
            let (p, _) = patch.apply(&source, &default, None)?;
            if paragraphs
                .find(|(i, _)| i == index)
                .is_none_or(|(_, actual)| *actual.format().raw() != p)
            {
                return Err(Error::unsupported_source(
                    "inserted RTF paragraph properties failed readback",
                ));
            }
        }
        if !runs.is_empty() {
            let mut edit = snapshot.edit_with_options(options);
            edit.insert_body_runs(runs)?;
            snapshot =
                super::commit_body_run_insertions(edit, runs.len(), Some(&marks))?.into_package();
        }
        if !tables.is_empty() {
            snapshot = tables.insert(&snapshot, at)?;
        }
        Ok(Commit::new(before, snapshot, count, Vec::new()))
    }
}

pub(super) fn layout_controls(
    raw: crate::types::Paragraph,
    before: super::ParagraphLayout,
    after: super::ParagraphLayout,
) -> Result<(Vec<PropertyChange>, crate::types::Paragraph), Error> {
    use Property::*;
    use std::io::Write as _;
    let mut expected = raw;
    after.apply_to(&mut expected);
    let mut changes = Vec::new();
    // The names used to find a property are also its spelling on output.
    // Keep the insertion order stable for newly formatted paragraphs.
    for (property, old, new) in [
        (SpaceBefore, before.space_before(), after.space_before()),
        (SpaceAfter, before.space_after(), after.space_after()),
        (LeftIndent, before.left_indent(), after.left_indent()),
        (RightIndent, before.right_indent(), after.right_indent()),
        (
            FirstLineIndent,
            before.first_line_indent(),
            after.first_line_indent(),
        ),
        (
            KeepTogether,
            before.keep_together().into(),
            after.keep_together().into(),
        ),
        (
            KeepWithNext,
            before.keep_with_next().into(),
            after.keep_with_next().into(),
        ),
        (
            PageBreakBefore,
            before.page_break_before().into(),
            after.page_break_before().into(),
        ),
        (
            Widow,
            before.widow_control.into(),
            after.widow_control.into(),
        ),
        (
            OutlineLevel,
            before.outline_level.map_or(-1, i32::from),
            after.outline_level.map_or(-1, i32::from),
        ),
        (
            AutoBefore,
            before.automatic_before.into(),
            after.automatic_before.into(),
        ),
        (
            AutoAfter,
            before.automatic_after.into(),
            after.automatic_after.into(),
        ),
        (
            Contextual,
            before.contextual_spacing.into(),
            after.contextual_spacing.into(),
        ),
    ] {
        if old == new {
            continue;
        }
        let mut control = Vec::new();
        let name = |i| {
            property
                .names()
                .get(i)
                .copied()
                .ok_or(Error::Internal("missing RTF paragraph property control"))
        };
        let toggle = matches!(
            property,
            KeepTogether | KeepWithNext | PageBreakBefore | Contextual
        );
        if !(toggle && new == 0 || property == OutlineLevel && new < 0) {
            control.push(b'\\');
            control.extend_from_slice(name(usize::from(property == Widow && new == 0))?);
            if !toggle && property != Widow {
                let _ = write!(control, "{new}");
            }
            // Keep physical and logical indents in agreement.
            let logical = &mut expected.logical_indentation;
            let slot = match property {
                LeftIndent => logical.start.as_mut(),
                RightIndent => logical.end.as_mut(),
                _ => None,
            };
            if let Some(slot) = slot {
                *slot = new;
                control.push(b'\\');
                control.extend_from_slice(name(1)?);
                let _ = write!(control, "{new}");
            }
        }
        changes.push(PropertyChange { property, control });
    }
    if before.frame() != after.frame() {
        if raw.drop_cap.is_some() {
            return Err(Error::unsupported_source(
                "the paragraph's frame carries a drop cap",
            ));
        }
        let mut control = Vec::new();
        if let Some(frame) = after.frame() {
            crate::write::Writer::new(&mut control)
                .write_paragraph_frame(frame, None)
                .map_err(|error| Error::Write(error.to_string()))?;
        }
        changes.push(PropertyChange {
            property: Frame,
            control,
        });
    }
    Ok((changes, expected))
}
