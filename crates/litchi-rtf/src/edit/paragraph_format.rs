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
        let before = self.source.clone();
        super::ensure_changed_publication_allowed(&before)?;
        if before.paragraph_count() != 0 || paragraphs.is_empty() {
            return Err(Error::unsupported_source(
                "RTF body creation requires a blank document",
            ));
        }
        let count = paragraphs.len().saturating_add(runs.len());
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
            snapshot = edit.commit()?.into_package();
        }
        Ok(Commit::new(before, snapshot, count, Vec::new()))
    }
}

pub(super) fn layout_controls(
    raw: crate::types::Paragraph,
    before: super::ParagraphLayout,
    after: super::ParagraphLayout,
) -> Result<(Vec<PropertyChange>, crate::types::Paragraph), Error> {
    let mut expected = raw;
    let mut changes = Vec::new();
    let number = |name: &str, value: i32| format!("\\{name}{value}").into_bytes();
    if before.space_before() != after.space_before() {
        expected.spacing.before = after.space_before();
        changes.push(PropertyChange {
            property: Property::SpaceBefore,
            control: number("sb", after.space_before()),
        });
    }
    if before.space_after() != after.space_after() {
        expected.spacing.after = after.space_after();
        changes.push(PropertyChange {
            property: Property::SpaceAfter,
            control: number("sa", after.space_after()),
        });
    }
    let logical = raw.logical_indentation;
    // A logical indent in effect is written with the physical one, so the
    // two agree whichever a reader applies last.
    if before.left_indent() != after.left_indent() {
        expected.indentation.left = after.left_indent();
        let mut control = number("li", after.left_indent());
        if logical.start.is_some() {
            expected.logical_indentation.start = Some(after.left_indent());
            control.extend_from_slice(&number("lin", after.left_indent()));
        }
        changes.push(PropertyChange {
            property: Property::LeftIndent,
            control,
        });
    }
    if before.right_indent() != after.right_indent() {
        expected.indentation.right = after.right_indent();
        let mut control = number("ri", after.right_indent());
        if logical.end.is_some() {
            expected.logical_indentation.end = Some(after.right_indent());
            control.extend_from_slice(&number("rin", after.right_indent()));
        }
        changes.push(PropertyChange {
            property: Property::RightIndent,
            control,
        });
    }
    if before.first_line_indent() != after.first_line_indent() {
        expected.indentation.first_line = after.first_line_indent();
        changes.push(PropertyChange {
            property: Property::FirstLineIndent,
            control: number("fi", after.first_line_indent()),
        });
    }
    let toggles = [
        (
            Property::KeepTogether,
            before.keep_together(),
            after.keep_together(),
            br"\keep".as_slice(),
        ),
        (
            Property::KeepWithNext,
            before.keep_with_next(),
            after.keep_with_next(),
            br"\keepn".as_slice(),
        ),
        (
            Property::PageBreakBefore,
            before.page_break_before(),
            after.page_break_before(),
            br"\pagebb".as_slice(),
        ),
    ];
    for (property, old, new, control) in toggles {
        if old != new {
            changes.push(PropertyChange {
                property,
                control: if new { control.to_vec() } else { Vec::new() },
            });
        }
    }
    expected.keep_together = after.keep_together();
    expected.keep_next = after.keep_with_next();
    expected.page_break_before = after.page_break_before();
    if before.widow_control != after.widow_control {
        expected.widow_control = after.widow_control;
        changes.push(PropertyChange {
            property: Property::Widow,
            control: if after.widow_control {
                br"\widctlpar".to_vec()
            } else {
                br"\nowidctlpar".to_vec()
            },
        });
    }
    if before.outline_level != after.outline_level {
        expected.outline_level = after.outline_level;
        changes.push(PropertyChange {
            property: Property::OutlineLevel,
            control: after
                .outline_level
                .map_or_else(Vec::new, |level| number("outlinelevel", i32::from(level))),
        });
    }
    if before.automatic_before != after.automatic_before {
        expected.spacing_policy.automatic_before = after.automatic_before;
        changes.push(PropertyChange {
            property: Property::AutoBefore,
            control: number("sbauto", i32::from(after.automatic_before)),
        });
    }
    if before.automatic_after != after.automatic_after {
        expected.spacing_policy.automatic_after = after.automatic_after;
        changes.push(PropertyChange {
            property: Property::AutoAfter,
            control: number("saauto", i32::from(after.automatic_after)),
        });
    }
    if before.contextual_spacing != after.contextual_spacing {
        expected.spacing_policy.contextual_spacing = after.contextual_spacing;
        changes.push(PropertyChange {
            property: Property::Contextual,
            control: if after.contextual_spacing {
                br"\contextualspace".to_vec()
            } else {
                Vec::new()
            },
        });
    }
    if before.frame() != after.frame() {
        if raw.drop_cap.is_some() {
            return Err(Error::unsupported_source(
                "the paragraph's frame carries a drop cap",
            ));
        }
        expected.frame = after.frame();
        let mut control = Vec::new();
        if let Some(frame) = after.frame() {
            crate::write::Writer::new(&mut control)
                .write_paragraph_frame(frame, None)
                .map_err(|error| Error::Write(error.to_string()))?;
        }
        changes.push(PropertyChange {
            property: Property::Frame,
            control,
        });
    }
    Ok((changes, expected))
}
