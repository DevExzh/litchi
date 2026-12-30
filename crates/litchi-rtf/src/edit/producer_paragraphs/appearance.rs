//! Scope paragraph changes to the text and its mark. Adjacent paragraphs
//! still inherit the original controls outside the new group.

use super::{Error, Package, Slot, controls, style, verify};
use crate::edit::{
    self, BoundedVec, Commit, Edit, ParagraphLayout, ParagraphLayoutPatch, RunFormatPatch,
};
use crate::types::Paragraph;
use crate::write::Writer;
use litchi_core::Position;

/// Interpretation of the RTF line spacing magnitude.
#[derive(Clone, Copy, Debug, PartialEq, Eq)]
pub enum LineRule {
    /// Exact height in twips.
    Exact,
    /// Minimum height in twips.
    AtLeast,
    /// Multiples of a line, in 240ths.
    Multiple,
}

/// Paragraph properties applied after resolving a stylesheet entry.
#[derive(Default)]
pub struct ParagraphAppearance {
    /// Local style id. An inner None detaches the style while retaining direct formatting.
    pub style: Option<Option<u16>>,
    /// List override and level, or an explicit request to detach the list.
    pub numbering: Option<Option<(i32, u8)>>,
    /// Use the selected list level's left and first-line indents on a new binding.
    pub use_level_indent: bool,
    /// Explicit alignment override.
    pub alignment: Option<crate::Alignment>,
    /// Explicit spacing, indent and pagination overrides.
    pub layout: ParagraphLayoutPatch,
    /// Complete replacement of direct paragraph shading.
    pub shading: Option<crate::Shading>,
    /// Set or clear the background without changing a pattern.
    pub fill: Option<Option<u16>>,
    /// Border overrides in top, left, bottom, right, between and bar order.
    pub borders: [Option<crate::Border>; 6],
    /// Custom tab stops, in declaration order.
    pub tabs: Option<Box<crate::TabStops>>,
    /// Set or clear paragraph direction.
    pub direction: Option<Option<crate::TextDirection>>,
    /// Line magnitude and whether it is in 240ths of a line. Zero clears it.
    pub line: Option<(i32, bool)>,
    /// Interpretation of the magnitude, preserving it when supplied alone.
    pub rule: Option<LineRule>,
}

impl ParagraphAppearance {
    pub(in crate::edit) fn style_controls(
        &self,
        source: &Package,
        p: &mut Paragraph,
    ) -> Result<Vec<u8>, Error> {
        let (after, _) = self.apply(source, p, None)?;
        // A stylesheet reset would declare every paragraph default locally
        // and cut off inheritance. The editor replaces these controls in place.
        if p.tab_stops != after.tab_stops {
            p.tab_stops = Default::default();
        }
        if p.borders != after.borders {
            p.borders = Default::default();
        }
        if p.shading != after.shading {
            p.shading = Default::default();
        }
        if after.direction.is_none() {
            p.direction = None;
        }
        if after.list_override.is_none() {
            p.list_override = None;
            p.list_level = None;
        }
        if !after.spacing_policy.contextual_spacing {
            p.spacing_policy.contextual_spacing = false;
        }
        let mut resets = Vec::new();
        self.layout
            .style_resets(ParagraphLayout::from_raw(p), &mut resets);
        if self.alignment == Some(crate::Alignment::Left) && p.alignment == crate::Alignment::Left {
            resets.extend_from_slice(br"\ql");
        }
        if !resets.is_empty() {
            resets.push(b' ');
        }
        if after == *p {
            return Ok(resets);
        }
        let scope = super::scope::Scope {
            active: Default::default(),
            at: 0,
            close: None,
            list_text: Vec::new(),
        };
        resets.extend(controls::controls(
            source,
            &scope,
            p,
            &after,
            source.limits().max_input_bytes(),
        )?);
        *p = after;
        Ok(resets)
    }

    pub(in crate::edit) fn has_appearance(&self) -> bool {
        self.style.is_some()
            || self.numbering.is_some()
            || self.shading.is_some()
            || self.fill.is_some()
            || self.line.is_some()
            || self.rule.is_some()
            || self.tabs.is_some()
            || self.direction.is_some()
            || self.borders.iter().any(Option::is_some)
    }

    pub(in crate::edit) fn apply(
        &self,
        source: &Package,
        original: &Paragraph,
        existing: Option<crate::text::Paragraph<'_>>,
    ) -> Result<(Paragraph, style::Characters), Error> {
        let mut p = *original;
        let mut run = style::Characters::default();
        if let Some(style) = self.style
            && style != p.paragraph_style
        {
            if let Some(id) = style {
                run = style::apply(source, id, &mut p, existing)?;
            }
            p.paragraph_style = style;
        }
        let before = ParagraphLayout::from_raw(&p);
        let mut after = before;
        if let Some(binding) = self.numbering {
            let doc = source.model();
            let at = |(id, level)| {
                doc.list_override_table()
                    .get(id)
                    .and_then(|entry| doc.list_table().get(entry.list_id))
                    .and_then(|list| list.get_level(level))
            };
            let current = p
                .list_override
                .filter(|n| *n > 0)
                .map(|id| (id, p.list_level.unwrap_or(0)));
            let selected = binding
                .map(|key| {
                    at(key).filter(|_| key.1 <= 8).ok_or_else(|| {
                        Error::unsupported_source("the list does not define that RTF level")
                    })
                })
                .transpose()?;
            if current != binding {
                if self.use_level_indent || binding.is_none() {
                    // Word repeats both level indents on the paragraph. Only
                    // replace values that still match the previous level.
                    let old = current.and_then(at);
                    let inherit = |value, previous: Option<i32>, next: Option<i32>| {
                        (value == 0 || previous == Some(value))
                            .then_some(next.unwrap_or(0))
                            .filter(|n| (-31680..=31680).contains(n))
                    };
                    let mut patch = ParagraphLayoutPatch::new();
                    if p.logical_indentation
                        .start
                        .is_none_or(|start| start == before.left_indent())
                        && let Some(left) = inherit(
                            before.left_indent(),
                            old.and_then(|l| l.left_indent),
                            selected.and_then(|l| l.left_indent),
                        )
                    {
                        patch = patch.with_left_indent(left);
                    }
                    if let Some(first) = inherit(
                        before.first_line_indent(),
                        old.and_then(|l| l.first_line_indent),
                        selected.and_then(|l| l.first_line_indent),
                    ) {
                        patch = patch.with_first_line_indent(first);
                    }
                    patch.apply(&mut after);
                    if super::check_layout_change(&p, before, after).is_err() {
                        // Keep mirrored and character-unit indents intact.
                        after = before;
                    }
                }
                p.list_override = binding.map(|(id, _)| id);
                p.list_level = binding.map(|(_, level)| level);
            }
        }
        self.layout.apply(&mut after);
        super::check_layout_change(&p, before, after)?;
        if before != after {
            (_, p) = edit::paragraph_format::layout_controls(p, before, after)?;
        }
        if let Some(a) = self.alignment {
            p.alignment = a;
        }
        let same_color = |a: Option<u16>, b: Option<u16>| {
            a == b
                || a.zip(b).is_some_and(|(a, b)| {
                    source
                        .colors()
                        .at(usize::from(a))
                        .is_some_and(|c| Some(c) == source.colors().at(usize::from(b)))
                })
        };
        if let Some(shading) = self.shading {
            if self.fill.is_some() {
                return Err(Error::unsupported_operation(
                    "shading and fill both set the paragraph background",
                ));
            }
            if shading.pattern != p.shading.pattern
                || shading.amount.unwrap_or(0) != p.shading.amount.unwrap_or(0)
                || !same_color(shading.background_color, p.shading.background_color)
                || !same_color(shading.foreground_color, p.shading.foreground_color)
                || shading.is_present() != p.shading.is_present()
            {
                p.shading = shading;
            }
        }
        if let Some(fill) = self.fill
            && !same_color(p.shading.background_color, fill)
        {
            p.shading.background_color = fill;
        }
        if self.line.is_some() || self.rule.is_some() {
            let old = p.spacing;
            let (magnitude, multiple) = self.line.unwrap_or_else(|| {
                (
                    if old.line == 0 {
                        240
                    } else {
                        old.line.saturating_abs()
                    },
                    old.line_multiple,
                )
            });
            if !(0..=31680).contains(&magnitude)
                || self.line.is_some()
                    && self.rule.is_some_and(|rule| {
                        magnitude == 0 || (rule == LineRule::Multiple) != multiple
                    })
            {
                return Err(Error::unsupported_operation(
                    "inconsistent RTF line spacing and rule",
                ));
            }
            let rule = self.rule.unwrap_or(if multiple {
                LineRule::Multiple
            } else if old.line > 0 && !old.line_multiple {
                LineRule::AtLeast
            } else {
                LineRule::Exact
            });
            p.spacing.line = if rule == LineRule::Exact {
                -magnitude
            } else {
                magnitude
            };
            p.spacing.line_multiple = rule == LineRule::Multiple;
        }
        if let Some(tabs) = self.tabs.as_deref() {
            let mut sorted = p.tab_stops;
            sorted.sort_by_position();
            if sorted != *tabs {
                p.tab_stops = *tabs;
            }
        }
        if let Some(direction) = self.direction {
            p.direction = direction;
        }
        for (current, update) in controls::sides_mut(&mut p).into_iter().zip(self.borders) {
            let Some(new) = update else {
                continue;
            };
            if new.style != current.style
                || new.width != current.width
                || new.space != current.space
                || !same_color(Some(current.color_ref), Some(new.color_ref))
            {
                *current = new;
            }
        }
        Ok((p, run))
    }
}

pub(in crate::edit) fn write_controls(
    out: &mut BoundedVec,
    p: &Paragraph,
    run: RunFormatPatch,
    source: &Package,
) -> Result<(), Error> {
    Writer::new(&mut *out)
        .shared()
        .write_paragraph_properties(p)
        .map_err(|e| out.map_io_error(e))?;
    if !p.widow_control && source.model().document_widow_control {
        out.append(br"\nowidctlpar")?;
    }
    out.append(b" ")?;
    out.append(&edit::encoded_run_format_controls(run, source.limits())?)
}

impl Edit {
    /// Apply one style and its explicit overrides to selected body paragraphs.
    ///
    /// # Errors
    /// Refuses overlapping targets, ambiguous source boundaries, unsupported
    /// character overrides and any change to surrounding content.
    pub fn commit_paragraph_appearance(
        self,
        positions: &[Position],
        patch: &ParagraphAppearance,
    ) -> Result<Commit, Error> {
        self.commit_paragraph_appearances(positions, std::slice::from_ref(patch))
    }

    /// Edit ordered paragraphs with one shared patch or one patch per target.
    ///
    /// # Errors
    /// Refuses mismatched lengths and the same cases as
    /// [Self::commit_paragraph_appearance].
    pub fn commit_paragraph_appearances(
        self,
        positions: &[Position],
        patches: &[ParagraphAppearance],
    ) -> Result<Commit, Error> {
        if self.framed() {
            return self
                .edit_frame(&mut |edit| edit.commit_paragraph_appearances(positions, patches));
        }
        if patches.len() != 1 && patches.len() != positions.len() {
            return Err(Error::unsupported_operation(
                "expected one RTF patch per paragraph",
            ));
        }
        if !self.operations.is_empty()
            || !self.marks.is_empty()
            || positions.is_empty()
            || !positions.is_sorted_by(|a, b| a < b)
        {
            return Err(Error::unsupported_operation(
                "expected distinct ordered RTF paragraph targets on a fresh edit",
            ));
        }
        self.ensure_operation_room_for(positions.len())?;
        let source = self.source;
        let attributed = |index, error: Error| {
            if patches.len() > 1 {
                error.at_update(index)
            } else {
                error
            }
        };
        let mut selected = positions.iter().enumerate().peekable();
        let mut changes = Vec::new();
        for (i, paragraph) in source.body().paragraphs().enumerate() {
            let Some((index, _)) = selected.next_if(|(_, p)| p.get() == i) else {
                continue;
            };
            let patch = patches
                .get(index)
                .or_else(|| patches.first())
                .ok_or(Error::Internal("missing RTF paragraph patch"))?;
            let original = paragraph.format().raw();
            let (next, run) = patch
                .apply(&source, original, Some(paragraph))
                .map_err(|e| attributed(index, e))?;
            if next != *original {
                changes.push((i, next, run, index));
            }
        }
        if let Some((_, position)) = selected.next() {
            return Err(Error::ParagraphOutOfRange {
                position: position.get(),
                count: source.paragraph_count(),
            });
        }
        if changes.is_empty() {
            return Ok(Commit::new(
                source.clone(),
                source,
                positions.len(),
                Vec::new(),
            ));
        }
        edit::ensure_changed_publication_allowed(&source)?;
        let bytes = source
            .source_bytes()
            .ok_or(Error::unsupported_source("missing RTF source"))?;
        let view = super::syntax(bytes);
        let input = view.as_ref();
        let arena = super::Bump::new();
        let mut lexer = super::Lexer::new_with_limits(input, &arena, source.limits())
            .for_document(source.options().leniency_value());
        let (tokens, spans) = lexer.tokenize_with_spans()?;
        let ranges =
            super::segment_tokens(&source, input, super::Cut::Inline, &tokens, &spans)?.ranges;
        let paragraphs: Vec<_> = source.body().paragraphs().collect();
        let run_map = if changes
            .iter()
            .any(|(_, _, effect, _)| !effect.new.is_empty())
        {
            edit::mapped_run_sources(&source, None).ok()
        } else {
            None
        };
        let mut order: Vec<_> = (0..source.paragraph_count()).map(Slot::Source).collect();
        let mut inserts = Vec::new();
        let mut room = source
            .limits()
            .max_input_bytes()
            .saturating_sub(bytes.len());
        let mut history = super::scope::History::default();
        let mut pending = changes.iter().peekable();
        let mut renumbered = super::labels::counters(&source, input);
        for (index, para) in paragraphs.iter().enumerate() {
            let original = para.format().raw();
            let change = pending.next_if(|(i, _, _, _)| *i == index);
            let continued = original
                .list_override
                .is_some_and(|id| renumbered.get(&id).is_some_and(|c| c.dirty));
            if change.is_none() && !continued {
                continue;
            }
            let range = ranges
                .get(index)
                .ok_or(Error::unsupported_source("missing RTF paragraph boundary"))?;
            let at = |e| {
                if let Some((_, _, _, item)) = change {
                    attributed(*item, e)
                } else {
                    e
                }
            };
            let scope = history
                .locate(bytes, &tokens, &spans, range.clone())
                .map_err(at)?;
            let Some((i, p, run, _)) = change else {
                for marker in scope.list_text {
                    inserts.push((marker, Vec::new()));
                }
                continue;
            };
            if original.legacy_numbering.is_some() {
                return Err(at(Error::unsupported_source(
                    "RTF paragraph uses legacy numbering (\\pn)",
                )));
            }
            let changed =
                (original.list_override, original.list_level) != (p.list_override, p.list_level);
            if changed {
                for id in [original.list_override, p.list_override]
                    .into_iter()
                    .flatten()
                {
                    if let Some(counter) = renumbered.get_mut(&id) {
                        counter.dirty = true;
                    }
                }
            }
            let mut prefix = controls::controls(&source, &scope, original, p, room).map_err(at)?;
            room = room.saturating_sub(prefix.len() + 1);
            let mark = scope.close;
            let first_insert = inserts.len();
            if run.new.is_empty() {
                inserts.push((scope.at..scope.at, prefix));
            } else if let Some(map) = &run_map
                && !para.is_empty()
            {
                inserts.push((scope.at..scope.at, prefix));
                let offset = map.partition_point(|r| r.paragraph < *i);
                for (j, text) in para.runs().enumerate() {
                    let pos = map
                        .get(offset + j)
                        .filter(|r| r.paragraph == *i && r.run == j)
                        .ok_or(Error::unsupported_source("missing RTF style run"))?
                        .source
                        .start;
                    let effect = run.for_text(text.format().raw());
                    let data = edit::encoded_run_format_controls(effect, source.limits())?;
                    if data.len() > room {
                        return Err(Error::unsupported_source(
                            "RTF style controls exceed the document size limit",
                        ));
                    }
                    room -= data.len();
                    inserts.push((pos..pos, data));
                }
            } else {
                let effect = para
                    .runs()
                    .next()
                    .map_or(run.new, |r| run.for_text(r.format().raw()));
                prefix.extend(edit::encoded_run_format_controls(effect, source.limits())?);
                inserts.push((scope.at..scope.at, prefix));
            }
            // The marker is a fallback for readers that do not understand
            // list overrides. It can precede or follow the paragraph reset.
            if changed || continued {
                for marker in scope.list_text {
                    let at = inserts
                        .get(first_insert..)
                        .unwrap_or_default()
                        .partition_point(|(span, _)| span.start <= marker.start);
                    inserts.insert(first_insert + at, (marker, Vec::new()));
                }
            }
            if let Some(end) = mark {
                inserts.push((end..end, b"}".to_vec()));
            }
            *order
                .get_mut(*i)
                .ok_or(Error::Internal("missing RTF paragraph"))? = Slot::Styled(*i, p, run);
        }
        let output = edit::splice_body_ranges(bytes, &inserts, source.limits())?;
        let snapshot = Package::from_bytes_with_options(&output, source.options())?;
        verify(&source, &snapshot, &order, None)?;
        Ok(Commit::new(source, snapshot, positions.len(), Vec::new()))
    }
}

// A list binding can put \li and \fi inside a group that overrides the
// outer paragraph controls. Reuse the list writer to reach that scope.
pub(super) fn list_indent_override(
    source: &Package,
    position: usize,
    expected: &Paragraph,
    changes: &[super::PropertyChange],
) -> Option<Package> {
    use super::Property;
    expected.list_override?;
    let mut layout = ParagraphLayoutPatch::new();
    for change in changes {
        layout = match change.property {
            Property::LeftIndent => layout.with_left_indent(expected.indentation.left),
            Property::FirstLineIndent => {
                layout.with_first_line_indent(expected.indentation.first_line)
            },
            _ => return None,
        };
    }
    let patch = ParagraphAppearance {
        layout,
        ..Default::default()
    };
    source
        .edit()
        .commit_paragraph_appearance(&[Position::new(position)], &patch)
        .ok()
        .map(Commit::into_package)
}
