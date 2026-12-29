//! Splice link operands and result runs at their original parser locations.

use super::{Error, Package, Splices, refused, source_text};
use crate::edit::{
    Commit, RunFormatPatch, RunTables, byte_offsets, destination_splice,
    encoded_run_format_controls, ensure_changed_publication_allowed, same_source_runs, slot,
};
use crate::field::quoted_field_operand as quote;
use crate::model::provenance::{LinkFormat, LinkPart, LinkSpan};
use std::borrow::Cow;
use std::ops::Range;

impl LinkFormat {
    fn patch(self) -> RunFormatPatch {
        let mut p = RunFormatPatch::new();
        p.color = self.color.and_then(slot);
        p.font = self.font.and_then(slot);
        p.size = self.size;
        p.underline = self.underline;
        if let Some(b) = self.bold {
            p = p.with_bold(b);
        }
        if let Some(i) = self.italic {
            p = p.with_italic(i);
        }
        p
    }
}

impl Package {
    fn link_spans(&self, index: usize) -> &[LinkSpan] {
        let all = &self.model().text_provenance().links;
        let from = all.partition_point(|s| usize::from(s.field) < index);
        let tail = all.get(from..).unwrap_or_default();
        tail.get(..tail.partition_point(|s| usize::from(s.field) == index))
            .unwrap_or_default()
    }

    fn link_ranges(&self, index: usize) -> &[crate::model::provenance::LinkRange] {
        let all = &self.model().text_provenance().link_ranges;
        let start = all.partition_point(|r| usize::from(r.field) < index);
        let tail = all.get(start..).unwrap_or_default();
        tail.get(..tail.partition_point(|r| usize::from(r.field) == index))
            .unwrap_or_default()
    }

    /// UTF-8 ranges and hidden flags for hyperlink runs with explicit
    /// visibility or a hidden field opening. Other runs inherit the opening.
    pub fn hyperlink_visibility(
        &self,
        index: usize,
    ) -> impl Iterator<Item = (Range<usize>, bool)> + '_ {
        self.link_ranges(index)
            .iter()
            .filter(|r| !r.bytes.is_empty())
            .map(|r| (r.bytes.start as usize..r.bytes.end as usize, r.hidden))
    }

    /// Displayed label, excluding hidden runs but retaining revision text.
    #[must_use]
    pub fn hyperlink_label(&self, index: usize) -> Option<Cow<'_, str>> {
        self.label(index, false)
    }

    /// Displayed label suitable for replay without tracked-change markup.
    pub fn hyperlink_replay_text(&self, index: usize) -> Option<Cow<'_, str>> {
        self.label(index, true)
    }

    fn label(&self, index: usize, replay: bool) -> Option<Cow<'_, str>> {
        let field = self.fields().get(index)?;
        let mut omit = self
            .link_ranges(index)
            .iter()
            .filter(|r| r.hidden || replay && r.deleted)
            .peekable();
        if omit.peek().is_none() {
            return Some(field.hyperlink_text());
        }
        let mut text = String::new();
        let mut at = 0;
        for (pos, drawing) in field
            .result_events
            .iter()
            .filter_map(|event| field.hyperlink_drawing(*event))
            .chain(std::iter::once((field.result.len(), "")))
        {
            while let Some(r) = omit.next_if(|r| r.bytes.start as usize <= pos) {
                if replay && r.deleted && !field.result_events.is_empty() {
                    // A drawing at a deletion boundary cannot be flattened safely.
                    return None;
                }
                if at < r.bytes.start as usize {
                    text.push_str(field.result.get(at..r.bytes.start as usize)?);
                }
                at = r.bytes.end as usize;
            }
            if at < pos {
                text.push_str(field.result.get(at..pos)?);
                at = pos;
            }
            text.push_str(drawing);
        }
        Some(Cow::Owned(text))
    }

    /// Character properties of just the runs kept by [Self::hyperlink_replay_text].
    pub fn hyperlink_replay_formats(
        &self,
        index: usize,
    ) -> impl Iterator<Item = RunFormatPatch> + '_ {
        self.link_formats(index, false)
    }

    /// Character properties of each displayed run of a hyperlink, by field index.
    pub fn hyperlink_formats(&self, index: usize) -> impl Iterator<Item = RunFormatPatch> + '_ {
        self.link_formats(index, true)
    }

    fn link_formats(
        &self,
        index: usize,
        keep_deleted: bool,
    ) -> impl Iterator<Item = RunFormatPatch> + '_ {
        self.link_spans(index)
            .iter()
            .filter_map(move |s| match s.part {
                LinkPart::Text(f) if keep_deleted || !f.deleted => Some(f.patch()),
                _ => None,
            })
    }
}

impl RunTables {
    /// Update selected body links, preserving unrelated switches and field groups.
    ///
    /// # Errors
    /// Returns an error for unavailable source positions or failed readback.
    pub fn commit_hyperlinks(
        self,
        indices: &[usize],
        url: Option<&str>,
        location: Option<&str>,
        text: Option<&str>,
        format: RunFormatPatch,
    ) -> Result<Commit, Error> {
        let source = self.source.clone();
        let (_, view) = source_text(&source)?;
        let mut edits = Vec::new();
        for &i in indices {
            let field = source.fields().get(i).ok_or_else(refused)?;
            let link = field.hyperlink().ok_or_else(refused)?;
            let spans = source.link_spans(i);
            if spans.is_empty() || field.owner != crate::FieldOwner::Body {
                return Err(refused());
            }
            let addr = url.filter(|u| Some(*u) != link.external_target());
            let local = location.filter(|l| Some(*l) != link.bookmark());
            if addr.is_some()
                || local.is_some()
                || spans
                    .iter()
                    .any(|s| matches!(s.part, LinkPart::Cache { stale: true }))
            {
                let code = &field.instruction;
                instruction(&view, code, spans, &targets(code, addr, local)?, &mut edits)?;
            }
            let replace = text.filter(|t| Some(*t) != source.hyperlink_label(i).as_deref());
            if (!format.is_empty() || replace.is_some())
                && (!spans.iter().any(|s| matches!(s.part, LinkPart::Text(_)))
                    || !field.result_events.is_empty()
                        && (replace.is_some()
                            || source.hyperlink_formats(i).any(|f| format.changes(f))))
            {
                return Err(refused());
            }
            // Keep new controls local so a following destination cannot
            // inherit the label edit (for example, a note without \plain).
            let isolate = spans
                .iter()
                .any(|s| matches!(s.part, LinkPart::Destination));
            let mut first = true;
            for span in spans {
                let LinkPart::Text(f) = span.part else {
                    continue;
                };
                let range = span.bytes.clone();
                let patch = RunFormatPatch::changed_from(f.patch(), format);
                if let Some(value) = replace {
                    let mut bytes = Vec::new();
                    if first {
                        bytes = encoded_run_format_controls(patch, source.limits())?;
                        if range.is_empty() || isolate && !patch.is_empty() {
                            bytes.insert(0, b'{');
                        }
                        destination_splice::encode_text(value, false, &mut bytes)?;
                        if range.is_empty() || isolate && !patch.is_empty() {
                            bytes.push(b'}');
                        }
                    }
                    edits.push((range, bytes));
                } else if !patch.is_empty() {
                    let mut controls = encoded_run_format_controls(patch, source.limits())?;
                    if isolate {
                        controls.insert(0, b'{');
                    }
                    edits.push((range.start..range.start, controls));
                    if isolate {
                        edits.push((range.end..range.end, vec![b'}']));
                    }
                }
                first = false;
            }
        }
        if edits.is_empty() {
            return Ok(Commit::new(
                source.clone(),
                source,
                indices.len(),
                Vec::new(),
            ));
        }
        ensure_changed_publication_allowed(&source)?;
        if matches!(view, Cow::Owned(_)) {
            byte_offsets(
                &view,
                &mut edits
                    .iter_mut()
                    .flat_map(|(range, _)| [&mut range.start, &mut range.end]),
            )?;
        }
        let next = self.splice(edits)?;
        if source.text() != next.text()
            || !same_source_runs(&source, &next)
            || source.fields().len() != next.fields().len()
        {
            return Err(refused());
        }
        for &i in indices {
            let old = source.fields().get(i).ok_or_else(refused)?;
            let new = next.fields().get(i).ok_or_else(refused)?;
            let original = old.hyperlink().ok_or_else(refused)?;
            let link = new.hyperlink().ok_or_else(refused)?;
            if url.or(original.external_target()) != link.external_target()
                || location.or(original.bookmark()) != link.bookmark()
                || original.screen_tip() != link.screen_tip()
                || original.target_frame() != link.target_frame()
                || text.map_or_else(
                    || old.result != new.result,
                    |t| Some(t) != next.hyperlink_label(i).as_deref(),
                )
                || (!format.is_empty()
                    && (new.result.is_empty()
                        || next.hyperlink_formats(i).next().is_none()
                        || next.hyperlink_formats(i).any(|f| format.changes(f))))
            {
                return Err(refused());
            }
        }
        Ok(Commit::new(source, next, indices.len(), Vec::new()))
    }
}

/// The operands keep their positions even when grouped or split across lines.
fn targets(
    code: &str,
    url: Option<&str>,
    location: Option<&str>,
) -> Result<Vec<(Range<usize>, String)>, Error> {
    let [address, local] = crate::field::link_operands(code).ok_or_else(refused)?;
    let mut edits = Vec::new();
    for (value, range, prefix) in [(url, address, " "), (location, local, r" \l ")] {
        if let Some(value) = value {
            let quoted = quote(value);
            let operand = if range.is_empty() {
                format!("{prefix}{quoted}")
            } else {
                quoted
            };
            edits.push((range, operand));
        }
    }
    let size = edits
        .iter()
        .fold(code.len(), |n, (r, operand)| n - r.len() + operand.len());
    if size > crate::field::MAX_INSTRUCTION_LEN {
        return Err(Error::unsupported_source(
            "this instruction exceeds the RTF field length limit",
        ));
    }
    edits.sort_by_key(|(r, _)| r.start);
    Ok(edits)
}

/// Replace only spans carrying edited operands. In a plain ASCII span even
/// the exact spelling of the prefix and suffix survives.
fn instruction(
    input: &str,
    code: &str,
    parts: &[LinkSpan],
    edits: &[(Range<usize>, String)],
    out: &mut Splices,
) -> Result<(), Error> {
    for span in parts {
        let range = span.bytes.clone();
        let LinkPart::Instruction(offset) = &span.part else {
            if matches!(span.part, LinkPart::Cache { .. }) {
                // Word regenerates this secondary copy from the updated field code.
                out.push((range, Vec::new()));
            }
            continue;
        };
        let offset = usize::from(*offset.start())..usize::from(*offset.end()) + 1;
        let original = code.get(offset.clone()).ok_or_else(refused)?;
        let mut piece = Cow::Borrowed(original);
        for (r, value) in edits.iter().rev() {
            if r.end <= offset.start
                || r.start >= offset.end && !(r.is_empty() && r.end == offset.end)
            {
                continue;
            }
            let start = r.start.saturating_sub(offset.start);
            let end = r.end.min(offset.end) - offset.start;
            let replacement = if r.start >= offset.start {
                value.as_str()
            } else {
                ""
            };
            if input.get(range.clone()) == Some(original) {
                let mut bytes = Vec::new();
                destination_splice::encode_text(replacement, false, &mut bytes)?;
                out.push((range.start + start..range.start + end, bytes));
            } else {
                piece.to_mut().replace_range(start..end, replacement);
            }
        }
        if original != piece {
            let mut bytes = Vec::new();
            destination_splice::encode_text(&piece, false, &mut bytes)?;
            out.push((range, bytes));
        }
    }
    Ok(())
}
