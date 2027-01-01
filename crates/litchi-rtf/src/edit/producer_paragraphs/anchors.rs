//! Keep inline destinations between the same text slots as in Word.

use super::{Error, Package, SegmentPlan, control_name, removal};
use crate::edit::{
    Refusal, RefusalKind, RunFormatPatch, encoded_run_text_replacement, mapped_run_sources,
    splice_body_ranges,
};

#[derive(Default)]
pub(super) struct Anchors {
    pub(super) numbered_note: bool,
    // Group starts are source offsets, even for destinations with no body text.
    first_object: Option<usize>,
    groups: Vec<(usize, &'static str)>,
    pub(super) crossed: usize,
}

const CUSTOM_NOTE: &str =
    "keep the custom note mark in the new paragraph text or edit the runs beside it separately";

impl Anchors {
    pub(super) fn group(&mut self, offset: usize, after: &[u8]) {
        let after = after.trim_ascii_start();
        let name = control_name(after.strip_prefix(br"\*").unwrap_or(after));
        let reason = match name {
            b"pict" | b"shppict" | b"nonshppict" => {
                "cannot isolate text around the picture, set the runs on each side separately"
            },
            b"mmath" | b"mmathPara" | b"moMath" | b"moMathPara" => {
                "cannot isolate text around the equation, set the runs on each side separately"
            },
            b"field" => {
                "cannot isolate text around the field, set the runs on each side separately"
            },
            b"bkmkstart" | b"bkmkend" => {
                "cannot isolate bookmarked text, set the runs beside the bookmark separately"
            },
            b"footnote" if !self.numbered_note => CUSTOM_NOTE,
            b"footnote" => {
                "cannot isolate text around the note reference, set the runs on each side separately"
            },
            b"annotation" | b"atnid" => {
                "cannot isolate text around the comment, set the runs on each side separately"
            },
            b"object" | b"shp" | b"shpgrp" | b"do" => {
                "cannot isolate text around the drawing or embedded object, set the runs on each side separately"
            },
            _ => return,
        };
        if !matches!(name, b"bkmkstart" | b"bkmkend") {
            self.first_object.get_or_insert(self.groups.len());
        }
        self.groups.push((offset, reason));
    }

    pub(super) fn has_object(&self) -> bool {
        self.first_object.is_some()
    }

    pub(super) fn crosses_object(&self) -> bool {
        self.first_object.is_some_and(|index| index < self.crossed)
    }

    pub(super) fn text(&mut self) {
        self.crossed = self.groups.len();
        self.numbered_note = false;
    }

    fn refusal(reason: &'static str) -> Error {
        Error::Refused(Refusal::new(
            RefusalKind::UnsupportedProperty,
            "text",
            reason,
        ))
    }

    // Only text tokens are replaced. A run's enclosing controls, including
    // controls unknown to the reader, stay in their original byte ranges.
    pub(super) fn replace(
        &self,
        source: &Package,
        paragraph: usize,
        plan: &SegmentPlan,
        mut text: &str,
    ) -> Result<Vec<u8>, Error> {
        let groups = self
            .groups
            .get(..self.crossed)
            .ok_or(Error::PatchConflict)?;
        let reason = groups
            .get(self.first_object.unwrap_or(0))
            .or_else(|| groups.first())
            .ok_or(Error::PatchConflict)?
            .1;
        let blocked = || Self::refusal(reason);
        let paragraph_runs = source
            .body()
            .paragraphs()
            .nth(paragraph)
            .ok_or_else(blocked)?
            .runs();
        let last_visible = paragraph_runs
            .clone()
            .enumerate()
            .filter(|(_, run)| !super::run_hidden(source, *run))
            .map(|(i, _)| i)
            .last();
        // For literal text, the segment scanner has already found every
        // span. Prove the entire sequence matches before skipping the
        // document-wide map, which also handles escapes and fallback bytes.
        let bytes = source.source_bytes().ok_or(Error::PatchConflict)?;
        let literal = !plan.has_entry
            && paragraph_runs
                .clone()
                .map(|r| Some(r.text().as_bytes()))
                .eq(plan.deletions.iter().map(|span| {
                    bytes
                        .get(span.clone())
                        .filter(|raw| !raw.starts_with(b"\\"))
                }));
        let map = if literal {
            Vec::new()
        } else {
            mapped_run_sources(source, None).map_err(|error| match error {
                Error::Refused(_) => blocked(),
                _ => error,
            })?
        };
        // Word includes a literal custom mark in the paragraph text.
        // Preserve its original run and the note destination as one unit.
        let mut custom = groups
            .iter()
            .filter(|m| m.1 == CUSTOM_NOTE)
            .map(|m| {
                let end = plan.deletions.partition_point(|s| s.end <= m.0);
                plan.deletions.get(end.checked_sub(1)?)
            })
            .peekable();
        let mut slots = map.iter().filter(|r| r.paragraph == paragraph).peekable();
        let mut runs = paragraph_runs.enumerate();
        let mut marks = groups.iter().peekable();
        let mut changes = Vec::new();
        let mut unchanged_until = 0;
        for span in &plan.deletions {
            if span.start < unchanged_until {
                continue;
            }
            let mut data = Vec::new();
            let range = if literal {
                Some(span)
            } else if let Some(slot) = slots.next_if(|r| span.contains(&r.source.start)) {
                slot.protection.check(true).map_err(|_| blocked())?;
                Some(&slot.source)
            } else {
                None
            };
            if let Some(range) = range {
                while marks.next_if(|m| m.0 < range.start).is_some() {}
                if let Some(mark) = marks.peek().filter(|m| m.0 < range.end) {
                    return Err(Self::refusal(mark.1));
                }
                let (index, run) = runs.next().ok_or_else(blocked)?;
                // Count Unicode scalars as DOCX does. The final slot takes the rest.
                let end = if custom.peek() == Some(&Some(range)) {
                    if !text.starts_with(run.text()) {
                        return Err(Self::refusal(CUSTOM_NOTE));
                    }
                    custom.next();
                    run.text().len()
                } else if super::run_hidden(source, run) {
                    0
                } else if Some(index) == last_visible {
                    text.len()
                } else {
                    text.char_indices()
                        .nth(run.text().chars().count())
                        .map_or(text.len(), |(at, _)| at)
                };
                let (part, rest) = text.split_at(end);
                text = rest;
                if part == run.text() {
                    unchanged_until = range.end;
                    continue;
                }
                data = encoded_run_text_replacement(part, RunFormatPatch::new(), source.limits())?;
            }
            changes.push((span.clone(), data));
        }
        if custom.next().is_some() {
            return Err(Self::refusal(CUSTOM_NOTE));
        }
        if slots.next().is_some() || !text.is_empty() {
            return Err(blocked());
        }
        splice_body_ranges(bytes, &changes, source.limits())
    }
}

// Removing a note or live field also removes the cache owned by a deleted
// field inside it, and a removed picture takes its \picprop marker with it.
// Keep the full check for every other opaque marker.
pub(super) fn keeps_unknown(
    before: &Package,
    after: &Package,
    removing: bool,
    copied: usize,
) -> bool {
    let lost = if removing {
        before
            .model()
            .text_provenance()
            .deleted_field_payloads
            .saturating_sub(after.model().text_provenance().deleted_field_payloads)
            + removal::removed_picture_properties(before, after)
    } else {
        0
    };
    (before.model().unknown_syntax_markers() + copied).checked_sub(lost)
        == Some(after.model().unknown_syntax_markers())
}
