//! Keep inline destinations between the same text slots as in Word.

use super::{Error, Package, SegmentPlan, control_name};
use crate::edit::{
    Refusal, RefusalKind, RunFormatPatch, encoded_run_text_replacement, mapped_run_sources,
    splice_body_ranges,
};

#[derive(Default)]
pub(super) struct Anchors {
    pub(super) numbered_note: bool,
    // Group starts are source offsets, even for destinations with no body text.
    groups: Vec<(usize, &'static str)>,
    pub(super) crossed: usize,
}

const CUSTOM_NOTE: &str =
    "the note has a custom reference, set the runs beside the note separately";

impl Anchors {
    pub(super) fn group(&mut self, offset: usize, after: &[u8]) {
        let after = after.trim_ascii_start();
        let name = control_name(after.strip_prefix(br"\*").unwrap_or(after));
        let reason = match name {
            b"pict" | b"shppict" | b"nonshppict" => {
                "cannot isolate text around the picture, set the runs on each side separately"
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
        self.groups.push((offset, reason));
    }

    pub(super) fn trailing(&self) -> bool {
        !self.groups.is_empty()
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
        if groups.iter().any(|(_, reason)| *reason == CUSTOM_NOTE) {
            return Err(Self::refusal(CUSTOM_NOTE));
        }
        let reason = groups.first().ok_or(Error::PatchConflict)?.1;
        let blocked = || Self::refusal(reason);
        let map = mapped_run_sources(source, None).map_err(|error| match error {
            Error::Refused(_) => blocked(),
            _ => error,
        })?;
        let mut slots = map.iter().filter(|r| r.paragraph == paragraph).peekable();
        let mut runs = source
            .body()
            .paragraphs()
            .nth(paragraph)
            .ok_or_else(blocked)?
            .runs();
        let mut marks = groups.iter().peekable();
        let mut changes = Vec::new();
        let mut unchanged_until = 0;
        for span in &plan.deletions {
            if span.start < unchanged_until {
                continue;
            }
            let mut data = Vec::new();
            if let Some(slot) = slots.next_if(|r| span.contains(&r.source.start)) {
                while marks.next_if(|m| m.0 < slot.source.start).is_some() {}
                if let Some(mark) = marks.peek().filter(|m| m.0 < slot.source.end) {
                    return Err(Self::refusal(mark.1));
                }
                slot.protection.check(true).map_err(|_| blocked())?;
                let run = runs.next().ok_or_else(blocked)?;
                // Count Unicode scalars as DOCX does. The final slot takes the rest.
                let end = if slots.peek().is_none() {
                    text.len()
                } else {
                    text.char_indices()
                        .nth(run.text().chars().count())
                        .map_or(text.len(), |(at, _)| at)
                };
                let (part, rest) = text.split_at(end);
                text = rest;
                if part == run.text() {
                    unchanged_until = slot.source.end;
                    continue;
                }
                data = encoded_run_text_replacement(part, RunFormatPatch::new(), source.limits())?;
            }
            changes.push((span.clone(), data));
        }
        if slots.next().is_some() || !text.is_empty() {
            return Err(blocked());
        }
        splice_body_ranges(
            source.source_bytes().ok_or(Error::PatchConflict)?,
            &changes,
            source.limits(),
        )
    }
}
