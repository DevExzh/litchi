//! DOC field refresh: the main story's fields computed as DOCX computes
//! them (`DATE`, `TIME`, the document-property and statistics fields,
//! `SEQ`), and its tables of contents rebuilt from the headings, all in one
//! native commit. `PAGE`, `NUMPAGES`, `SECTIONPAGES` and `PAGEREF` keep
//! their results (`needs_layout`); `REF`, fields in other fields and fields
//! whose result holds a field are `unsupported`.

mod contents;

use std::collections::HashMap;

use litchi_core::{FileFormat, Position};
use litchi_doc::body_text::TextTarget;

use super::spec::Kind;
use super::{Doc, Nav, WriteCommit};
use crate::error::{Code, Error, Result};
use crate::path::navigate::{KindSet, Navigate};
use crate::refresh::{Field, Instruction, Options, PageNumbers, Status, Summary, word_field};
use crate::transaction::{Error as TransactionError, LimitKind, SemanticLimits};
use contents::Tables;

/// The kinds that need a layout engine.
const LAYOUT: [&str; 5] = ["PAGE", "NUMPAGES", "SECTIONPAGES", "PAGEREF", "SECTION"];

/// Refresh the main story's fields. `None` means nothing changed.
pub(crate) fn refresh(
    file: &Doc,
    options: &Options,
    limits: &SemanticLimits,
) -> Result<(Option<WriteCommit>, Summary)> {
    file.check_source()?;
    let result = (|| {
        let fields = super::marks::fields(file)?;
        if fields.is_empty() {
            return Ok((None, Summary::default()));
        }
        let metadata = file.metadata()?.unwrap_or_default();
        let mut counts = None;
        let mut seq = HashMap::new();
        let mut summary = Vec::with_capacity(fields.len());
        // The field, its line of the summary and its new text.
        let mut updates: Vec<(usize, usize, String)> = Vec::new();
        let mut planned: Vec<(u32, usize)> = Vec::new();
        let mut tables = Tables::default();
        let mut staged = 0usize;
        for (index, field) in fields.iter().enumerate() {
            let instruction = Instruction::parse(&field.instruction);
            let kind = instruction.kind.to_ascii_uppercase();
            let report = |status| Field::new(kind.clone(), Some("/body".to_owned()), status);
            // The entries of a rebuilt table replace the fields in them.
            if tables.covers(field) {
                continue;
            }
            if field.field.end_flags.locked {
                summary.push(report(Status::Locked));
                continue;
            }
            if LAYOUT.contains(&kind.as_str()) {
                summary.push(report(Status::NeedsLayout));
                continue;
            }
            if field.field.nesting_depth != 0 {
                summary.push(
                    report(Status::Unsupported).because("the field is nested in another field"),
                );
                continue;
            }
            if kind == "TOC" {
                let (status, reason) = match tables.plan(file, &fields, field, &instruction)? {
                    Ok(changed) => (
                        if changed {
                            Status::Refreshed
                        } else {
                            Status::Unchanged
                        },
                        None,
                    ),
                    Err(reason) => (Status::Unsupported, Some(reason)),
                };
                let mut entry = report(status);
                if let Some(reason) = reason {
                    entry = entry.because(reason);
                }
                planned.push((field.field.start_cp, summary.len()));
                summary.push(entry);
                continue;
            }
            if kind == "REF" {
                summary.push(
                    report(Status::Unsupported).because("DOC bookmarks are not read for REF"),
                );
                continue;
            }
            let computed = word_field(
                &kind,
                &instruction,
                &metadata,
                options.clock_value(),
                &mut seq,
                |_| None,
                || *counts.get_or_insert_with(|| story_counts(file)),
            );
            let text = match computed {
                Ok(text) => text,
                Err((status, reason)) => {
                    let mut entry = report(status);
                    if let Some(reason) = reason {
                        entry = entry.because(reason);
                    }
                    summary.push(entry);
                    continue;
                },
            };
            if field.instruction.contains('\u{13}')
                || field
                    .result
                    .as_deref()
                    .is_some_and(|text| text.contains('\u{13}'))
            {
                summary.push(report(Status::Unsupported).because("the field holds another field"));
                continue;
            }
            if field.result.as_deref().unwrap_or_default() == text {
                summary.push(report(Status::Unchanged));
                continue;
            }
            staged = staged.saturating_add(text.len());
            updates.push((index, summary.len(), text));
            summary.push(report(Status::Refreshed));
        }
        let targets = updates.len() + tables.len();
        staged = staged.saturating_add(tables.bytes());
        for (kind, observed, maximum) in [
            (
                LimitKind::ExpandedTargets,
                targets,
                limits.max_expanded_targets(),
            ),
            (LimitKind::StagedBytes, staged, limits.max_staged_bytes()),
        ] {
            if observed > maximum {
                return Err(TransactionError::Limit {
                    kind,
                    observed,
                    maximum,
                }
                .into());
            }
        }
        if tables.missing() > 0 && options.page_number_policy() == PageNumbers::Require {
            return Err(Error::new(
                Code::RefreshFailed,
                "a table of contents needs page numbers Litchi cannot compute without layout",
            )
            .with_suggestion(
                "refresh with page numbers kept, or update the table in a word processor",
            ));
        }
        if targets == 0 {
            return Ok((None, Summary::from_fields(summary)));
        }
        let mut edit = file.native_edit(limits)?;
        // The native edit addresses results by number only when every
        // main-story field is top level and has a result, and replaces
        // results of plain text only.
        if tables.len() == 0
            && fields
                .iter()
                .all(|field| field.field.nesting_depth == 0 && field.field.has_separator)
            && updates.iter().all(|&(index, ..)| {
                let old = fields[index].result.as_deref().unwrap_or_default();
                !old.contains(char::is_control)
            })
        {
            for (index, _, text) in updates {
                edit.replace_text(TextTarget::FieldResult(Position::new(index)), &text)
                    .map_err(Error::from)?;
            }
        } else {
            // Last first, so that no change moves a field still to come.
            let mut refused = 0;
            let mut refuse = |line: usize, reason| {
                let field = &mut summary[line];
                *field = Field::new(
                    field.kind().to_owned(),
                    Some("/body".to_owned()),
                    Status::Unsupported,
                )
                .because(reason);
                refused += 1;
            };
            for (index, line, text) in updates.into_iter().rev() {
                let start = fields[index].field.start_cp;
                tables.write_after(start, file, &mut edit, options.marks_dirty())?;
                match edit
                    .set_field(start, None, Some(&text))
                    .map_err(Error::from)
                {
                    Err(error) if error.code() == Code::UnsupportedCapability => {
                        refuse(line, "the result holds content that text cannot replace");
                    },
                    result => result?,
                }
            }
            tables.write_after(0, file, &mut edit, options.marks_dirty())?;
            for (_, line) in planned
                .iter()
                .filter(|(start, _)| tables.refused().contains(start))
            {
                refuse(
                    *line,
                    "the table holds content that new entries cannot replace",
                );
            }
            if refused == targets {
                return Ok((None, Summary::from_fields(summary)));
            }
        }
        let mut summary = Summary::from_fields(summary);
        (summary.missing_page_numbers, summary.bookmarks) = tables.written();
        Ok((Some(file.publish(edit, targets, limits)?), summary))
    })()
    .map_err(|error: Error| error.with_format(FileFormat::Doc));
    file.check_source()?;
    result
}

/// The main story's words and non-space characters, field instructions
/// left out.
pub(super) fn story_counts(file: &Doc) -> (usize, usize) {
    let nav = Nav::new(file);
    let mut counts = (0, 0);
    let Ok(root) = nav.root() else {
        return counts;
    };
    let Ok(bodies) = nav.children(&root, KindSet::of(Kind::Body)) else {
        return counts;
    };
    for body in bodies.flatten() {
        let Ok(paragraphs) = nav.children(&body, KindSet::of(Kind::Paragraph)) else {
            continue;
        };
        for paragraph in paragraphs.flatten() {
            if let Ok(Some(text)) = paragraph.text() {
                // Field instructions are not text: skip from each field
                // begin mark to its separator.
                let mut visible = String::with_capacity(text.len());
                let mut instruction = 0usize;
                for character in text.chars() {
                    match character {
                        '\u{13}' => instruction += 1,
                        '\u{14}' => instruction = instruction.saturating_sub(1),
                        '\u{15}' => visible.push(' '),
                        _ if instruction > 0 => {},
                        _ if character.is_control() => visible.push(' '),
                        _ => visible.push(character),
                    }
                }
                counts.0 += visible.split_whitespace().count();
                counts.1 += visible
                    .chars()
                    .filter(|character| !character.is_whitespace())
                    .count();
            }
        }
    }
    counts
}
/// Refresh only main-story SEQ fields, using the counters of field refresh.
/// Refuse the property as a whole when one result cannot be replaced.
pub(super) fn recalculate(
    doc: &Doc,
    edit: &mut litchi_doc::Edit<'_>,
    key: &str,
    limits: &SemanticLimits,
) -> Result<bool> {
    let mut counters = HashMap::new();
    let mut updates = Vec::new();
    let mut bytes = 0usize;
    let unsupported =
        || super::marks_write::section::refused(key, "the DOC cannot recalculate every SEQ field");
    let fields = super::marks::fields(doc)?;
    for (index, field) in fields.iter().enumerate() {
        let instruction = Instruction::parse(&field.instruction);
        if !instruction.kind.eq_ignore_ascii_case("SEQ") {
            continue;
        }
        if field.field.end_flags.locked
            || field.field.nesting_depth != 0
            || !field.field.has_separator
        {
            return Err(unsupported());
        }
        let result =
            crate::refresh::sequence(&instruction, &mut counters).map_err(|_| unsupported())?;
        if field.result.as_deref() != Some(&result) {
            bytes = bytes.saturating_add(result.len());
            updates.push((index, result));
        }
    }
    if updates.is_empty() {
        return Ok(false);
    }
    for (kind, observed, maximum) in [
        (
            LimitKind::ExpandedTargets,
            updates.len(),
            limits.max_expanded_targets(),
        ),
        (LimitKind::StagedBytes, bytes, limits.max_staged_bytes()),
    ] {
        if observed > maximum {
            return Err(TransactionError::Limit {
                kind,
                observed,
                maximum,
            }
            .into());
        }
    }
    let by_index = fields
        .iter()
        .all(|f| f.field.nesting_depth == 0 && f.field.has_separator);
    // A nested or separator-less field makes the indexed path ambiguous.
    // Use start CPs in reverse order, as in the full field refresh.
    for (index, result) in updates.into_iter().rev() {
        let field = &fields[index];
        if by_index {
            edit.replace_text(TextTarget::FieldResult(Position::new(index)), &result)
        } else {
            edit.set_field(field.field.start_cp, None, Some(&result))
        }
        .map_err(|e| super::marks_write::section::state_error(e.into(), key))?;
    }
    Ok(true)
}
