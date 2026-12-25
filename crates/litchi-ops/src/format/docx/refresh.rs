//! DOCX field and table-of-contents refresh: plan new
//! results over the leaf's field index, then rewrite them in one native
//! commit.

use std::collections::{BTreeSet, HashMap};

use litchi_core::FileFormat;
use litchi_core::Metadata;
use litchi_docx::document::fields::{Fields, TocEntry, Update};

use super::write::{Commit, WorkEdit};
use super::{Docx, DocxEditor, DocxOwner};
use crate::error::{Code, Error, Result};
use crate::format::toc::{self, Anchors, Entry, Sources};
use crate::refresh::{Field, Instruction, Options, PageNumbers, Status, Summary, word_field};
use crate::transaction::{Error as TransactionError, LimitKind, SemanticLimits};

/// The default text width (US Letter, one-inch margins) for the page
/// number tab stop when the section does not declare one.
const DEFAULT_TEXT_WIDTH: u32 = 9360;
/// The fixed staging charge of one update, beside its text.
const UPDATE_CHARGE: usize = 64;

/// Refresh every field of the main story. `None` means nothing changed: no
/// native commit was made.
pub(crate) fn refresh(
    file: &Docx,
    options: &Options,
    limits: &SemanticLimits,
) -> Result<(Option<Commit>, Summary)> {
    let result = refresh_inner(file, options, limits);
    file.owner().finish(result)
}

fn refresh_inner(
    file: &Docx,
    options: &Options,
    limits: &SemanticLimits,
) -> Result<(Option<Commit>, Summary)> {
    let edit_options = litchi_docx::document::EditOptions::default()
        .max_snapshot_bytes(limits.max_snapshot_bytes());
    let editor = super::merge::owning_editor(file, edit_options)?;
    let levels = match &editor {
        DocxEditor::Unsigned(package) => style_levels(package)?,
        _ => match file.owner() {
            DocxOwner::Eager(package) => style_levels(package)?,
            DocxOwner::Source(source) => style_levels(&file.promoted(source)?)?,
        },
    };
    let WorkEdit::Eager(mut edit) = WorkEdit::from(editor)? else {
        return Err(Error::new(
            Code::InternalError,
            "a DOCX refresh needs the owning package editor",
        )
        .with_format(FileFormat::Docx));
    };
    let index = edit.fields()?;
    let metadata = file.metadata()?.unwrap_or_default();
    let (updates, summary) = plan(&index, &levels, &metadata, options, limits, false)?;
    if updates.is_empty() {
        return Ok((None, summary));
    }
    let outcome = edit.refresh_fields(&index, &updates)?;
    if outcome.is_empty() {
        return Ok((None, summary));
    }
    file.owner().check_source()?;
    let commit = WorkEdit::Eager(edit).commit(file)?;
    Ok((Some(commit), summary))
}

/// A paragraph style's outline level (1..=9) and name.
#[derive(Debug, Clone, Default, PartialEq, Eq)]
pub(crate) struct StyleLevel {
    level: Option<u8>,
    name: Option<String>,
    /// The level of a table of contents entry style (`TOC1`, `toc 1`).
    toc: Option<u8>,
}

/// The outline level of every paragraph style: its own or its nearest
/// based-on style's `w:outlineLvl`, else the `HeadingN` / `heading N`
/// convention.
fn style_levels(package: &litchi_docx::Package) -> Result<HashMap<String, StyleLevel>> {
    let document = package.document()?;
    let mut styles = match document.styles() {
        Ok(styles) => styles,
        Err(litchi_docx::Error::PartNotFound(_)) => return Ok(HashMap::new()),
        Err(error) => return Err(error.into()),
    };
    let mut own: HashMap<String, (Option<u8>, bool, Option<String>, Option<String>)> =
        HashMap::new();
    for style in styles.iter()? {
        if style.style_type() != litchi_docx::styles::Type::Paragraph {
            continue;
        }
        own.insert(
            style.style_id().to_owned(),
            (
                style.outline().map(|outline| outline as u8 + 1),
                style.declares_outline(),
                style.based_on().map(str::to_owned),
                style.name().map(str::to_owned),
            ),
        );
    }
    let mut levels = HashMap::with_capacity(own.len());
    for (id, (_, _, _, name)) in &own {
        let mut level = None;
        let mut declared = false;
        let mut current = Some(id.as_str());
        for _ in 0..16 {
            let Some(style) = current.and_then(|id| own.get(id)) else {
                break;
            };
            if style.1 {
                level = style.0;
                declared = true;
                break;
            }
            current = style.2.as_deref();
        }
        let squeezed = name.as_deref().map(|name| name.replace(' ', ""));
        let level = level.or_else(|| {
            if declared {
                return None;
            }
            heading_number(id).or_else(|| squeezed.as_deref().and_then(heading_number))
        });
        let toc = numbered(id, "toc")
            .or_else(|| squeezed.as_deref().and_then(|name| numbered(name, "toc")));
        levels.insert(
            id.clone(),
            StyleLevel {
                level,
                name: name.clone(),
                toc,
            },
        );
    }
    Ok(levels)
}

/// `Heading1`..`Heading9` (any case) is level 1..9.
fn heading_number(id: &str) -> Option<u8> {
    numbered(id, "heading")
}

/// `{prefix}1`..`{prefix}9`, the prefix in any case, is 1..9.
fn numbered(id: &str, prefix: &str) -> Option<u8> {
    let rest = id
        .get(..prefix.len())?
        .eq_ignore_ascii_case(prefix)
        .then(|| &id[prefix.len()..])?;
    let level: u8 = rest.parse().ok()?;
    (1..=9).contains(&level).then_some(level)
}

/// The level a `TOCn` (or `toc n`-named) style gives an existing entry.
fn toc_level(style: Option<&str>, levels: &HashMap<String, StyleLevel>) -> u8 {
    style
        .and_then(|style| {
            levels
                .get(style)
                .and_then(|level| level.toc)
                .or_else(|| numbered(style, "toc"))
        })
        .unwrap_or(0)
}

/// Plan every field's new result.
pub(crate) fn plan(
    index: &Fields,
    levels: &HashMap<String, StyleLevel>,
    metadata: &Metadata,
    options: &Options,
    limits: &SemanticLimits,
    sequences_only: bool,
) -> Result<(Vec<Update>, Summary)> {
    let fields = index.fields();
    let paragraphs = index.paragraphs();
    let mut summary = Summary::default();
    let mut updates: Vec<Update> = Vec::new();
    let mut staged = 0usize;
    let mut charge = |updates: &[Update], bytes: usize| -> Result<()> {
        if updates.len() > limits.max_expanded_targets() {
            return Err(TransactionError::Limit {
                kind: LimitKind::ExpandedTargets,
                observed: updates.len(),
                maximum: limits.max_expanded_targets(),
            }
            .into());
        }
        staged = staged.saturating_add(bytes).saturating_add(UPDATE_CHARGE);
        if staged > limits.max_staged_bytes() {
            return Err(TransactionError::Limit {
                kind: LimitKind::StagedBytes,
                observed: staged,
                maximum: limits.max_staged_bytes(),
            }
            .into());
        }
        Ok(())
    };
    let location = |paragraph: usize| {
        paragraphs[paragraph]
            .body_position()
            .map(|position| format!("/body/p[{}]", position + 1))
    };
    // Paragraphs inside a table of contents' result are not headings.
    let mut in_toc = vec![false; paragraphs.len()];
    for field in fields {
        if first_word_is(field.instruction(), "TOC") {
            let (first, last) = field.paragraphs();
            for flag in &mut in_toc[first..=last.min(paragraphs.len() - 1)] {
                *flag = true;
            }
        }
    }
    let mut anchors = Anchors::default();
    for bookmark in index.bookmarks() {
        anchors.insert(bookmark.name(), bookmark.paragraph());
    }
    // Tables of contents that are rebuilt: their nested fields go with them.
    let mut rebuilt: BTreeSet<usize> = BTreeSet::new();
    let mut seq: HashMap<String, (u64, bool)> = HashMap::new();
    let width = index.text_width().unwrap_or(DEFAULT_TEXT_WIDTH);
    for (position, field) in fields.iter().enumerate() {
        // A field under a rebuilt table of contents is replaced with it.
        let mut ancestor = field.parent();
        let mut replaced = false;
        while let Some(parent) = ancestor {
            if rebuilt.contains(&parent) {
                replaced = true;
                break;
            }
            ancestor = fields[parent].parent();
        }
        if replaced {
            continue;
        }
        let instruction = &Instruction::parse(field.instruction());
        if sequences_only && instruction.kind != "SEQ" {
            continue;
        }
        let kind = if instruction.kind.is_empty() {
            "EMPTY".to_owned()
        } else {
            instruction.kind.clone()
        };
        let place = location(field.paragraphs().0);
        let report = |status| Field::new(kind.clone(), place.clone(), status);
        let layout = matches!(
            kind.as_str(),
            "PAGE" | "NUMPAGES" | "SECTIONPAGES" | "PAGEREF" | "SECTION"
        );
        if field.is_locked() {
            summary.fields.push(report(Status::Locked));
            continue;
        }
        if layout {
            summary.fields.push(report(Status::NeedsLayout));
            continue;
        }
        if field.parent().is_some() {
            summary
                .fields
                .push(report(Status::Unsupported).because("the field is nested in another field"));
            continue;
        }
        if field.is_in_nested_paragraph() {
            summary
                .fields
                .push(report(Status::Unsupported).because("the field is in a text box"));
            continue;
        }
        if kind == "TOC" {
            let plan = plan_toc(index, position, instruction, levels, &in_toc, &mut anchors);
            let (sources, toc) = match plan {
                Ok(toc) => toc,
                Err(reason) => {
                    summary
                        .fields
                        .push(report(Status::Unsupported).because(reason));
                    continue;
                },
            };
            rebuilt.insert(position);
            if toc.missing > 0 && options.page_number_policy() == PageNumbers::Require {
                return Err(Error::new(
                    Code::RefreshFailed,
                    "a table of contents needs page numbers Litchi cannot compute without layout",
                )
                .with_format(FileFormat::Docx)
                .with_suggestion(
                    "refresh with page numbers kept, or update the table in a word processor",
                ));
            }
            if toc.unchanged {
                summary.fields.push(report(Status::Unchanged));
                continue;
            }
            summary.missing_page_numbers += toc.missing;
            for (paragraph, name) in toc.bookmarks {
                updates.push(Update::Bookmark { paragraph, name });
                summary.bookmarks += 1;
                charge(&updates, 0)?;
            }
            let entries = native_entries(&sources, toc.entries, width);
            let bytes = entries.iter().map(|entry| entry.text().len() + 160).sum();
            updates.push(Update::Toc {
                field: position,
                entries,
                dirty: toc.missing > 0 && options.marks_dirty(),
            });
            charge(&updates, bytes)?;
            summary.fields.push(report(Status::Refreshed));
            continue;
        }
        let computed = word_field(
            &kind,
            instruction,
            metadata,
            options.clock_value(),
            &mut seq,
            |name| {
                index
                    .bookmarks()
                    .iter()
                    .find(|bookmark| bookmark.name().eq_ignore_ascii_case(name))
                    .map(|bookmark| bookmark.text().trim_end_matches(['\n', '\r']).to_owned())
            },
            || {
                index
                    .paragraphs()
                    .iter()
                    .fold((0, 0), |(words, characters), paragraph| {
                        (
                            words + paragraph.text().split_whitespace().count(),
                            characters
                                + paragraph
                                    .text()
                                    .chars()
                                    .filter(|character| !character.is_whitespace())
                                    .count(),
                        )
                    })
            },
        );
        let text = match computed {
            Ok(text) => text,
            Err((status, reason)) => {
                let mut entry = report(status);
                if let Some(reason) = reason {
                    entry = entry.because(reason);
                }
                summary.fields.push(entry);
                continue;
            },
        };
        if !index.accepts_text(position) {
            summary
                .fields
                .push(report(Status::Unsupported).because("the field result holds other content"));
            continue;
        }
        if field.has_result() && field.result() == text {
            summary.fields.push(report(Status::Unchanged));
            continue;
        }
        let bytes = text.len();
        updates.push(Update::Text {
            field: position,
            text,
        });
        charge(&updates, bytes)?;
        summary.fields.push(report(Status::Refreshed));
    }
    Ok((updates, summary))
}

/// Whether the instruction's first word is `word`, ignoring ASCII case.
fn first_word_is(instruction: &str, word: &str) -> bool {
    instruction
        .split_whitespace()
        .next()
        .is_some_and(|first| first.eq_ignore_ascii_case(word))
}

/// The entries the table of contents at `position` shows now.
fn toc_entries(
    index: &Fields,
    position: usize,
    separator: Option<&str>,
    levels: &HashMap<String, StyleLevel>,
) -> Vec<Entry> {
    let fields = index.fields();
    let paragraphs = index.paragraphs();
    let (first, last) = fields[position].paragraphs();
    // The cached entries and their page numbers.
    let mut pagerefs: HashMap<usize, (String, String)> = HashMap::new();
    for field in fields {
        if field.parent() == Some(position) {
            let mut words = field.instruction().split_whitespace();
            if words
                .next()
                .is_some_and(|word| word.eq_ignore_ascii_case("PAGEREF"))
                && let Some(anchor) = words.next()
            {
                pagerefs.insert(
                    field.paragraphs().0,
                    (
                        anchor.trim_matches('"').to_owned(),
                        field.result().to_owned(),
                    ),
                );
            }
        }
    }
    let mut old: Vec<Entry> = Vec::new();
    for (offset, paragraph) in paragraphs[first..=last].iter().enumerate() {
        let mut text = paragraph.text().to_owned();
        let pageref = pagerefs.get(&(first + offset));
        let page = pageref.map(|(_, page)| page.clone());
        if let Some(page) = &page
            && let Some(stripped) = text.strip_suffix(page.as_str())
        {
            text = stripped.to_owned();
            match separator {
                Some(separator) => {
                    if let Some(stripped) = text.strip_suffix(separator) {
                        text = stripped.to_owned();
                    }
                },
                None => {
                    if text.ends_with('\t') {
                        text.pop();
                    }
                },
            }
        }
        if text.is_empty() && page.is_none() {
            continue;
        }
        let anchor = paragraph
            .hyperlink_anchor()
            .map(str::to_owned)
            .or_else(|| pageref.map(|(anchor, _)| anchor.clone()));
        old.push(Entry {
            level: toc_level(paragraph.style(), levels),
            text,
            anchor,
            page,
        });
    }
    old
}

fn plan_toc(
    index: &Fields,
    position: usize,
    instruction: &Instruction,
    levels: &HashMap<String, StyleLevel>,
    in_toc: &[bool],
    anchors: &mut Anchors,
) -> std::result::Result<(Sources, toc::Plan), &'static str> {
    let sources = Sources::parse(instruction)?;
    if !index.accepts_paragraphs(position) {
        return Err("the table of contents' markup cannot be rebuilt");
    }
    let old = toc_entries(index, position, sources.separator.as_deref(), levels);
    let headings = index
        .paragraphs()
        .iter()
        .enumerate()
        .filter_map(|(index, paragraph)| {
            if paragraph.is_nested() || in_toc[index] {
                return None;
            }
            let style = paragraph.style().and_then(|id| {
                let style = levels.get(id)?;
                Some((id, style.name.as_deref(), style.level))
            });
            let level = sources.level(style, paragraph.outline_level().map(|level| level + 1))?;
            Some((index, level, paragraph.text()))
        });
    let plan = toc::plan(&sources, &old, headings, anchors);
    Ok((sources, plan))
}

/// The new entries as the native edit takes them; `width` places the page
/// number tab stop.
fn native_entries(sources: &Sources, entries: Vec<Entry>, width: u32) -> Vec<TocEntry> {
    entries
        .into_iter()
        .map(|entry| {
            let mut toc = TocEntry::new(entry.level, entry.text).hyperlink(sources.hyperlinks);
            if let Some(anchor) = entry.anchor {
                toc = toc.anchor(anchor);
            }
            if let Some(page) = entry.page {
                toc = toc.page(page).tab(width);
                if let Some(separator) = &sources.separator {
                    toc = toc.separator(separator.clone());
                }
            }
            toc
        })
        .collect()
}

#[cfg(test)]
mod tests;
