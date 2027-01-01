//! Edit a cell by its own OfficeArt ID. PowerPoint also needs the edited
//! DrawingML frame to keep a grouped table in its original group.
use super::{Error, Position, Refusal, Result, Site, Target, Transaction, metro, unsupported};
use crate::slide_order::{effective::Defaults, records::Replacement};
use crate::text_edit::{TextLanguage, TextStyle, runs};

/// Changes to one existing run within a cell paragraph.
#[derive(Clone, Debug)]
pub struct TableRun {
    /// UTF-16 range within the cell, excluding line and paragraph marks.
    pub range: std::ops::Range<usize>,
    /// Replacement characters. Omit to keep the current text.
    pub text: Option<String>,
    /// Character formatting applied to the resulting range.
    pub style: TextStyle,
    /// Primary proofing language, if changed.
    pub language: Option<TextLanguage>,
}

impl Transaction {
    pub(crate) fn set_table_run(
        &mut self,
        target: Target,
        members: &[usize],
        cell: (Position, Position),
        change: &TableRun,
    ) -> Result<()> {
        let (reader, at) = self.located(target.slide())?;
        let slide = reader.slide_at(at)?.ok_or_else(unsupported)?;
        let site = Site::locate(&slide, target, members)?;
        let id = super::cell_ids(site.table, cell.0, cell.1, false)?.0;
        let body = reader
            .shared_shape_text_runs(at, id)?
            .ok_or_else(unsupported)?;
        let style = &change.style;
        let styled = *style != TextStyle::default();
        let range = change.range.clone();
        let (_, suffix) = split(body.text(), range.start).ok_or_else(invalid)?;
        let (original, _) = split(suffix, range.len()).ok_or_else(invalid)?;
        let text = change.text.as_deref();
        if range.is_empty()
            || !body
                .runs()
                .iter()
                .any(|r| r.start <= range.start && range.end <= r.start + r.length)
            || original.contains(['\r', '\u{b}'])
            || text.is_some_and(|s| {
                s.chars()
                    .any(|c| c < ' ' && c != '\t' || matches!(c, '\u{fffe}' | '\u{ffff}'))
            })
            || (text == Some("") && (styled || change.language.is_some()))
            || style.paragraph != Default::default()
            || style.baseline.is_some_and(|v| !(-100..=100).contains(&v))
            || style
                .character
                .size
                .is_some_and(|v| !(1..=4000).contains(&v))
        {
            return Err(invalid());
        }
        let model = self.model.clone();
        let defaults = Defaults::for_shape(&model, &reader, &slide);
        let fonts = if style.font.is_some() || style.east_asian_font.is_some() {
            let fonts = model
                .as_ref()
                .map_or(&reader, |m| &m.0.0)
                .base_fonts()?
                .ok_or_else(invalid)?;
            for i in [style.font, style.east_asian_font].into_iter().flatten() {
                fonts.get(i).ok_or_else(invalid)?;
            }
            Some(fonts)
        } else {
            None
        };
        let limits = runs::interaction_limits_for_source(self.source.limits());
        let mut warnings = Vec::new();
        self.stage_records(Some(target.slide()), text.is_some(), |view| {
            let source = view.slide.ok_or_else(unsupported)?.bytes;
            let mut updated = None;
            let mut span = range.clone();
            if let Some(text) = text {
                let (bytes, document) = runs::splice(
                    source,
                    view.document.ok_or_else(unsupported)?,
                    (slide.persist_id(), id),
                    range,
                    text,
                    limits,
                    (target.slide(), &mut warnings),
                )?;
                if document.is_some() {
                    return Err(unsupported());
                }
                updated = bytes;
                span.end = span.start + text.encode_utf16().count();
            }
            if styled
                && let Some(bytes) =
                    runs::rewrite_textbox(updated.as_deref().unwrap_or(source), id, &|records| {
                        runs::style_body(records, span.clone(), style, false, limits, &defaults)
                    })?
            {
                updated = Some(bytes);
            }
            if let Some(language) = change.language
                && let Some(bytes) =
                    runs::rewrite_textbox(updated.as_deref().unwrap_or(source), id, &|records| {
                        runs::language::rewrite(records, span.clone(), language)
                    })?
            {
                updated = Some(bytes);
            }
            // PowerPoint fits the DrawingML copy into the old table size, which
            // shrinks all text when a row grows. A direct table without hidden
            // edges opens from its native records, where the rows grow.
            if site.table.embedded_grid.is_some()
                && (!site.parents.is_empty() || site.table.has_hidden_edges())
                && let Some(bytes) = updated.as_deref()
            {
                updated = Some(metro::sync(
                    source,
                    bytes,
                    &site,
                    cell,
                    change,
                    original,
                    fonts.as_ref(),
                )?);
            }
            Ok(Replacement {
                slide: updated,
                document: None,
            })
        })?;
        self.animation_warnings.extend(warnings);
        Ok(())
    }
}

// A UTF-16 offset inside a surrogate pair has no UTF-8 byte boundary.
fn split(text: &str, mut units: usize) -> Option<(&str, &str)> {
    let mut chars = text.chars();
    while units != 0 {
        units = units.checked_sub(chars.next()?.len_utf16())?;
    }
    Some(text.split_at(text.len() - chars.as_str().len()))
}

fn invalid() -> Error {
    Error::Refused(Refusal::InvalidElementValue {
        element: "table run",
        reason: "select one run within a line and use valid character formatting",
    })
}
