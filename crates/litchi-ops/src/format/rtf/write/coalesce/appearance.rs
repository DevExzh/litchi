//! Ordered scalar style and fill changes share resource selection and a
//! single native validation of the edited document.

use super::super::{ParagraphProperties, RunTables, appearance, native_edit, publish_format};
use super::{
    Commit, Family, Item, ParagraphMeta, Plan, Result, Rtf, RunFormatPatch, SemanticLimits, Target,
};
use litchi_core::Position;
use litchi_rtf::edit::ParagraphAppearance;

#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub(super) enum Change {
    Style(Option<u16>),
    Fill(Option<u16>),
    Pagination,
}

pub(super) fn plan(
    file: &Rtf,
    target: Target,
    meta: &ParagraphMeta,
    fields: &ParagraphProperties<'_>,
    tables: &mut RunTables,
) -> Result<Plan> {
    let patch = appearance::parse(file, fields, tables)?;
    let (change, changed) = if let Some(id) = patch.style {
        (Change::Style(id), meta.style != id)
    } else if fields.pagination.is_some() {
        (
            Change::Pagination,
            patch.layout.changes(meta.layout)
                || patch.alignment.is_some_and(|a| a != meta.alignment),
        )
    } else {
        let fill = patch.fill.flatten();
        let colors = file.0.package.colors();
        let same = meta.fill.zip(fill).is_some_and(|(a, b)| {
            colors
                .at(usize::from(a))
                .is_some_and(|c| Some(c) == colors.at(usize::from(b)))
        });
        (Change::Fill(fill), meta.fill != fill && !same)
    };
    Ok(Plan {
        target,
        family: Family::Appearance(change),
        changed,
        text: None,
        alignment: fields.alignment,
        layout: fields.layout,
        format: RunFormatPatch::new(),
        stable_run_text: false,
        structural_text: false,
        native_operations: 1,
        staged_bytes: appearance::staged_bytes(&patch),
    })
}

pub(super) fn publish(
    base: Rtf,
    tables: Option<Box<RunTables>>,
    items: Vec<Item>,
    limits: &SemanticLimits,
) -> Result<(Rtf, Commit)> {
    let mut positions = Vec::with_capacity(items.len());
    let mut patches = Vec::with_capacity(items.len());
    for item in &items {
        let mut patch = ParagraphAppearance::default();
        match item.plan.family {
            Family::Appearance(Change::Style(id)) => patch.style = Some(id),
            Family::Appearance(Change::Fill(fill)) => patch.fill = Some(fill),
            Family::Appearance(Change::Pagination) => {
                patch.layout = item.plan.layout.unwrap_or_default();
                patch.alignment = item.plan.alignment;
            },
            _ => {
                return Err(crate::Error::new(
                    crate::Code::InternalError,
                    "mixed RTF appearance plans",
                ));
            },
        }
        patches.push(patch);
        positions.push(Position::new(item.plan.paragraph()));
    }
    let tables = tables.ok_or_else(|| {
        crate::Error::new(crate::Code::InternalError, "missing RTF resource selection")
    })?;
    let mut failed = 0;
    let native = tables
        .commit(native_edit(&base, limits)?, |edit| {
            let source = edit.source().clone();
            let options = edit.options();
            let result = edit.commit_paragraph_appearances(&positions, &patches);
            if let Err(litchi_rtf::edit::Error::Update { index, source }) = result {
                // The native validator already identified this patch. Restore
                // its refusal so warning mode can skip just the original key.
                failed = index;
                return Err(*source);
            }
            if result.is_err() {
                // Search only on failure. Every prefix uses the same resource
                // slots and the same original paragraph positions.
                let mut end = positions.len();
                while end - failed > 1 {
                    let n = failed + (end - failed) / 2;
                    if source
                        .edit_with_options(options)
                        .commit_paragraph_appearances(&positions[..n], &patches[..n])
                        .is_ok()
                    {
                        failed = n;
                    } else {
                        end = n;
                    }
                }
            }
            result
        })
        .map_err(|e| {
            let Some(item) = items.get(failed) else {
                return e.into();
            };
            appearance::refusal(e, item.property_key.as_deref().unwrap_or("style"))
                .with_item(item.index)
        })?;
    let commit = publish_format(&base, native, limits)?;
    Ok((commit.after.clone(), commit))
}
