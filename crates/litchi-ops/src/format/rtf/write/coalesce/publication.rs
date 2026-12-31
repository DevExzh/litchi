//! Publish ordered native RTF batches and attribute a refusal to its source item.

use super::{
    Code, Error, Family, Item, Plan, Result, Rtf, SemanticLimits, Target, TransactionError,
};
use litchi_rtf::edit::{
    ParagraphAlignmentUpdate, ParagraphLayoutUpdate, ParagraphTextReplacement, RunFormatUpdate,
    RunTextReplacement,
};

pub(super) fn stage_native(
    edit: &mut litchi_rtf::edit::Edit,
    base: &Rtf,
    items: &[Item],
) -> Result<()> {
    let Some(first) = items.first() else {
        return Ok(());
    };
    match first.plan.family {
        Family::Destination => {
            for item in items {
                let Plan {
                    target: Target::Destination(target),
                    text: Some(text),
                    ..
                } = &item.plan
                else {
                    return Err(Error::new(
                        Code::InternalError,
                        "mixed RTF destination plans",
                    ));
                };
                super::super::destination::stage(edit, base, *target, text).map_err(|error| {
                    if error.property_wire() == Some("text")
                        && let Ok(key) = std::str::from_utf8(&item.run_text_key)
                    {
                        return error.with_property_wire(key);
                    }
                    error
                })?;
            }
        },
        Family::Paragraph => {
            let mut texts = Vec::new();
            let mut alignments = Vec::new();
            let mut layouts = Vec::new();
            let text_count = items.iter().filter(|item| item.plan.text.is_some()).count();
            let alignment_count = items
                .iter()
                .filter(|item| item.plan.alignment.is_some())
                .count();
            let layout_count = items
                .iter()
                .filter(|item| item.plan.layout.is_some())
                .count();
            if text_count != 0 {
                texts
                    .try_reserve_exact(text_count)
                    .map_err(|source| TransactionError::Allocation { source })?;
            }
            if alignment_count != 0 {
                alignments
                    .try_reserve_exact(alignment_count)
                    .map_err(|source| TransactionError::Allocation { source })?;
            }
            if layout_count != 0 {
                layouts
                    .try_reserve_exact(layout_count)
                    .map_err(|source| TransactionError::Allocation { source })?;
            }
            for item in items {
                let plan = &item.plan;
                let Target::Paragraph(position) = plan.target else {
                    return Err(Error::new(
                        Code::InternalError,
                        "mixed RTF coalescer targets",
                    ));
                };
                if let Some(text) = &plan.text {
                    texts.push(ParagraphTextReplacement::new(position, text.clone()));
                }
                if let Some(alignment) = plan.alignment {
                    alignments.push(ParagraphAlignmentUpdate::new(position, alignment));
                }
                if let Some(layout) = plan.layout {
                    layouts.push(ParagraphLayoutUpdate::new(position, layout));
                }
            }
            if !texts.is_empty() {
                edit.replace_body_paragraph_texts(&texts)
                    .map_err(Error::from)?;
            }
            if !alignments.is_empty() {
                edit.set_body_paragraph_alignments(&alignments)
                    .map_err(Error::from)?;
            }
            if !layouts.is_empty() {
                edit.patch_body_paragraph_layouts(&layouts)
                    .map_err(Error::from)?;
            }
        },
        Family::RunText => {
            let mut replacements = Vec::new();
            replacements
                .try_reserve_exact(items.len())
                .map_err(|source| TransactionError::Allocation { source })?;
            for item in items {
                let Plan {
                    target: Target::Run { paragraph, run },
                    text: Some(text),
                    format,
                    ..
                } = &item.plan
                else {
                    return Err(Error::new(Code::InternalError, "mixed RTF run-text plans"));
                };
                let replacement =
                    RunTextReplacement::new(*paragraph, *run, text.clone()).with_format(*format);
                replacements.push(replacement);
            }
            if !replacements.is_empty() {
                edit.replace_body_run_texts(&replacements)
                    .map_err(Error::from)?;
            }
        },
        Family::RunFormat => {
            let mut updates = Vec::new();
            updates
                .try_reserve_exact(items.len())
                .map_err(|source| TransactionError::Allocation { source })?;
            for item in items {
                let Plan {
                    target: Target::Run { paragraph, run },
                    format,
                    ..
                } = &item.plan
                else {
                    return Err(Error::new(
                        Code::InternalError,
                        "mixed RTF run-format plans",
                    ));
                };
                updates.push(RunFormatUpdate::new(*paragraph, *run, *format));
            }
            if !updates.is_empty() {
                edit.patch_body_run_formats(&updates).map_err(Error::from)?;
            }
        },
        Family::Noop => {},
        Family::Appearance(_) => {
            return Err(Error::new(
                Code::InternalError,
                "unexpected RTF appearance batch",
            ));
        },
    }
    Ok(())
}

fn replay(base: &Rtf, items: &[Item], limits: &SemanticLimits) -> Result<Rtf> {
    let mut edit = super::super::native_edit(base, limits)?;
    stage_native(&mut edit, base, items)?;
    let native = edit.commit().map_err(Error::from)?;
    let changed = native.diagnostics().changed();
    let (package, _) = native.into_parts();
    Ok(if changed {
        base.with_package(package)
    } else {
        base.clone()
    })
}

pub(super) fn locate_failure(
    base: &Rtf,
    items: &[Item],
    error: Error,
    limits: &SemanticLimits,
) -> Error {
    let Some(first) = items.first() else {
        return error;
    };
    if items.len() == 1
        || matches!(
            error.code(),
            Code::IoError
                | Code::Cancelled
                | Code::LimitExceeded
                | Code::InternalError
                | Code::DocumentProtected
        )
    {
        let failed = items.iter().find(|item| item.plan.changed).unwrap_or(first);
        if error.code() == Code::UnsupportedCapability
            && let Target::Destination(target) = failed.plan.target
            && super::super::destination::has_cell_insertion(base, target)
        {
            let key = std::str::from_utf8(&failed.run_text_key).unwrap_or("text");
            return super::super::destination::insertion_error(key).with_item(failed.index);
        }
        let key = if matches!(failed.plan.family, Family::RunText)
            && super::super::refused_run_text(&error)
            || matches!(failed.plan.family, Family::Destination)
                && base.package().has_story_deletions()
        {
            std::str::from_utf8(&failed.run_text_key).ok()
        } else if matches!(failed.plan.family, Family::Paragraph) && failed.plan.text.is_some() {
            (error.code() == Code::UnsupportedProperty)
                .then(|| failed.property_key.as_deref().unwrap_or("text"))
        } else {
            failed.property_key.as_deref()
        };
        return super::super::scripts::named_refusal(key, error).with_item(failed.index);
    }
    let middle = items.len() / 2;
    match replay(base, &items[..middle], limits) {
        Err(error) => locate_failure(base, &items[..middle], error, limits),
        Ok(prefix) => match replay(&prefix, &items[middle..], limits) {
            Err(error) => locate_failure(&prefix, &items[middle..], error, limits),
            Ok(_) => error.with_item(first.index),
        },
    }
}
