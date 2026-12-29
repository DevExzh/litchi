//! ODT (and OTH/ODM) field refresh: the body's text fields computed where
//! Litchi can (`text:date` and `text:time` with a clock, the
//! document-property and stored-time fields from the metadata) and their
//! displayed text rewritten through the leaf's field edit
//! (`Edit::set_field_text`), all in one leaf commit. Page fields keep their
//! text (`needs_layout`); fixed fields are `locked`; fields with an ODF
//! data style, user and statistics fields are `unsupported`.

use litchi_odt::body::text_fields;

use super::super::Odt;
use super::{Commit, finish, staging_error};
use crate::error::{Code, Error, Result};
use crate::refresh::{Field, Options, PageNumbers, Status, Summary, odf_field};
use crate::transaction::{Error as TransactionError, LimitKind, SemanticLimits};

/// Refresh the body's text fields. `None` means nothing changed.
pub(crate) fn refresh(
    file: &Odt,
    options: &Options,
    limits: &SemanticLimits,
) -> Result<(Option<Commit>, Summary)> {
    file.check_source()?;
    let format = file.format();
    let result = (|| {
        file.admit_edit()?;
        let body = file.body()?;
        let fields = text_fields(body).map_err(super::super::core_error)?;
        let metadata = file.metadata()?.unwrap_or_default();
        let mut report = Vec::with_capacity(fields.len());
        let mut updates = Vec::new();
        let mut staged = 0usize;
        for field in &fields {
            let kind = field.name().to_ascii_uppercase();
            let entry = |status| Field::new(kind.clone(), None, status);
            if matches!(
                field.name(),
                "page-number" | "page-count" | "page-continuation"
            ) {
                report.push(entry(Status::NeedsLayout));
                continue;
            }
            let fixed = field.attribute("fixed").as_deref() == Some("true");
            let styled = field.attribute("data-style-name").is_some();
            let text = match odf_field(
                field.name(),
                fixed,
                styled,
                &metadata,
                options.clock_value(),
            ) {
                Ok(text) => text,
                Err((status, reason)) => {
                    let mut skipped = entry(status);
                    if let Some(reason) = reason {
                        skipped = skipped.because(reason);
                    }
                    report.push(skipped);
                    continue;
                },
            };
            if field.text() == text {
                report.push(entry(Status::Unchanged));
                continue;
            }
            staged = staged.saturating_add(text.len());
            if staged > limits.max_staged_bytes() {
                return Err(TransactionError::Limit {
                    kind: LimitKind::StagedBytes,
                    observed: staged,
                    maximum: limits.max_staged_bytes(),
                }
                .into());
            }
            updates.push((field, text));
            report.push(entry(Status::Refreshed));
        }
        let indexes = body.contents_ranges().len();
        if updates.is_empty() && indexes == 0 {
            return Ok((None, Summary::from_fields(report)));
        }
        if updates.len() + indexes > limits.max_expanded_targets() {
            return Err(TransactionError::Limit {
                kind: LimitKind::ExpandedTargets,
                observed: updates.len() + indexes,
                maximum: limits.max_expanded_targets(),
            }
            .into());
        }
        let mut edit = file.body_edit()?;
        let mut operations = updates.len();
        for (field, text) in updates {
            edit.set_field_text(field, &text).map_err(staging_error)?;
        }
        let mut missing = 0;
        for index in 0..indexes {
            let status = if body.has_rebound_prefixes() {
                Status::Unsupported
            } else {
                match edit.edit_contents(index, Some(&Default::default()), true) {
                    Ok(changed) => {
                        let pages=edit.missing_index_pages();
                        if pages>0 && options.page_number_policy()==PageNumbers::Require {
                            return Err(Error::new(
                                Code::RefreshFailed,
                                "a table of contents needs page numbers Litchi cannot compute without layout",
                            ).with_suggestion(
                                "refresh with page numbers kept, or update the table in a word processor",
                            ));
                        }
                        if changed {
                            operations+=1;
                            missing+=pages;
                            Status::Refreshed
                        }else{Status::Unchanged}
                    },
                    Err(litchi_odf_common::Error::Core(litchi_core::Error::Unsupported(_))) => {
                        Status::Unsupported
                    },
                    Err(error) => return Err(staging_error(error)),
                }
            };
            report.push(Field::new("TOC", None, status));
        }
        let mut summary = Summary::from_fields(report);
        summary.missing_page_numbers=missing;
        let commit = (operations != 0)
            .then(|| finish(file, edit, operations, limits))
            .transpose()?;
        Ok((commit, summary))
    })()
    .map_err(|error: Error| error.with_format(format));
    file.check_source()?;
    result
}
