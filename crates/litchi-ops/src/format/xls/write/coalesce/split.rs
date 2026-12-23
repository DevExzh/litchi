//! Continues a run in several native edits when its patch grows too large.
//!
//! A native XLS patch stores its operations as JSON of bounded size, which
//! long texts can fill before the run reaches its other limits. The native
//! edit checks that size before it rebuilds the workbook, so a refused
//! attempt costs little and no size has to be estimated beforehand.

use super::super::{FileFormat, Result, WriteCommit, Xls, finish_commit, native_edit_error};
use super::{Item, apply_item, locate_failure};
use crate::error::{Code, Error};
use crate::transaction::SemanticLimits;

/// Whether the native edit was refused for the size of its patch.
pub(super) fn is_needed(error: &litchi_xls::package::edit::Error) -> bool {
    matches!(
        error,
        litchi_xls::package::edit::Error::Limit {
            kind: litchi_xls::LimitKind::PatchBytes,
            ..
        }
    )
}

/// Publishes the first half of `items` and then the rest, dividing again
/// where a half is still too large. Each commit continues from the last one
/// in `commits`, or from `base`.
pub(super) fn commit(
    base: &Xls,
    items: &[Item],
    limits: &SemanticLimits,
    remaining: &mut usize,
    commits: &mut Vec<WriteCommit>,
) -> Result<()> {
    let (first, rest) = items.split_at(items.len() / 2);
    for part in [first, rest] {
        let current = commits.last().map_or(base, |commit| &commit.after).clone();
        let source = current.editable_package_for_write_with_snapshot_limit(*remaining)?;
        let mut edit = source.edit().map_err(native_edit_error)?;
        for item in part {
            apply_item(&mut edit, item).map_err(|error| error.with_item(item.index))?;
        }
        current.check_source_for_write()?;
        let native = match edit.commit() {
            Err(error) if is_needed(&error) && part.len() > 1 => {
                drop(source);
                commit(&current, part, limits, remaining, commits)?;
                continue;
            },
            native => native.map_err(native_edit_error),
        };
        let commit = native
            .and_then(|native| {
                let limits = limits.with_snapshot_budget(*remaining);
                finish_commit(&current, native, part.len(), &limits)
            })
            .map_err(|error| locate_failure(&current, &source, part, error))?;
        *remaining = remaining.saturating_sub(commit.snapshot_bytes);
        commits
            .try_reserve(1)
            .map_err(|source| crate::transaction::Error::Allocation { source })?;
        commits.push(commit);
    }
    Ok(())
}

/// The first of the commits and those that follow it.
pub(super) fn first(commits: Vec<WriteCommit>) -> Result<(WriteCommit, Vec<WriteCommit>)> {
    let mut commits = commits.into_iter();
    let first = commits.next().ok_or_else(|| {
        Error::new(Code::InternalError, "a divided XLS run published nothing")
            .with_format(FileFormat::Xls)
    })?;
    Ok((first, commits.collect()))
}
