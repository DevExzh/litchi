//! Sheet and A1 range value sorts.

use super::node::{Item, Node, SheetHandle};
use super::write::Commit;
use super::{Nav, Xlsx};
use crate::node::spec::PropSpec;
use crate::registry::{Access, Constraint, Entry, Operation, Table};
use crate::target::TargetArg;
use crate::transaction::SemanticLimits;
use crate::value::{Scalar, ValueType};
use crate::{Code, Error, Props, Result};
use litchi_core::FileFormat;
use litchi_xlsx::{ColumnIndex, Rect, sort::SortState};

pub(super) static TABLE: Table<usize, 2, 0> = Table::new(
    [
        Entry {
            spec: PropSpec::new("sort", ValueType::Text),
            access: Access::Set(0),
            constraint: Constraint::None,
            clear: false,
        },
        Entry {
            spec: super::spec::write_only("sortHeader", ValueType::Bool),
            access: Access::Set(1),
            constraint: Constraint::None,
            clear: false,
        },
    ],
    [],
);

fn parse(text: &str) -> Result<Vec<(ColumnIndex, bool)>> {
    let invalid = || {
        Error::new(
            Code::InvalidValue,
            "expected sort columns such as A asc,B desc or none",
        )
    };
    let mut keys = Vec::new();
    if !text.trim().is_empty() && !text.trim().eq_ignore_ascii_case("none") {
        for field in text.split(',') {
            let mut words = field
                .split(|c: char| c == ':' || c.is_ascii_whitespace())
                .filter(|s| !s.is_empty());
            let col = words.next().ok_or_else(invalid)?;
            if col.starts_with('$') || col.eq_ignore_ascii_case("asc") {
                return Err(invalid());
            }
            let column = ColumnIndex::from_a1(col).map_err(|_| invalid())?;
            let direction = words.next().unwrap_or("asc");
            let desc = direction.eq_ignore_ascii_case("desc");
            if words.next().is_some()
                || !desc && !direction.eq_ignore_ascii_case("asc")
                || keys.len() == 64
            {
                return Err(invalid());
            }
            keys.push((column, desc));
        }
    }
    Ok(keys)
}

#[cold]
pub(super) fn set(
    file: &Xlsx,
    target: TargetArg<'_>,
    props: Props<'_>,
    limits: &SemanticLimits,
    mut prior: Option<(&mut super::write::SortSource, (&mut Vec<Error>, usize))>,
) -> Result<Commit> {
    let mut rest = Props::new();
    let mut protection = Props::new();
    let mut keys = None;
    let mut header = None;
    let mut names = [None, None];
    for (key, value) in props {
        let Some((i, entry)) = TABLE.lookup(key.as_str()) else {
            if key.eq_ignore_ascii_case("protect") {
                protection.push(key, value);
            } else {
                rest.push(key, value);
            }
            continue;
        };
        let named = |e: Error| {
            e.with_property_wire(key.as_str().to_owned())
                .with_format(FileFormat::Xlsx)
        };
        if names[i].replace(key.as_str().to_owned()).is_some() {
            return Err(named(Error::new(
                Code::InvalidValue,
                "duplicate sort property",
            )));
        }
        entry
            .prepare(Operation::Set, &value, |_, v| {
                match v {
                    Some(Scalar::Text(text)) => keys = Some(parse(text)?),
                    Some(Scalar::Bool(b)) => header = Some(b),
                    _ => return Err(Error::new(Code::InvalidValue, "invalid sort value")),
                }
                Ok(())
            })
            .map_err(named)?;
    }
    let unsupported = |message| {
        Error::new(Code::UnsupportedProperty, message)
            .with_property_wire(
                names[0]
                    .as_deref()
                    .or(names[1].as_deref())
                    .unwrap_or("sort"),
            )
            .with_format(FileFormat::Xlsx)
    };
    let keys = keys.ok_or_else(|| unsupported("sortHeader requires sort"))?;
    if rest.iter().any(|(k, _)| k.eq_ignore_ascii_case("merge")) {
        return Err(unsupported("sorting and merging cannot be combined"));
    }
    let path = target
        .path()
        .ok_or_else(|| unsupported("sort requires a sheet or range path"))?;
    let node = crate::path::resolve::get(&Nav::new(file), path)?;
    let position = node.sheet_position();
    let area = match node.item() {
        Item::Sheet(_) => None,
        Item::Range(r) => Some(r.rect),
        _ => return Err(unsupported("sort requires a sheet or range")),
    };
    drop(node);
    // A caller can sort a sheet and then protect it. A request to
    // disable protection instead belongs before the sort.
    if area.is_some() && !protection.is_empty() {
        return Err(unsupported(
            "set protection on a sheet separately from a range sort",
        ));
    }
    let protect = crate::format::workbook::settings::take(&protection, FileFormat::Xlsx)?
        .0
        .and_then(|change| change.protect);
    if protect == Some(false) {
        rest.extend(protection);
    }
    let max = limits.max_snapshot_bytes();
    let source = file.editor_for_write_with_snapshot_limit(max)?;
    // Resolve the original target before other sheet properties can rename
    // it. A newly assigned filter then supplies the implicit header.
    let (input, mut proof) = if rest.is_empty() {
        (source.clone(), 0)
    } else {
        let commit = file.set_with_limits(target, rest, limits)?;
        let bytes = commit.snapshot_bytes();
        (commit.into_parts().2, bytes)
    };
    let options = super::feature_write::part_edit_options(&input, max);
    let original = prior
        .as_ref()
        .map(|(old, _)| old.0.editor_for_write_with_snapshot_limit(max))
        .transpose()?;
    let fallback = original
        .as_ref()
        .zip(prior.as_mut())
        .map(|(book, (source, _))| {
            source.1.used = None;
            (book, &mut source.1)
        });
    let (native, skipped) = input
        .sort_rows_with_prior(position, area, &keys, header, options, fallback)
        .map_err(|e| {
            Error::from(e)
                .with_format(FileFormat::Xlsx)
                .with_property_wire(names[0].as_deref().unwrap_or("sort"))
        })?;
    proof = proof.saturating_add(native.patch().retained_bytes());
    let mut after = native.into_package();
    if protect == Some(true) {
        let mut edit = after.edit_worksheet_settings(options)?;
        edit.set(
            position,
            &litchi_xlsx::sheet::settings::Change {
                protect,
                ..Default::default()
            },
        )?;
        let locked = edit.commit()?;
        proof = proof.saturating_add(locked.patch().retained_bytes());
        after = locked.into_package();
    }
    let changed = !source.same_content(&after)?;
    let mut commit = file.publish_with_limit(source, after, changed, proof, max)?;
    if let Some((source, (warnings, index))) = prior
        && let Some(at) = source.1.used
    {
        let message = format!(
            "Sort used the saved result for {at} from before this batch. Recalculate and sort again to use updated values."
        );
        warnings.push(
            Error::new(Code::RefreshFailed, message)
                .with_format(FileFormat::Xlsx)
                .with_property_wire(names[0].as_deref().unwrap_or("sort"))
                .with_item(index),
        );
    }
    commit.skipped_anchors = skipped;
    Ok(commit)
}

fn display(state: &SortState) -> Option<(Rect, String)> {
    let (range, keys) = state.row_keys()?;
    let mut value = String::new();
    for (col, desc) in keys {
        if !value.is_empty() {
            value.push(',');
        }
        value.push_str(&col.a1());
        value.push_str(if desc { ":desc" } else { ":asc" });
    }
    Some((range, value))
}

impl SheetHandle {
    pub(super) fn sort(&self) -> Result<Option<(Rect, String)>> {
        if !self.is_grid() {
            return Ok(None);
        }
        let state = match self {
            Self::Eager { sheet, .. } => sheet.sort_state()?,
            Self::Source { sheet } => sheet.sort_state()?,
        };
        state
            .as_ref()
            .map(|s| {
                display(s).ok_or_else(|| {
                    Error::new(Code::UnsupportedProperty, "unsupported sort criteria")
                })
            })
            .transpose()
    }
}

impl Node<'_> {
    pub(super) fn range_sort(&self, area: Rect, requested: Option<&str>) -> Result<Option<String>> {
        if requested.is_some_and(|key| !key.eq_ignore_ascii_case("sort")) {
            return Ok(None);
        }
        let Some(sheet) = SheetHandle::at(self.file(), self.sheet_position())? else {
            return Ok(None);
        };
        let matches = |r: Rect| {
            r == area
                || (r.union(area) == area
                    && r.columns() == area.columns()
                    && r.end() == area.end()
                    && r.rows() + 1 == area.rows())
        };
        if let Ok(Some((r, value))) = sheet.sort()
            && matches(r)
        {
            return Ok(Some(value));
        }
        for table in sheet.tables().unwrap_or_default() {
            if let Some(state) = table.table().sort_state.as_ref()
                && let Some((r, value)) = display(state)
                && matches(r)
            {
                return Ok(Some(value));
            }
        }
        Ok(None)
    }
}
