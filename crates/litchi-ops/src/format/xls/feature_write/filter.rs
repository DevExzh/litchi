//! Worksheet auto-filter assignments. Group column keys before applying the range.

use super::{
    Code, Data, Operation, Parent, Props, Result, SemanticLimits, StepPatch, WriteCommit, Xls,
    admit, error, feature_path, features, missing, native, parse_area, sf,
};
use crate::format::xls::{features::AutofilterKey, owner::SheetHandle};
use litchi_xls::{
    sheet_features::edit::FilterColumn as Column, writer::AutoFilterConditionWrite as Operand,
};

pub(in crate::format::xls) mod criteria;
mod evaluate;

fn unsupported(key: &str, message: impl Into<String>) -> crate::error::Error {
    error(Code::UnsupportedProperty, message).with_property_wire(key.to_owned())
}

/// Name the assignment that the state of the worksheet forbids, so that a
/// caller can skip it. Limits and damaged files keep their own code.
fn refusal(leaf: sf::edit::Error, key: &str) -> crate::error::Error {
    let refused = matches!(leaf, sf::edit::Error::Refused(_));
    let error = native(leaf);
    if !refused {
        return error;
    }
    if error.code() == Code::InvalidValue {
        return error.with_property_wire(key.to_owned());
    }
    unsupported(key, error.message())
}

fn range(key: &str, value: &str) -> Result<sf::Area> {
    parse_area(value)
        .filter(|a| a.first_row != u16::MAX)
        .ok_or_else(|| {
            error(
                Code::InvalidValue,
                "expected an XLS filter range with room for the drop-down arrows",
            )
            .with_property_wire(key.to_owned())
        })
}

impl Xls {
    pub(super) fn add_autofilter(
        &self,
        parent: &Parent,
        props: &Props<'_>,
        limits: &SemanticLimits,
    ) -> Result<(WriteCommit, litchi_core::selector::Path<'static>)> {
        let commit = self.filter(
            parent.sheet,
            None,
            parent.reference.as_deref(),
            props,
            limits,
        )?;
        Ok((commit, feature_path(parent.sheet, "autofilter", None)))
    }

    pub(super) fn filter(
        &self,
        sheet: usize,
        current: Option<&Data>,
        parent: Option<&str>,
        props: &Props<'_>,
        limits: &SemanticLimits,
    ) -> Result<WriteCommit> {
        let mut area = parent.and_then(parse_area);
        let mut columns = Vec::new();
        if let Some(Data::Autofilter(filter, stored)) = current {
            area = filter.area;
            columns = stored.clone();
        }
        let mut rest = Props::new();
        let mut changes: Vec<(Column, &str)> = Vec::new();
        for (key, value) in props.iter() {
            let k = key.as_str();
            let Some(suffix) = k
                .get(..8)
                .filter(|s| s.eq_ignore_ascii_case("criteria"))
                .map(|_| &k[8..])
            else {
                rest.push(key.reborrow(), value.reborrow());
                continue;
            };
            let (id, op) = suffix
                .split_once('.')
                .map_or((suffix, None), |(i, o)| (i, Some(o)));
            let index = id.parse::<u16>().ok().filter(|i| *i < 256).ok_or_else(|| {
                error(Code::InvalidValue, "XLS filter offsets run from 0 to 255")
                    .with_property_wire(k.to_owned())
            })?;
            let raw = value.to_string();
            // An extended filter can only be set to what a read reports.
            let extended = columns.iter().find(|c| {
                c.index == index
                    && c.extension.is_some()
                    && op.is_none()
                    && criteria::render(c).as_deref() == Some(raw.as_str())
            });
            let c = match extended {
                Some(c) => c.clone(),
                None => match criteria::parse(k, index, op, &raw)? {
                    Some(c) => c,
                    None => continue,
                },
            };
            if let Some((prev, name)) = changes.iter_mut().find(|(p, _)| p.index == index) {
                if op.is_none()
                    || !name.contains('.')
                    || name.eq_ignore_ascii_case(k)
                    || prev.rank.is_some()
                    || c.rank.is_some()
                    || !matches!(prev.conditions[1], Operand::None)
                    || !matches!(c.conditions[1], Operand::None)
                {
                    return Err(
                        error(Code::InvalidArgument, "conflicting XLS filter criteria")
                            .with_property_wire(k.to_owned()),
                    );
                }
                prev.or = true;
                let [second, _] = c.conditions;
                prev.conditions[1] = second;
            } else {
                changes.push((c, k));
            }
        }
        let operation = if current.is_some() {
            Operation::Set
        } else {
            Operation::Add
        };
        let mut reapply = None;
        for (id, name, arg) in admit(&features::AUTOFILTER_TABLE, operation, &rest)? {
            if id == AutofilterKey::Reapply {
                reapply = Some(arg.flag());
            } else {
                area = Some(range(name, &arg.text().unwrap_or_default())?);
            }
        }
        let area = area.ok_or_else(|| missing("range", "an auto-filter needs a range"))?;
        if area.first_row == u16::MAX
            || area.first_row > area.last_row
            || area.first_column > area.last_column
            || area.last_column > 255
        {
            return Err(error(
                Code::InvalidValue,
                "the filter range is outside the XLS grid",
            )
            .with_property_wire("range"));
        }
        let width = area.last_column - area.first_column + 1;
        if let Some((_, k)) = changes.iter().find(|(c, _)| c.index >= width) {
            return Err(error(
                Code::InvalidValue,
                format!("the filter range has {width} columns, counted from criteria0"),
            )
            .with_property_wire((*k).to_owned()));
        }
        // Setting what the filter already holds changes nothing, not even
        // the rows shown or hidden by hand since it was applied.
        changes.retain(|(c, _)| match columns.iter().find(|p| p.index == c.index) {
            Some(old) => {
                let text = criteria::render(c);
                text.is_none() || text != criteria::render(old)
            },
            None => !criteria::is_clear(c),
        });
        let unchanged_range =
            matches!(current, Some(Data::Autofilter(f, _)) if f.area == Some(area));
        let idle = changes.is_empty() && unchanged_range && reapply != Some(true);
        let range_key = rest
            .iter()
            .map(|(k, _)| k.as_str())
            .find(|k| unchanged_range || !k.eq_ignore_ascii_case("reapply"))
            .unwrap_or("range");
        let key = changes.first().map_or(range_key, |(_, k)| *k);
        if !idle && columns.iter().any(|c| c.extension.is_some()) {
            return Err(unsupported(
                key,
                "the worksheet has an extended filter (a list, color, icon or date), which is read-only",
            ));
        }
        if idle || changes.is_empty() && columns.is_empty() {
            let (commit, ()) = publish!(self, limits, |edit| edit
                .set_auto_filter(sheet, Some(area))
                .map_err(|e| refusal(e, key))?);
            return Ok(commit);
        }
        for (c, _) in changes {
            columns.retain(|p| p.index != c.index);
            if !criteria::is_clear(&c) {
                columns.push(c);
            }
        }
        if let Some(c) = columns.iter().find(|c| c.index >= width) {
            return Err(unsupported(
                range_key,
                format!(
                    "the new range leaves out the column of criteria{}: clear that criterion first",
                    c.index
                ),
            ));
        }
        columns.sort_unstable_by_key(|c| c.index);
        let mut edit = self.feature_edit(limits.max_snapshot_bytes())?;
        let apply = reapply != Some(false);
        let mut hidden = vec![None; usize::from(area.last_row - area.first_row)];
        let mut unknown = 0;
        // A ranking stores the number at its cutoff.
        if apply || columns.iter().any(|c| c.rank.is_some()) {
            let handle = SheetHandle::at(self, sheet)?
                .ok_or_else(|| error(Code::PathNotFound, "the worksheet is missing"))?;
            let uncalculated = edit.uncalculated(sheet, area).map_err(native)?;
            let rows = evaluate::hidden(&handle.value_grid()?, area, &mut columns, &uncalculated);
            if apply {
                unknown = rows.iter().filter(|row| row.is_none()).count();
                hidden = rows;
            }
        }
        edit.set_filter_columns(sheet, area, &columns, &hidden)
            .map_err(|e| refusal(e, key))?;
        let mut commit = self.publish_features(edit.commit().map_err(native)?, limits)?;
        if unknown > 0
            && let StepPatch::Features(patch) = commit.patch
        {
            commit.patch = StepPatch::Filtered(patch, unknown);
        }
        Ok(commit)
    }
}

/// A sheet filter can use the current extent, an explicit rectangle, or no range.
#[derive(Clone, Copy, Debug)]
pub(in crate::format::xls) enum SheetFilter {
    Used,
    Explicit(Option<sf::Area>),
}

impl SheetFilter {
    pub(in crate::format::xls) fn parse(key: &str, text: &str) -> Result<Self> {
        Ok(match text.trim().to_ascii_lowercase().as_str() {
            "false" | "none" | "" | "0" => Self::Explicit(None),
            "true" | "1" => Self::Used,
            _ => Self::Explicit(Some(range(key, text)?)),
        })
    }

    pub(in crate::format::xls) fn stage(
        self,
        edit: &mut sf::edit::Edit,
        sheet: usize,
        key: &str,
    ) -> Result<()> {
        let area = match self {
            Self::Explicit(a) => a,
            Self::Used => Some(
                edit.used_area(sheet)
                    .map_err(native)?
                    .unwrap_or(sf::Area::cell(0, 0)),
            ),
        };
        edit.set_filter_range(sheet, area)
            .map_err(|e| refusal(e, key))
    }
}
