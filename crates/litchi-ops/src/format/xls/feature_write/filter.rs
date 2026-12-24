//! Worksheet auto-filter assignments. Group column keys before applying the range.

use super::{
    Code, Data, Operation, Parent, Props, Result, SemanticLimits, WriteCommit, Xls, admit, error,
    feature_path, features, missing, native, parse_area, sf,
};
use crate::format::xls::owner::SheetHandle;
use litchi_xls::{
    sheet_features::edit::FilterColumn as Column, writer::AutoFilterConditionWrite as Operand,
};

pub(in crate::format::xls) mod criteria;
mod evaluate;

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
            let c = criteria::parse(k, index, op, &value.to_string())?;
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
        for (_, name, arg) in admit(&features::AUTOFILTER_TABLE, operation, &rest)? {
            area = Some(range(name, &arg.text().unwrap_or_default())?);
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
        let key = changes.first().map_or_else(
            || rest.iter().next().map_or("range", |(k, _)| k.as_str()),
            |(_, k)| *k,
        );
        let unchanged_range =
            matches!(current, Some(Data::Autofilter(f, _)) if f.area == Some(area));
        if columns.iter().any(|c| c.extension.is_some())
            && (!changes.is_empty() || !unchanged_range)
        {
            return Err(criteria::unsupported(key));
        }
        if changes.is_empty() && (columns.is_empty() || unchanged_range) {
            let (commit, ()) = publish!(self, limits, |edit| edit
                .set_auto_filter(sheet, Some(area))
                .map_err(native)?);
            return Ok(commit);
        }
        for (c, k) in changes {
            if c.index > area.last_column - area.first_column {
                return Err(error(
                    Code::InvalidValue,
                    "the criterion is outside the XLS filter range",
                )
                .with_property_wire(k.to_owned()));
            }
            columns.retain(|p| p.index != c.index);
            columns.push(c);
        }
        if columns
            .iter()
            .any(|c| c.index > area.last_column - area.first_column)
        {
            return Err(criteria::unsupported(key));
        }
        columns.sort_unstable_by_key(|c| c.index);
        let handle = SheetHandle::at(self, sheet)?
            .ok_or_else(|| error(Code::PathNotFound, "the worksheet is missing"))?;
        let hidden = evaluate::hidden(&handle.value_grid()?, area, &mut columns);
        let mut edit = self.feature_edit(limits.max_snapshot_bytes())?;
        edit.set_filter_columns(sheet, area, &columns, &hidden)
            .map_err(|_| criteria::unsupported(key))?;
        self.publish_features(edit.commit().map_err(native)?, limits)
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
        edit.set_filter_range(sheet,area)
            .map_err(|_| error(Code::UnsupportedProperty,"the sheet filter cannot be changed here. Use the autofilter node to resize a range with criteria").with_property_wire(key))
    }
}
