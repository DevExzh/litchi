//! Worksheet slicer properties and pivot resolution.
use super::{
    Code, Commit, Data, Item, Kind, Props, Result, SemanticLimits, TargetArg, Xlsx, authored,
    error, part_edit_options,
};
use crate::node::{Value, spec::PropSpec};
use crate::value::{
    Scalar,
    ValueType::{self, Int, Text},
};
use litchi_xlsx::slicer::{Change, Control};
use std::borrow::Cow;

const fn writable(name: &'static str, ty: ValueType, set: bool) -> PropSpec {
    let mut spec = PropSpec::new(name, ty);
    spec.access.set = set;
    spec.access.add = true;
    spec
}

pub(crate) static PROPS: &[PropSpec] = &[
    writable("name", Text, true),
    PropSpec::new("cache", Text),
    writable("caption", Text, true),
    writable("columnCount", Int, true),
    writable("rowHeight", Int, true),
    writable("pivotTable", Text, true),
    writable("field", Text, false),
    PropSpec::new("pivotCacheId", Int),
    PropSpec::new("itemCount", Int),
    writable("style", Text, true),
    writable("position", Text, true),
];

pub(crate) fn value(control: &Control, i: usize) -> Option<Value<'_>> {
    let v = &control.view;
    let cache = control.binding.as_deref();
    let text = match i {
        0 => &v.name,
        1 => &v.cache,
        2 => v.caption.as_ref()?,
        3 => return Some(Value::Int(v.column_count.into())),
        4 => return Some(Value::Int(v.row_height.into())),
        5 => cache?.pivot_table.as_ref()?,
        6 => &cache?.field,
        7 => return Some(Value::Int(cache?.pivot_cache_id?.into())),
        8 => return Some(Value::Int(cache?.item_count?.into())),
        9 => v.style.as_ref()?,
        10 => return Some(Value::Text(Cow::Owned(control.position?.to_string()))),
        _ => return None,
    };
    Some(Value::Text(Cow::Borrowed(text)))
}

static ALIASES: &[(&str, usize)] = &[("source", 5), ("pivot", 5), ("tableName", 5), ("column", 6)];

fn index(key: &str) -> Option<usize> {
    PROPS
        .iter()
        .position(|p| p.name.eq_ignore_ascii_case(key))
        .or_else(|| {
            ALIASES
                .iter()
                .find(|(k, _)| k.eq_ignore_ascii_case(key))
                .map(|(_, i)| *i)
        })
}

impl Xlsx {
    fn slicer_source(&self, sheet: usize, name: &str) -> Result<(usize, usize)> {
        if name.starts_with('/') {
            if let Some(node) = self.feature_target(&TargetArg::parse(name)?)?
                && let Item::Feature(f) = node.item()
                && f.kind == Kind::PivotTable
            {
                return Ok((node.sheet_position(), f.index as usize));
            }
        } else {
            for f in self.features_of(sheet, Kind::PivotTable)? {
                if let Data::Pivot(report) = &f.data
                    && report.table.name.eq_ignore_ascii_case(name)
                {
                    return Ok((sheet, f.index as usize));
                }
            }
        }
        Err(error(
            Code::InvalidValue,
            "expected a pivot table name or path",
        ))
    }

    pub(super) fn write_slicer(
        &self,
        sheet: usize,
        existing: Option<&super::Feature>,
        props: &Props<'_>,
        limits: &SemanticLimits,
    ) -> Result<(Commit, super::Path<'static>)> {
        let current = existing.and_then(|f| match &f.data {
            Data::Slicer(control) => control.binding.as_ref()?.pivot_table.as_deref(),
            _ => None,
        });
        let mut keys = [None; PROPS.len()];
        let mut change = Change::default();
        let mut pivot = None;
        let mut field = None;
        for (key, v) in props.iter() {
            let key = key.as_str();
            let Some(i) = index(key).filter(|&i| {
                if existing.is_some() {
                    PROPS[i].access.set
                } else {
                    PROPS[i].access.add
                }
            }) else {
                return Err(error(
                    Code::UnsupportedProperty,
                    "unknown or read-only slicer property",
                )
                .with_property_wire(key));
            };
            if keys[i].replace(key).is_some() {
                return Err(error(Code::InvalidArgument, "duplicate slicer property")
                    .with_property_wire(key));
            }
            v.with_coerced(PROPS[i].ty, |v| {
                match (i, v) {
                    (0, Some(Scalar::Text(v))) => change.name = Some(v.to_owned()),
                    (2, Some(Scalar::Text(v))) => change.caption = Some(v.to_owned()),
                    (3, Some(Scalar::Int(n))) if (1..=20000).contains(&n) => {
                        change.column_count = Some(n as u32)
                    },
                    (4, Some(Scalar::Int(n))) if (1..=i64::from(i32::MAX)).contains(&n) => {
                        change.row_height = Some(n as u32)
                    },
                    (5, Some(Scalar::Text(v))) if Some(v) == current => {},
                    (5, Some(Scalar::Text(v))) => pivot = Some(self.slicer_source(sheet, v)?),
                    (6, Some(Scalar::Text(v))) => field = Some(v.to_owned()),
                    (9, Some(Scalar::Text(v))) => change.style = Some(v.to_owned()),
                    (10, Some(Scalar::Text(v))) => {
                        change.position =
                            Some(litchi_xlsx::Address::from_a1(v).map_err(|_| {
                                error(Code::InvalidValue, "expected a cell address")
                            })?)
                    },
                    _ => return Err(error(Code::InvalidValue, "invalid slicer value")),
                }
                Ok(())
            })
            .map_err(|e| e.with_property_wire(key))?;
        }
        let maximum = limits.max_snapshot_bytes();
        let base = self.editor_for_write_with_snapshot_limit(maximum)?;
        let options = part_edit_options(&base, maximum);
        let missing = |name| {
            error(
                Code::MissingProperty,
                "slicer requires a pivotTable and field",
            )
            .with_property_wire(name)
        };
        let (commit, i) = match existing.map(|f| f.index as usize) {
            None => base.add_pivot_slicer(
                sheet,
                pivot.ok_or_else(|| missing("pivotTable"))?,
                field.as_deref().ok_or_else(|| missing("field"))?,
                &change,
                options,
            ),
            Some(i) => base
                .edit_slicer(sheet, i, Some(&change), pivot, options)
                .map(|c| (c, i)),
        }
        .map_err(|e| {
            let litchi_xlsx::Error::Refused(r) = &e else {
                return authored(e);
            };
            // A different pivot may not have the original field. Only the
            // pivot reference was supplied when retargeting an existing view.
            let missing_field = existing.is_some() && r.operation() == "field";
            let code = if !missing_field && r.kind() == litchi_core::edit::RefusalKind::InvalidValue
            {
                Code::InvalidValue
            } else {
                Code::UnsupportedProperty
            };
            let key = index(if missing_field {
                "pivotTable"
            } else {
                r.operation()
            })
            .and_then(|i| keys[i])
            .or_else(|| props.iter().next().map(|(k, _)| k.as_str()))
            .unwrap_or("pivotTable");
            error(code, r.reason()).with_property_wire(key)
        })?;
        let bytes = commit.patch().retained_bytes();
        let changed = commit.diagnostics().changed();
        let commit =
            self.publish_with_limit(base, commit.into_package(), changed, bytes, maximum)?;
        Ok((commit, super::feature_path(sheet, "slicer", Some(i))))
    }
}
