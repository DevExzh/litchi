//! Convert explicitly typed BIFF cells on insertion and assignment.

use super::super::runs::Runs;
use super::{
    CellAppearance, CellAssignment, CellPlan, Code, Error, NativeValue as V, Reference, Result,
    SemanticLimits, WriteCommit, Xls, admit_cell_property, snapshot_limit,
};
use crate::format::workbook::cell_type::{self as types, CellType};
use crate::format::workbook::date::{self, DateFormat};
use crate::{Key, PropValue, Props};
use litchi_xls::cell_values::CellError;

pub(super) fn parse(key: &str, value: &PropValue<'_>) -> Result<CellType> {
    let (_, entry) = super::CELL_WRITE_TABLE.resolve("type")?;
    entry
        .prepare(super::Operation::Set, value, |_, value| {
            CellType::of(value).ok_or_else(|| Error::new(Code::InvalidValue, types::UNKNOWN))
        })
        .map_err(|error| error.with_property_wire(key))
}

pub(super) fn convert(
    file: &Xls,
    key: &str,
    kind: CellType,
    payload: &mut CellPlan,
    format: &mut Props<'_>,
) -> Result<()> {
    let invalid = |message| Error::new(Code::InvalidValue, message).with_property_wire(key);
    let conflict = |message| Error::new(Code::InvalidArgument, message).with_property_wire(key);
    let value = match std::mem::replace(&mut payload.assignment, CellAssignment::Noop) {
        CellAssignment::Value(value) => value,
        CellAssignment::Runs(runs) if kind == CellType::RichText => {
            payload.assignment = CellAssignment::Runs(runs);
            return Ok(());
        },
        CellAssignment::Runs(_) => return Err(conflict(types::RUNS_TYPE)),
        CellAssignment::Noop if kind == CellType::RichText => {
            return Err(
                Error::new(Code::MissingProperty, types::NEEDS_RUNS).with_property_wire("runs")
            );
        },
        CellAssignment::Noop => {
            return Err(Error::new(Code::MissingProperty, "type needs a cell value")
                .with_property_wire("value"));
        },
        CellAssignment::Formula(_) => return Err(conflict(types::NOT_FORMULA)),
        _ => return Err(conflict(types::NOT_CLEAR)),
    };
    let bad_bool = || invalid(types::BOOLEAN);
    let bad_date = || invalid(types::DATE);
    let result = match (kind, value) {
        (CellType::String | CellType::RichText, v) => {
            let text = match v {
                V::Text(s) => s,
                V::Number(n) => n.to_string(),
                V::Boolean(b) => if b { "TRUE" } else { "FALSE" }.into(),
                _ => return Err(invalid(types::ERROR_TEXT)),
            };
            if kind == CellType::RichText {
                payload.assignment = CellAssignment::Runs(Runs {
                    key: key.to_owned(),
                    format: None,
                    spans: vec![(text, Default::default())],
                });
                return Ok(());
            }
            V::Text(text)
        },
        (CellType::Number, v @ V::Number(_)) | (CellType::Boolean, v @ V::Boolean(_)) => v,
        (CellType::Number, V::Text(text)) => {
            let n = text
                .trim()
                .parse::<f64>()
                .ok()
                .filter(|v| v.is_normal() || v.to_bits() == 0)
                .ok_or_else(|| invalid(types::NUMBER))?;
            V::Number(n)
        },
        (CellType::Boolean, V::Text(text)) => {
            V::Boolean(types::boolean(&text).ok_or_else(bad_bool)?)
        },
        (CellType::Boolean, V::Number(v)) if v == 1.0 || v == 0.0 => V::Boolean(v == 1.0),
        (CellType::Boolean, _) => return Err(bad_bool()),
        (CellType::Error, v @ V::Error(_)) => v,
        (CellType::Error, V::Text(s)) => {
            let err = litchi_sheet::formula::ErrorValue::from_text(s.trim())
                .and_then(|v| CellError::new(v.code()).ok())
                .ok_or_else(|| invalid(types::ERROR_NAME))?;
            V::Error(err)
        },
        (CellType::Date, v) => {
            let (format_kind, serial) = match v {
                V::Number(n) if n >= 0.0 => (DateFormat::number(n), n),
                V::Text(text) => {
                    let epoch = super::super::node::styles(file)?.formatting.date_system()
                        == litchi_xls::DateSystem::Excel1904;
                    let (kind, serial) =
                        date::serial(&date::input(&text, key)?, epoch).ok_or_else(bad_date)?;
                    let serial = serial.ok_or_else(|| {
                        Error::new(
                            Code::UnsupportedProperty,
                            "the date precedes the workbook date system",
                        )
                        .with_property_wire(key)
                    })?;
                    (kind, serial)
                },
                _ => return Err(bad_date()),
            };
            if format.get(Key::wire("numberformat")).is_none() {
                format.push(Key::wire("numberformat"), format_kind.code());
            }
            V::Number(serial)
        },
        (CellType::Number, _) => return Err(invalid(types::NUMBER)),
        (CellType::Error, _) => return Err(invalid(types::ERROR)),
    };
    payload.staged_bytes = payload
        .staged_bytes
        .saturating_add(super::native_value_bytes(&result));
    payload.assignment = CellAssignment::Value(result);
    Ok(())
}

/// A new cell has no XF of its own. Consult the cached layout in the
/// same order that Excel resolves the number format.
pub(super) fn inherit(
    file: &Xls,
    sheet: usize,
    at: Reference,
    change: &mut CellAppearance,
) -> Result<()> {
    let Some(handle) = super::super::owner::SheetHandle::at(file, sheet)? else {
        return Ok(());
    };
    let source = handle.eager_worksheet()?;
    if let Some(xf) = source
        .row_layout(at.row())
        .and_then(|row| row.format_index())
        .or_else(|| {
            source
                .column_layout(at.column())
                .map(|col| col.format_index())
        })
    {
        let styles = super::super::node::styles(file)?;
        let code = crate::view::sheet::display::xls(styles.formatting, xf);
        if !code.eq_ignore_ascii_case("General") {
            change.number_format = Some(code.to_owned());
        }
    }
    Ok(())
}

pub(super) fn text_format(file: &Xls, xf: u16) -> bool {
    super::super::node::styles(file)
        .is_ok_and(|styles| crate::view::sheet::display::xls(styles.formatting, xf) == "@")
}

/// Keep a simultaneous number format separate from the scalar edit, as on add.
pub(super) fn prepare(
    file: &Xls,
    props: &Props<'_>,
    limits: &SemanticLimits,
) -> Result<(CellPlan, Option<CellAppearance>)> {
    if props.get(Key::wire("type")).is_none()
        && !(props.get(Key::wire("numberformat")).is_some()
            && props.get(Key::wire("value")).is_some())
    {
        return Ok((admit_cell_property(props, limits)?, None));
    }
    let mut kind = None;
    let mut values = Props::new();
    let mut format = Props::new();
    for (key, value) in props.iter() {
        if key.eq_ignore_ascii_case("type") {
            let parsed = parse(key.as_str(), value)?;
            if kind.replace((key.as_str(), parsed)).is_some() {
                return Err(super::duplicate_cell_property("type"));
            }
        } else if key.eq_ignore_ascii_case("numberformat") {
            format.push(key.reborrow(), value.reborrow());
        } else {
            values.push(key.reborrow(), value.reborrow());
        }
    }
    let mut plan = admit_cell_property(&values, limits)?;
    if let Some((key, ty)) = kind {
        if ty == CellType::RichText {
            return Err(
                Error::new(Code::UnsupportedProperty, "use runs to write XLS rich text")
                    .with_property_wire(key),
            );
        }
        if values.is_empty() {
            plan.assignment = CellAssignment::Retype(ty);
        } else {
            convert(file, key, ty, &mut plan, &mut format)?;
        }
    }
    let change = admit_cell_property(&format, limits)?;
    plan.staged_bytes = plan.staged_bytes.saturating_add(change.staged_bytes);
    let format = match change.assignment {
        CellAssignment::Format(change) => Some(change),
        _ => None,
    };
    Ok((plan, format))
}

pub(super) fn retype(
    file: &Xls,
    value: V,
    kind: CellType,
    format: &mut Option<CellAppearance>,
) -> Result<V> {
    if matches!(value, V::FormulaCache(_)) {
        return Err(
            Error::new(Code::UnsupportedProperty, types::STORED_FORMULA).with_property_wire("type")
        );
    }
    let mut plan = CellPlan {
        assignment: CellAssignment::Value(value),
        staged_bytes: 0,
    };
    let mut style = Props::new();
    convert(file, "type", kind, &mut plan, &mut style)?;
    if let Some(code) = style
        .get(Key::wire("numberformat"))
        .and_then(|v| v.as_text())
    {
        format.get_or_insert_default().number_format = Some(code.to_owned());
    }
    let CellAssignment::Value(next) = plan.assignment else {
        unreachable!("scalar conversion")
    };
    Ok(next)
}

pub(super) fn publish(
    file: &Xls,
    native: litchi_xls::Commit,
    cells: &[(usize, Reference)],
    change: &CellAppearance,
    limits: &SemanticLimits,
) -> Result<WriteCommit> {
    let charge = native.patch().retained_bytes();
    if charge > limits.max_snapshot_bytes() {
        return Err(snapshot_limit(charge, limits.max_snapshot_bytes()));
    }
    let styled = native
        .with_cell_appearance(cells, change)
        .map_err(super::super::feature_write::native)?;
    file.publish_features(styled, limits)
}

/// A retyped range can include clocks, dates and timestamps. Apply at most
/// one XF remap per distinct format, after publishing all the values.
#[derive(Default)]
pub(super) struct DateGroups(Vec<(CellAppearance, Vec<(usize, Reference)>)>);

impl DateGroups {
    pub(super) fn push(&mut self, cell: (usize, Reference), change: &CellAppearance) {
        if let Some((_, cells)) = self
            .0
            .iter_mut()
            .find(|(c, _)| c.number_format == change.number_format)
        {
            cells.push(cell);
        } else {
            self.0.push((change.clone(), vec![cell]));
        }
    }

    pub(super) fn publish(
        self,
        file: &Xls,
        native: litchi_xls::Commit,
        limits: &SemanticLimits,
    ) -> Result<WriteCommit> {
        let mut groups = self.0.into_iter();
        let Some((change, cells)) = groups.next() else {
            return super::finish_commit(file, native, 1, limits);
        };
        let mut commit = publish(file, native, &cells, &change, limits)?;
        for (change, cells) in groups {
            let budget = limits.with_snapshot_budget(
                limits
                    .max_snapshot_bytes()
                    .saturating_sub(commit.snapshot_bytes),
            );
            let next = commit.after.set_appearance(&cells, &change, &budget)?;
            commit.patch = super::StepPatch::Sequence(Box::new((commit.patch, next.patch)));
            commit.after = next.after;
            commit.snapshot_bytes += next.snapshot_bytes;
        }
        Ok(commit)
    }
}
