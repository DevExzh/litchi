//! BIFF cell type conversion and simultaneous number format assignments.

use super::{
    CellAppearance, CellAssignment, Code, Error, FileFormat, NativeValue, Props, Reference, Result,
    SemanticLimits, WriteCommit, Xls, admit_cell_property, snapshot_limit,
};
use crate::format::workbook::cell_type::{self as rules, CellType};
use litchi_xls::cell_values::CellError;

pub(super) fn invalid(message: &'static str) -> Error {
    Error::new(Code::InvalidValue, message)
        .with_property_wire("type")
        .with_format(FileFormat::Xls)
}

pub(super) fn conflict(message: &'static str) -> Error {
    Error::new(Code::InvalidArgument, message)
        .with_property_wire("type")
        .with_format(FileFormat::Xls)
}

pub(super) fn spelled(props: &Props<'_>, error: Error) -> Error {
    match props
        .iter()
        .find(|(key, _)| key.eq_ignore_ascii_case("type"))
    {
        Some((key, _)) => error.with_property_wire(key.as_str()),
        None => error,
    }
}

pub(super) fn unsupported(props: &Props<'_>, message: &'static str) -> Error {
    spelled(
        props,
        Error::new(Code::UnsupportedProperty, message).with_format(FileFormat::Xls),
    )
}

pub(super) fn text_format(file: &Xls, xf: u16) -> bool {
    super::super::node::styles(file)
        .is_ok_and(|styles| crate::view::sheet::display::xls(styles.formatting, xf) == "@")
}

pub(super) fn convert(value: NativeValue, kind: CellType) -> Result<NativeValue> {
    use NativeValue::{Blank, Boolean, Error as Fault, FormulaCache, Number, Text};
    Ok(match (kind, value) {
        (_, Blank) => return Err(conflict(rules::NOT_CLEAR)),
        (_, FormulaCache(_)) => {
            return Err(Error::new(Code::UnsupportedProperty, rules::STORED_FORMULA)
                .with_property_wire("type")
                .with_format(FileFormat::Xls));
        },
        (CellType::String, Text(s)) => Text(s),
        (CellType::String, Number(n)) => Text(n.to_string()),
        (CellType::String, Boolean(on)) => Text(if on { "TRUE" } else { "FALSE" }.to_owned()),
        (CellType::String, _) => return Err(invalid(rules::ERROR_TEXT)),
        (CellType::Number | CellType::Date, Number(n)) => Number(n),
        (CellType::Number | CellType::Date, Text(s)) => {
            let number = s
                .trim()
                .parse()
                .ok()
                .and_then(crate::import::workbook_number);
            if kind == CellType::Date && crate::import::date(s.trim()).is_some() {
                return Err(Error::new(
                    Code::UnsupportedProperty,
                    "XLS stores a date as a serial number with a date number format",
                )
                .with_property_wire("type")
                .with_format(FileFormat::Xls));
            }
            Number(number.ok_or_else(|| invalid(rules::NUMBER))?)
        },
        (CellType::Number | CellType::Date, _) => return Err(invalid(rules::NUMBER)),
        (CellType::Boolean, Boolean(b)) => Boolean(b),
        (CellType::Boolean, Number(n @ (0.0 | 1.0))) => Boolean(n == 1.0),
        (CellType::Boolean, Text(s)) => {
            Boolean(rules::boolean(&s).ok_or_else(|| invalid(rules::BOOLEAN))?)
        },
        (CellType::Boolean, _) => return Err(invalid(rules::BOOLEAN)),
        (CellType::Error, Fault(e)) => Fault(e),
        (CellType::Error, Text(s)) => {
            let code = match s.trim() {
                "#NULL!" => 0,
                "#DIV/0!" => 7,
                "#VALUE!" => 15,
                "#REF!" => 23,
                "#NAME?" => 29,
                "#NUM!" => 36,
                "#N/A" => 42,
                "#GETTING_DATA" => 43,
                _ => return Err(invalid(rules::ERROR_NAME)),
            };
            Fault(CellError::new(code).map_err(|_| invalid(rules::ERROR_NAME))?)
        },
        (CellType::Error, _) => return Err(invalid(rules::ERROR)),
        (CellType::RichText, _) => unreachable!("rich text uses runs"),
    })
}

type Format = (CellAppearance, usize);

pub(super) fn split_format<'a>(
    props: &'a Props<'_>,
    limits: &SemanticLimits,
) -> Result<(Option<Props<'a>>, Option<Format>)> {
    if !props
        .iter()
        .any(|(k, _)| k.eq_ignore_ascii_case("numberformat"))
        || !props
            .iter()
            .any(|(k, _)| k.eq_ignore_ascii_case("value") || k.eq_ignore_ascii_case("type"))
    {
        return Ok((None, None));
    }
    let (format, payload): (Props<'_>, Props<'_>) = props
        .iter()
        .map(|(k, v)| (k.reborrow(), v.reborrow()))
        .partition(|(k, _)| k.eq_ignore_ascii_case("numberformat"));
    let plan = admit_cell_property(&format, limits)?;
    let CellAssignment::Format(change) = plan.assignment else {
        unreachable!("number format")
    };
    Ok((Some(payload), Some((change, plan.staged_bytes))))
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
