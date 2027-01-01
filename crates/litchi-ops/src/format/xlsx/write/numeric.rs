//! Resolve untyped numeric CLI values against the original styles of all targets.

use super::{Address, CellAssignments, CellTarget, Result, SheetHandle, Xlsx, native_error, xlsx};
use xlsx::cell::{Content, Value};

#[derive(Debug, Clone)]
pub(super) struct Inferred {
    number: Content,
    text: Vec<bool>,
}

pub(super) fn prepare(
    file: &Xlsx,
    targets: &[CellTarget],
    operation: &CellAssignments,
    (number, token): (f64, &str),
) -> Result<Option<Box<Inferred>>> {
    if operation
        .number_format
        .as_ref()
        .and_then(|code| code.as_deref())
        == Some("@")
    {
        return Ok(None);
    }
    let mut text = Vec::new();
    if operation.number_format.is_none() {
        let mut sheet = None;
        let mut position = None;
        for target in targets {
            if position != Some(target.sheet) {
                sheet = SheetHandle::at(file, target.sheet)?;
                position = Some(target.sheet);
            }
            let format = match &sheet {
                Some(handle) => handle.effective_format(target.address)?,
                None => None,
            };
            text.push(crate::view::sheet::display::xlsx(format.as_ref()) == "@");
        }
    }
    let number = parse((number, token))?;
    Ok(Some(Box::new(Inferred { number, text })))
}

pub(super) fn parse((number, token): (f64, &str)) -> Result<Content> {
    let lexical = if crate::import::canonical_number(token) {
        token.to_owned()
    } else {
        number.to_string()
    };
    Ok(Content::Value(Value::Number(
        xlsx::cell::Number::new(lexical).map_err(native_error)?,
    )))
}

pub(super) fn set(
    sheet: &mut xlsx::workbook::edit::Sheet<'_>,
    at: Address,
    inferred: Option<&Inferred>,
    index: usize,
    content: &Content,
) -> Result<()> {
    let content = match inferred {
        Some(input) if input.text.get(index) != Some(&true) => &input.number,
        _ => content,
    };
    assign(sheet, at, content)
}

pub(super) fn assign(
    sheet: &mut xlsx::workbook::edit::Sheet<'_>,
    at: Address,
    content: &Content,
) -> Result<()> {
    // SpreadsheetML preserves the producer's decimal spelling.
    if let Content::Value(Value::Number(number)) = content
        && let xlsx::State::Cell {
            content: xlsx::Cell::Value(Value::Number(stored)),
            ..
        } = sheet.state(at).map_err(native_error)?
        && crate::import::same_decimal(number.as_str().trim(), stored.as_str().trim())
    {
        return Ok(());
    }
    sheet.set(at, content.clone()).map_err(native_error)?;
    Ok(())
}
