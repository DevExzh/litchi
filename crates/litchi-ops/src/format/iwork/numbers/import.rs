//! Import into one existing table. A sheet can have several tables, so a
//! target always identifies the table, even for an empty source.

use crate::import::{Origin, Summary, Table, Value, Written};
use crate::path::PathArg;
use crate::transaction::SemanticLimits;
use crate::{Code, Result};
use litchi_core::FileFormat;
use litchi_numbers::formula::Expression;
use litchi_numbers::table::At;
use litchi_numbers::table::cells::{Change, Input};

use super::{
    Address, Cells, Chain, Commit, EditError, Iwork, Numbers, Owner, cell_address, cells_error,
    commit_cells, edit_error, empty_cell, finish, node_at, refusal,
};

fn target(file: &Iwork, path: &PathArg<'_>) -> Result<(Origin, usize)> {
    let (address, cell) = match node_at::<Numbers>(file, path) {
        Ok(node) if node.item().type_name() == "table" => {
            let [sheet, table, _, _] = node.item().leaf();
            (
                Address {
                    sheet: sheet as usize,
                    table: table as usize,
                    row: 0,
                    column: 0,
                },
                false,
            )
        },
        Ok(node) if node.item().type_name() == "cell" => (cell_address(&node), true),
        Ok(_) => {
            return Err(refusal(
                Code::InvalidArgument,
                "Numbers import needs a table or origin cell such as /sheet[1]/table[1]/B2",
            ));
        },
        Err(error) if error.code() == Code::PathNotFound => {
            (empty_cell(file, path.path()).ok_or(error)?, true)
        },
        Err(error) => return Err(error),
    };
    Ok((
        Origin {
            sheet: address.sheet,
            row: address.row,
            column: address.column,
            cell,
        },
        address.table,
    ))
}

pub(crate) fn origin(file: &Iwork, path: &PathArg<'_>) -> Result<Origin> {
    target(file, path)
        .map(|(origin, _)| origin)
        .map_err(|e| e.with_format(FileFormat::Numbers))
}

pub(crate) fn import(
    file: &Iwork,
    path: &PathArg<'_>,
    source: &Table,
    limits: &SemanticLimits,
) -> Result<(Commit, Summary)> {
    file.admit_edit()?;
    let (origin, index) = target(file, path)?;
    let package = Cells::package(file)
        .ok_or_else(|| refusal(Code::InternalError, "missing Numbers package"))?;
    let table = package
        .sheets()
        .get(origin.sheet)
        .and_then(|sheet| sheet.tables().nth(index))
        .ok_or_else(|| refusal(Code::PathNotFound, "missing Numbers table"))?;
    source.check_grid(
        origin.row,
        origin.column,
        table.row_count(),
        table.column_count(),
    )?;
    let mut summary = Summary::at(origin, source);
    let mut changes = Vec::new();
    changes
        .try_reserve_exact(source.fields().len())
        .map_err(|source| crate::transaction::Error::Allocation { source })?;
    for field in source.fields() {
        let at = At::new(origin.row + field.row, origin.column + field.column);
        let (change, written) = match &field.value {
            Value::Empty => (Change::clear(at), Written::Empty),
            Value::Text(range) => {
                let text = source.text(range);
                if source.decimal_start.is_some_and(|row| field.row >= row)
                    && let Ok(input) = Input::decimal(text)
                {
                    (Change::set(at, input), Written::Number)
                } else {
                    (
                        Change::set(at, Input::text(text).map_err(cells_error)?),
                        Written::Text,
                    )
                }
            },
            Value::Number { lexical, .. } => {
                let input = Input::decimal(source.text(lexical))
                    .map_err(|_| refusal(Code::InvalidValue, "invalid Numbers decimal"))?;
                (Change::set(at, input), Written::Number)
            },
            Value::Bool(value) => (Change::set(at, Input::boolean(*value)), Written::Boolean),
            Value::Date { days, seconds, .. } => {
                // The parser counts days from 1970. Numbers counts seconds from 2001.
                let input = Input::date((*days as f64 - 11_323.0) * 86_400.0 + seconds)
                    .map_err(|_| refusal(Code::InvalidValue, "invalid Numbers date"))?;
                (Change::set(at, input), Written::Date)
            },
            Value::Formula(range) => {
                let expression = Expression::parse(source.text(range))
                    .map_err(|error| edit_error(EditError::Formula(error)))?;
                (Change::set_formula(at, expression), Written::Formula)
            },
        };
        changes.push(change);
        summary.count(written);
    }
    let mut chain = Chain::new(package.clone());
    commit_cells(&mut chain, [((origin.sheet, index), changes)].into())?;
    let commit = finish(
        file,
        chain.changed,
        Owner::Numbers(chain.package),
        chain.patches,
        1,
        limits,
    )?;
    Ok((commit, summary))
}
