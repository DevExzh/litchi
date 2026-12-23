//! Sheet-local Print_Titles is the union of up to two absolute bands.

use super::{Edit, Error, Limits, Result};
use crate::formula::{BinaryOperator, MemoryKind, ParsedFormula, Parser, Range, Token};
use litchi_sheet::{Column, Row};

const LAST_ROW: u32 = Row::LAST.get();
const LAST_COL: u32 = Column::LAST.get();
const EXISTING: Error = Error::UnsupportedFeature("cannot edit the existing Print_Titles formula");
const ROWS: Error = Error::Unrecognized {
    typ: "printTitleRows",
    val: "expected an inclusive row band such as 1:2",
};
const COLS: Error = Error::Unrecognized {
    typ: "printTitleCols",
    val: "expected an inclusive column band such as A:B",
};

impl Edit {
    /// Repeat the specified inclusive rows and/or columns on every printed page.
    /// Omitted bands remain unchanged. Accepts `1:2`, `A:B` and absolute references.
    ///
    /// # Errors
    /// Refuses an invalid band, missing worksheet or ambiguous existing formula.
    pub fn set_print_titles(
        &mut self,
        sheet: usize,
        rows: Option<&str>,
        columns: Option<&str>,
    ) -> Result<()> {
        self.staged.worksheet(sheet)?;
        let mut bands = Vec::with_capacity(2);
        if let Some(cols) = columns {
            let (a, b) = cols.split_once(':').ok_or(COLS)?;
            let column = |v| Column::from_a1(v).map(Column::get).map_err(|_error| COLS);
            let band = Range::new(0, LAST_ROW, column(a)?, column(b)?).map_err(|_error| COLS)?;
            if whole_rows(&band) {
                return Err(COLS);
            }
            bands.push(band);
        }
        if let Some(rows) = rows {
            let (a, b) = rows.split_once(':').ok_or(ROWS)?;
            let row = |v: &str| {
                let v = v.strip_prefix('$').unwrap_or(v);
                if !v.bytes().all(|b| b.is_ascii_digit()) {
                    return Err(ROWS);
                }
                v.parse::<u32>()
                    .ok()
                    .and_then(|n| n.checked_sub(1))
                    .ok_or(ROWS)
            };
            let band = Range::new(row(a)?, row(b)?, 0, LAST_COL).map_err(|_error| ROWS)?;
            if whole_columns(&band) {
                return Err(ROWS);
            }
            bands.push(band);
        }
        if bands.is_empty() {
            return Err(Error::InvalidFormat("expected a print title band"));
        }
        let parts = crate::cell_values::names::rewrite(
            self.staged.opc(),
            self.staged.raw_limits(),
            "Print_Titles",
            Some(sheet),
            Some((sheet, &bands)),
            Some(litchi_sheet::names::BuiltinName::PrintTitles),
        )?;
        for (uri, bytes) in parts {
            self.staged.replace_blob(&uri, bytes)?;
        }
        Ok(())
    }
}

fn whole_rows(r: &Range) -> bool {
    r.col_first == 0 && r.col_last == LAST_COL
}

fn whole_columns(r: &Range) -> bool {
    r.row_first == 0 && r.row_last == LAST_ROW
}

pub(crate) fn merge(
    old: ParsedFormula,
    xti: u16,
    changes: &[Range],
    limits: Limits,
) -> Result<Option<Vec<Range>>> {
    let tokens = Parser::with_extra(&old.rgce, &old.rgcb, limits)
        .parse()
        .map_err(|_error| EXISTING)?;
    let area = |token: &Token| {
        let Token::AreaRef3d {
            sheet_index,
            row_first,
            row_last,
            col_first,
            col_last,
            row_first_relative: false,
            row_last_relative: false,
            col_first_relative: false,
            col_last_relative: false,
        } = *token
        else {
            return Err(EXISTING);
        };
        let range = Range::new(row_first, row_last, col_first, col_last)?;
        if sheet_index != xti || whole_rows(&range) == whole_columns(&range) {
            return Err(EXISTING);
        }
        Ok(range)
    };
    let mut bands = match tokens.as_slice() {
        [one] => vec![area(one)?],
        [one, two, Token::BinaryOp(BinaryOperator::Union)]
        | [
            Token::Memory {
                kind: MemoryKind::Function,
                ..
            },
            one,
            two,
            Token::BinaryOp(BinaryOperator::Union),
        ] => {
            let (a, b) = (area(one)?, area(two)?);
            if whole_rows(&a) == whole_rows(&b) {
                return Err(EXISTING);
            }
            vec![a, b]
        },
        _ => return Err(EXISTING),
    };
    if changes.iter().all(|r| bands.contains(r)) {
        return Ok(None);
    }
    for &band in changes {
        if let Some(slot) = bands
            .iter_mut()
            .find(|old| whole_rows(old) == whole_rows(&band))
        {
            *slot = band;
        } else {
            bands.push(band);
        }
    }
    if whole_rows(&bands[0]) {
        bands.reverse();
    }
    Ok(Some(bands))
}
