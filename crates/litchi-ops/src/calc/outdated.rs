//! New results for formulas whose stored ones an edit made outdated.

use super::{Grid, Options, Stored, Value, strip_prefix};
use crate::{File, Result};
use std::sync::{Mutex, PoisonError};

/// Loaded cells and cell reads of one edit. An edit calculates many formulas,
/// so it can read more than the evaluation of one cell.
const MAX_CELLS: usize = 1 << 26;

/// What the calculation reads differently from the stored workbook.
#[derive(Default)]
pub(super) struct Outdated<'f> {
    cells: &'f [(usize, u32, u32)],
    /// The number of rows down to the last stored cell of any worksheet.
    rows: u32,
}

impl Outdated<'_> {
    /// Whether a stored result must be calculated instead of read. A formula
    /// has an empty text from when it is authored until it is calculated.
    pub(super) fn contains(&self, cell: (usize, u32, u32), cached: Option<&Value>) -> bool {
        !self.cells.is_empty()
            && (matches!(cached, Some(Value::Text(text)) if text.is_empty())
                || self.cells.binary_search(&cell).is_ok())
    }

    /// The formula in the form the engine calculates as Excel does, if that
    /// is not the stored one. An empty formula cannot be calculated.
    pub(super) fn adapt(&self, formula: &str) -> Option<String> {
        if formula.contains(LOST) {
            return Some(lost(formula).unwrap_or_default());
        }
        shorten(formula, self.rows)
    }
}

/// Calculate formulas with outdated results, given in worksheet, row and
/// column order. The other formulas supply the results they store. A formula
/// the engine cannot calculate has none.
pub(crate) fn results(file: &File, cells: &[(usize, u32, u32)]) -> Result<Vec<Option<Value>>> {
    Ok(calculate(file, cells)?.1)
}

/// How the engine fares with a formula and its stored result.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub(crate) enum Trust {
    /// It calculates the stored result, or there is none to compare with.
    Agrees,
    Differs,
    /// It cannot calculate the formula.
    Unknown,
}

/// Compare the stored results of formulas, given as for [`results`], with
/// calculated ones. Only where they agree can the engine give the formula a
/// new result that Excel gives too.
pub(crate) fn compare(file: &File, cells: &[(usize, u32, u32)]) -> Result<Vec<Trust>> {
    let (grid, values) = calculate(file, cells)?;
    let tolerance = Options::new().tolerance;
    let mut found = Vec::with_capacity(cells.len());
    for (&cell, value) in cells.iter().zip(values) {
        found.push(match (value, grid.cached(cell)?) {
            (None, _) => Trust::Unknown,
            (Some(value), Some(stored)) if !value.agrees(stored, tolerance) => Trust::Differs,
            _ => Trust::Agrees,
        });
    }
    Ok(found)
}

fn calculate<'f>(
    file: &'f File,
    cells: &'f [(usize, u32, u32)],
) -> Result<(Grid<'f>, Vec<Option<Value>>)> {
    let mut grid = Grid::new(file, &Options::new().max_cells(MAX_CELLS), false)?;
    let mut rows = 1;
    if let File::Xlsb(book) = file {
        for sheet in 0..grid.names.len() {
            rows = rows.max(crate::format::xlsb::calc::rows(book, sheet)?);
        }
    }
    grid.outdated = Outdated { cells, rows };
    let evaluator = grid.evaluator();
    let progress = Mutex::new((Vec::with_capacity(cells.len()), false));
    evaluator.with_stack(&|| {
        let mut progress = progress.lock().unwrap_or_else(PoisonError::into_inner);
        let (values, last) = &mut *progress;
        for &cell in &cells[values.len()..] {
            // The reader gives some formulas as their stored values only.
            match grid.formula(cell).and_then(|known| match known {
                Some(_) => grid.resolve(&evaluator, cell, *last),
                None => Ok(None),
            }) {
                Ok(value) => values.push(value),
                Err(_) if !*last => break,
                Err(_) => values.push(None),
            }
        }
        *last = true;
    });
    let (mut values, _) = progress
        .into_inner()
        .unwrap_or_else(PoisonError::into_inner);
    values.resize(cells.len(), None);
    drop(evaluator);
    Ok((grid, values))
}

impl Grid<'_> {
    fn formula(&self, (sheet, row, column): (usize, u32, u32)) -> Result<Option<&Stored>> {
        let formulas = &self.sheet(sheet)?.formulas;
        let found = formulas.binary_search_by_key(&(row, column), |(r, c, _)| (*r, *c));
        Ok(found.ok().map(|at| &formulas[at].2))
    }

    fn cached(&self, cell: (usize, u32, u32)) -> Result<Option<&Value>> {
        Ok(self.formula(cell)?.and_then(|v| v.cached.as_ref()))
    }
}

const LOST: &str = "#REF!";

/// Functions whose result is an error if one of their areas was deleted. The
/// engine takes the error for the only cell of the area.
const AREA_FUNCTIONS: &str = "\
    SUMPRODUCT SUMIF SUMIFS COUNTIF COUNTIFS AVERAGEIF AVERAGEIFS MATCH VLOOKUP HLOOKUP LOOKUP \
    XLOOKUP XMATCH INDEX ROWS COLUMNS ROW COLUMN COUNTBLANK SUBTOTAL RANK LARGE SMALL \
    MEDIAN AREAS";

/// Functions the engine calculates correctly from an error value.
const VALUE_FUNCTIONS: &str = "\
    SUM AVERAGE MIN MAX PRODUCT COUNT COUNTA IF IFERROR AND OR NOT ISERROR \
    ISNUMBER ABS INT ROUND LEFT RIGHT MID LEN TRIM UPPER";

/// Look up a function in a list of names separated by spaces.
fn is_in(names: &str, name: &str) -> bool {
    names
        .split(' ')
        .any(|n| n.eq_ignore_ascii_case(strip_prefix(name)))
}

/// Replace each function call on a deleted area by its error.
fn lost(formula: &str) -> Option<String> {
    let mut formula = formula.to_owned();
    'again: loop {
        let mut quote = None;
        let mut word = 0;
        // The name of each open call and whether it has a deleted argument.
        // An operator between areas passes the error on.
        let mut calls: Vec<(usize, usize, bool)> = Vec::new();
        for (at, ch) in formula.char_indices() {
            if quote == Some(ch) {
                quote = None;
            } else if quote.is_none() {
                match ch {
                    '"' | '\'' => quote = Some(ch),
                    '(' => calls.push((word, at, false)),
                    '#' if formula[at..].starts_with(LOST) => {
                        if let Some(call) = calls.last_mut() {
                            call.2 = true;
                        }
                    },
                    ')' => {
                        if let Some((start, open, true)) = calls.pop() {
                            let name = &formula[start..open];
                            if is_in(AREA_FUNCTIONS, name) {
                                formula.replace_range(start..=at, LOST);
                                continue 'again;
                            }
                            if let Some(call) = calls.last_mut() {
                                // It can return an array with errors in it.
                                if name.eq_ignore_ascii_case("IF")
                                    && is_in(AREA_FUNCTIONS, &formula[call.0..call.1])
                                {
                                    return None;
                                }
                                call.2 |= name.is_empty();
                            }
                        }
                    },
                    _ => {},
                }
            }
            if quote.is_some() || !(ch.is_alphanumeric() || matches!(ch, '_' | '.')) {
                if ch == '('
                    && word < at
                    && !is_in(VALUE_FUNCTIONS, &formula[word..at])
                    && !is_in(AREA_FUNCTIONS, &formula[word..at])
                {
                    return None;
                }
                word = at + ch.len_utf8();
            }
        }
        return Some(formula);
    }
}

/// Functions that give the same result without the blank end of an area.
const SKIP_BLANK_END: &str = "\
    SUM AVERAGE COUNT COUNTA MIN MAX PRODUCT MEDIAN SUBTOTAL SUMIF SUMIFS AVERAGEIF \
    AVERAGEIFS MATCH VLOOKUP IF IFERROR IFNA ROUND AND OR";

fn shorten(formula: &str, rows: u32) -> Option<String> {
    const LAST: &str = "1048576";
    let mut out = String::new();
    let mut copied = 0;
    let mut quote = None;
    let mut word = 0;
    for (at, ch) in formula.char_indices() {
        let part = !matches!(quote, Some('"' | '\''))
            && (ch.is_alphanumeric() || matches!(ch, '_' | '.' | '$'));
        if quote.is_none() && ch == '(' {
            let name = &formula[word..at];
            if !name.is_empty() && !is_in(SKIP_BLANK_END, name) {
                return None;
            }
        }
        if quote == Some(ch) {
            quote = None;
        } else if quote.is_none() && matches!(ch, '"' | '\'') {
            quote = Some(ch);
        }
        if !part {
            word = at + ch.len_utf8();
            continue;
        }
        let end = at + ch.len_utf8();
        let next = formula[end..].chars().next();
        if next.is_some_and(|c| c.is_alphanumeric() || c == '(') {
            continue;
        }
        // The word ends here. Its start follows the colon of an area.
        let Some(column) = formula[word..end].strip_suffix(LAST) else {
            continue;
        };
        let letters = |s: &str| {
            let s = s.trim_matches('$');
            !s.is_empty() && s.bytes().all(|b| b.is_ascii_alphabetic())
        };
        let first = formula[..word]
            .strip_suffix(':')
            .and_then(|s| s.strip_suffix('1'))
            .map(|s| {
                &s[s.rfind(|c: char| !c.is_alphanumeric() && c != '$')
                    .map_or(0, |i| i + 1)..]
            });
        if letters(column) && first.is_some_and(letters) {
            out.push_str(&formula[copied..end - LAST.len()]);
            out.push_str(&rows.to_string());
            copied = end;
        }
    }
    if copied == 0 {
        return None;
    }
    out.push_str(&formula[copied..]);
    Some(out)
}

#[cfg(test)]
mod tests {
    use super::{lost, shorten};

    #[test]
    fn a_deleted_area_makes_the_function_an_error() {
        for (formula, want) in [
            ("SUM(#REF!,1)", Some("SUM(#REF!,1)")),
            (
                "IFERROR(MATCH(MAX(B1:B2),Data!#REF!,0),7)",
                Some("IFERROR(#REF!,7)"),
            ),
            (
                "ROWS(#REF!)+INDEX(A1:A3,MATCH(2,#REF!,0))",
                Some("#REF!+#REF!"),
            ),
            (
                "IF(COUNTIF(A1:A3,\"#REF!\"),#REF!,1)",
                Some("IF(COUNTIF(A1:A3,\"#REF!\"),#REF!,1)"),
            ),
            ("LOOKUP(2,1/((#REF!=\"a\")*1),A1:A3)", Some("#REF!")),
            (
                "MATCH(SUM(#REF!),A1:A3,0)",
                Some("MATCH(SUM(#REF!),A1:A3,0)"),
            ),
            ("MATCH(1,IF(#REF!=2,1),0)", None),
            ("IF((#REF!),\"#REF!\",1)", Some("IF((#REF!),\"#REF!\",1)")),
            ("FILTER(#REF!,A1:A3)", None),
        ] {
            assert_eq!(lost(formula).as_deref(), want, "{formula}");
        }
    }

    #[test]
    fn only_whole_columns_of_functions_that_skip_blanks_become_shorter() {
        for (formula, want) in [
            ("SUM(A1:A1048576)", Some("SUM(A1:A9)")),
            (
                "IF(SUM('a:b'!$B$1:$C$1048576)>1,\"A1:A1048576\",2)",
                Some("IF(SUM('a:b'!$B$1:$C$9)>1,\"A1:A1048576\",2)"),
            ),
            ("SUM(A2:A1048576)", None),
            ("SUM(A11:A1048576)", None),
            ("ROWS(A1:A1048576)", None),
            ("SUM(A1048576,B1)", None),
            ("SUM(A1:A3)*1048576", None),
        ] {
            assert_eq!(shorten(formula, 9).as_deref(), want, "{formula}");
        }
    }
}
