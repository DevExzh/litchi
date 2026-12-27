//! New results for formulas whose stored ones an edit made outdated.

use super::{Grid, Options, Stored, Value, convert, normalize, strip_prefix};
use crate::{File, Result};
use litchi_eval::parser::{Expr, parse_expression};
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
/// the engine cannot calculate has none, nor has one with a condition for
/// blank cells if the edit has `added` some: the results from before the edit
/// do not tell whether the engine treats these as Excel does.
pub(crate) fn results(
    file: &File,
    cells: &[(usize, u32, u32)],
    added: bool,
) -> Result<Vec<Option<Value>>> {
    let (grid, mut values) = calculate(file, cells)?;
    if added {
        for (&cell, value) in cells.iter().zip(&mut values) {
            if value.is_some() && grid.selects_blanks(cell)? {
                *value = None;
            }
        }
    }
    Ok(values)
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

    /// Whether a formula has a condition that a blank cell may meet.
    fn selects_blanks(&self, cell: (usize, u32, u32)) -> Result<bool> {
        let Some(formula) = self.formula(cell)? else {
            return Ok(false);
        };
        let text = normalize(&formula.text);
        if !CONDITIONS.iter().any(|(name, ..)| text.contains(name)) {
            return Ok(false);
        }
        Ok(parse_expression(&self.names[cell.0], &text)
            .is_none_or(|expression| self.has_blank_condition(&expression)))
    }

    fn has_blank_condition(&self, expression: &Expr) -> bool {
        match expression {
            Expr::UnaryMinus(inner) => self.has_blank_condition(inner),
            Expr::Binary { left, right, .. } => {
                self.has_blank_condition(left) || self.has_blank_condition(right)
            },
            Expr::FunctionCall { name, args } => {
                let conditions = CONDITIONS
                    .iter()
                    .find(|(known, ..)| known.eq_ignore_ascii_case(name))
                    .map(|&(_, first)| args.iter().skip(first).step_by(2));
                conditions.is_some_and(|mut all| all.any(|arg| self.is_blank_condition(arg)))
                    || args.iter().any(|arg| self.has_blank_condition(arg))
            },
            _ => false,
        }
    }

    /// Whether a blank cell may meet a condition, given as an argument.
    fn is_blank_condition(&self, condition: &Expr) -> bool {
        let value = match condition {
            Expr::Literal(value) => convert(value),
            Expr::Reference { sheet, row, col } => {
                let index = self
                    .names
                    .iter()
                    .position(|v| v.eq_ignore_ascii_case(sheet));
                let sheet = index.and_then(|index| self.sheet(index).ok());
                sheet
                    .and_then(|sheet| sheet.cells.get(&(*row, *col)))
                    .and_then(convert)
            },
            _ => None,
        };
        match value {
            Some(Value::Text(text)) => {
                // Only the comparison with a number is certain to fail.
                let compared = text.trim_start_matches(['<', '>', '=']);
                text.trim().is_empty()
                    || text.starts_with("<>")
                    || compared.len() < text.len() && compared.trim().parse::<f64>().is_err()
            },
            None | Some(Value::Empty) => true,
            Some(_) => false,
        }
    }
}

/// Functions with conditions, and the position of the first one. The others
/// follow at every second position.
const CONDITIONS: [(&str, usize); 8] = [
    ("COUNTIF", 1),
    ("COUNTIFS", 1),
    ("SUMIF", 1),
    ("SUMIFS", 2),
    ("AVERAGEIF", 1),
    ("AVERAGEIFS", 2),
    ("MINIFS", 2),
    ("MAXIFS", 2),
];

const LOST: &str = "#REF!";

/// Functions whose result is an error if one of their areas was deleted. The
/// engine takes the error for the only cell of the area.
const AREA_FUNCTIONS: &str = "\
    SUMPRODUCT SUMIF SUMIFS COUNTIF COUNTIFS AVERAGEIF AVERAGEIFS MATCH VLOOKUP HLOOKUP LOOKUP \
    XLOOKUP XMATCH INDEX ROWS COLUMNS ROW COLUMN COUNTBLANK SUBTOTAL RANK LARGE SMALL \
    MEDIAN";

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

/// Functions that first look at the value to find, which can be an error too.
const VALUE_FIRST: &str = "MATCH VLOOKUP HLOOKUP LOOKUP XLOOKUP XMATCH RANK";

/// Four times the longest formula of Excel.
const MAX_TEXT: usize = 1 << 15;

/// An open call while a formula is read.
#[derive(Default)]
struct Call {
    start: usize,
    open: usize,
    /// The end of the first argument, if there is another one.
    first: Option<usize>,
    /// Arguments read before the current one.
    arguments: usize,
    /// The arguments with the error of a deleted area. An operator between
    /// areas passes it on.
    lost: Vec<usize>,
}

/// Replace each function call on a deleted area by its error.
fn lost(formula: &str) -> Option<String> {
    let mut formula = formula.to_owned();
    'again: loop {
        let mut quote = None;
        let mut word = 0;
        let mut calls: Vec<Call> = Vec::new();
        let mut in_array = false;
        for (at, ch) in formula.char_indices() {
            if quote == Some(ch) {
                quote = None;
            } else if quote.is_none() {
                match ch {
                    '"' | '\'' => quote = Some(ch),
                    '{' => in_array = true,
                    '}' => in_array = false,
                    '(' => calls.push(Call {
                        start: word,
                        open: at,
                        ..Call::default()
                    }),
                    ',' if !in_array => {
                        if let Some(call) = calls.last_mut() {
                            call.first.get_or_insert(at);
                            call.arguments += 1;
                        }
                    },
                    '#' if formula[at..].starts_with(LOST) => {
                        if let Some(call) = calls.last_mut() {
                            call.lost.push(call.arguments);
                        }
                    },
                    ')' => {
                        if let Some(call) = calls.pop()
                            && !call.lost.is_empty()
                        {
                            let name = &formula[call.start..call.open];
                            if is_in(AREA_FUNCTIONS, name) {
                                let error = replacement(&formula, &call)?;
                                formula.replace_range(call.start..=at, &error);
                                // Nested searches can double the text each.
                                if formula.len() > MAX_TEXT {
                                    return None;
                                }
                                continue 'again;
                            }
                            if let Some(outer) = calls.last_mut() {
                                // It can return an array with errors in it,
                                // unless the error is one of the two results.
                                if name.eq_ignore_ascii_case("IF")
                                    && call.lost.contains(&0)
                                    && is_in(AREA_FUNCTIONS, &formula[outer.start..outer.open])
                                {
                                    return None;
                                }
                                if name.is_empty() {
                                    outer.lost.push(outer.arguments);
                                }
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

/// What a call with a deleted area returns.
fn replacement(formula: &str, call: &Call) -> Option<String> {
    let name = &formula[call.start..call.open];
    // A deleted condition is one that only the same error meets.
    if let Some(&(_, first)) = (CONDITIONS.iter()).find(|(n, _)| n.eq_ignore_ascii_case(name))
        && (call.lost.iter()).all(|&n| n >= first && (n - first).is_multiple_of(2))
    {
        return None;
    }
    Some(match call.first {
        Some(end) if is_in(VALUE_FIRST, name) && !call.lost.contains(&0) => {
            let value = &formula[call.open + 1..end];
            let is_text = value.len() > 1 && value.find('"') == Some(0);
            if value.parse::<f64>().is_ok()
                || is_text && value[1..].find('"') == Some(value.len() - 2)
            {
                LOST.to_owned()
            } else {
                format!("IF(ISERROR({value}),{value},{LOST})")
            }
        },
        _ => LOST.to_owned(),
    })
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
                Some("IFERROR(IF(ISERROR(MAX(B1:B2)),MAX(B1:B2),#REF!),7)"),
            ),
            (
                "ROWS(#REF!)+INDEX(A1:A3,MATCH(2,#REF!,0))",
                Some("#REF!+#REF!"),
            ),
            (
                "IF(COUNTIF(A1:A3,\"#REF!\"),#REF!,1)",
                Some("IF(COUNTIF(A1:A3,\"#REF!\"),#REF!,1)"),
            ),
            ("COUNTIF(A1:A3,#REF!)", None),
            ("COUNTIF(#REF!,A1)", Some("#REF!")),
            ("SUMIFS(A1:A3,#REF!,{1,2})", Some("#REF!")),
            ("SUMIFS(A1:A3,B1:B3,2,C1:C3,#REF!)", None),
            ("LOOKUP(2,1/((#REF!=\"a\")*1),A1:A3)", Some("#REF!")),
            ("MATCH(\"a\",#REF!,0)", Some("#REF!")),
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
        let nested = format!("{}1{}", "MATCH(".repeat(60), "+0,#REF!,0)".repeat(60));
        assert_eq!(lost(&nested), None);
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
