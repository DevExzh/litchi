//! Formulas written the way Excel shows them.

use litchi_ods::codec::formula::is_valid_function;
use litchi_sheet::formula::{BinaryOp, Expr, Function, SheetScope, Target, open, text};

/// What a formula has that OpenFormula does not.
#[derive(Default)]
struct Marks {
    /// `SUM(A1,A2)`, `{1,2}`, `TRUE` and the like: only Excel writes this.
    excel: bool,
    /// A cell, column or row without brackets.
    bare: bool,
    /// Something that has no OpenFormula text, or is OpenFormula already.
    other: bool,
}

/// The OpenFormula token of a formula in the syntax of Excel. `None` for a
/// formula that is not in this syntax, that OpenFormula reads as well, or
/// that has only references with a sheet name, which keep their spelling.
pub(super) fn token<'f>(
    source: &str,
    sheet_name: &dyn Fn(&str) -> Option<&'f str>,
) -> Option<String> {
    let mut marks = Marks::default();
    let mut expr = match text::parse(source) {
        Ok(expr) => {
            expr.walk(&mut |expr| marks.add(expr));
            expr
        },
        Err(_) if source.contains(';') => {
            let expr = text::parse(&with_commas(source)).ok()?;
            expr.walk(&mut |expr| marks.add(expr));
            // The separator is that of OpenFormula, so only a reference
            // tells that the formula is not.
            marks.excel = false;
            expr
        },
        Err(_) => return None,
    };
    if marks.other || !(marks.excel || marks.bare) {
        return None;
    }
    // `RowTwo!B1:B3` can be the intersection with a named range.
    let certain = marks.excel || source.contains('\'');
    let mut known = true;
    expr.walk_mut(&mut |expr| {
        let scope = match expr {
            Expr::Reference(reference) => &mut reference.scope,
            Expr::Name(name) => &mut name.scope,
            _ => return,
        };
        let mut spell = |name: &mut String| {
            let quoted;
            let word = if certain {
                quoted = format!("'{}'", name.replace('\'', "''"));
                &quoted
            } else {
                &*name
            };
            match sheet_name(word) {
                Some(sheet) => sheet.clone_into(name),
                None => known &= certain,
            }
        };
        match scope {
            SheetScope::Sheet(name) => spell(name),
            SheetScope::Span(first, last) => {
                spell(first);
                spell(last);
            },
            _ => {},
        }
    });
    if !known {
        return None;
    }
    // A function that nobody knows keeps its name.
    open::formula(&expr, |_| true).ok()
}

impl Marks {
    fn add(&mut self, expr: &Expr) {
        match expr {
            Expr::Reference(reference) => {
                self.bare |= reference.scope == SheetScope::Local
                    || !matches!(reference.target, Target::Cell(_) | Target::Area(..));
            },
            Expr::Name(name) => self.bare |= name.scope != SheetScope::Local,
            Expr::Bool(_) => self.excel = true,
            Expr::Array(rows) => self.excel |= rows.iter().any(|row| row.len() > 1),
            Expr::Binary(op, ..) => {
                self.excel |= matches!(op, BinaryOp::Union | BinaryOp::Intersect);
            },
            Expr::Call(Function::Named(name), args) => {
                self.excel |= args.len() > 1 || (!is_valid_function(name) && is_translated(name));
            },
            Expr::Structured(_) | Expr::Call(..) => self.other = true,
            _ => {},
        }
    }
}

/// Whether OpenFormula has another name for a function of Excel.
fn is_translated(name: &str) -> bool {
    let call = Expr::Call(Function::Named(name.to_owned()), Vec::new());
    open::formula(&call, |_| false).is_ok()
}

/// Replace the semicolons between arguments by commas.
fn with_commas(source: &str) -> String {
    let (mut quote, mut array) = (None, false);
    source
        .chars()
        .map(|c| {
            match (quote, c) {
                (Some(open), _) => {
                    if c == open {
                        quote = None;
                    }
                },
                (None, '"' | '\'') => quote = Some(c),
                (None, '{' | '}') => array = c == '{',
                (None, ';') if !array => return ',',
                _ => {},
            }
            c
        })
        .collect()
}
