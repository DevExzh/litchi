//! Formulas written the way Excel shows them.

use std::borrow::Cow;

use litchi_ods::codec::formula::{is_valid_function, pieces::pieces};
use litchi_sheet::formula::{BinaryOp, Expr, Function, NameRef, SheetScope, Target, open, text};

use super::Owner;

/// The separators of a formula. They tell its syntax: only Excel has `,`
/// between arguments and in arrays, only OpenFormula has `|`. A `;` between
/// arguments is that of OpenFormula, and that of Excel in many countries.
#[derive(Default)]
struct Separators {
    comma: bool,
    semicolon: bool,
    array_comma: bool,
    bar: bool,
    quote: bool,
    array: bool,
}

impl Separators {
    fn of(source: &str) -> Self {
        let mut found = Self::default();
        // Most formulas have no array and no quote.
        if !source.contains(['"', '\'', '[', '{']) {
            found.comma = source.contains(',');
            found.semicolon = source.contains(';');
            return found;
        }
        for piece in pieces(source) {
            match (piece.text.as_bytes()[0], piece.in_array) {
                (b',', false) => found.comma = true,
                (b';', false) => found.semicolon = true,
                (b',', true) => found.array_comma = true,
                (b'|', true) => found.bar = true,
                (b'{', _) => found.array = true,
                (b'\'', _) => found.quote = true,
                _ => {},
            }
        }
        found
    }

    /// Whether no syntax has them together.
    fn mixed(&self) -> bool {
        (self.comma && self.semicolon) || (self.bar && (self.comma || self.array_comma))
    }

    /// Whether arrays have the separators of Excel. In `{1;2}` they can be
    /// those of either syntax; OpenFormula, which the file stores, has two
    /// columns there.
    fn excel_arrays(&self) -> bool {
        self.comma || self.array_comma
    }
}

/// Stands behind the name of a sheet that was in quotes.
const QUOTED: char = '\u{1}';

/// What a formula has that OpenFormula does not.
#[derive(Default)]
struct Marks {
    /// A function that OpenFormula has under another name.
    function: bool,
    /// `TRUE`, or the space of an intersection.
    word: bool,
    /// A cell, column or row without brackets.
    bare: bool,
    /// Something that has no OpenFormula text, or is OpenFormula already.
    other: bool,
}

/// The OpenFormula token of a formula in the syntax of Excel. `None` for a
/// formula that is not in this syntax, that OpenFormula reads as well, or
/// that has only references with a sheet name, which keep their spelling.
/// Without `,` the arrays and the functions that OpenFormula knows have the
/// meaning of OpenFormula.
pub(super) fn token<'f>(source: &str, owner: &dyn Fn(&str) -> Owner<'f>) -> Option<String> {
    let separators = Separators::of(source);
    let (mut expr, marks) = parse(source, &separators)?;
    if !(separators.excel_arrays() || marks.function || marks.word || marks.bare) {
        return None;
    }
    let excel = separators.comma;
    let mut known = true;
    expr.walk_mut(&mut |expr| {
        let scope = match expr {
            Expr::Reference(reference) => &mut reference.scope,
            Expr::Name(name) => &mut name.scope,
            _ => return,
        };
        // Whether the name is one of a range, so that `!` is an intersection.
        let mut spell = |name: &mut String| {
            let quoted = name.ends_with(QUOTED);
            if quoted {
                name.pop();
            }
            let mut found = Owner::Nothing;
            if quoted || excel {
                found = owner(&format!("'{}'", name.replace('\'', "''")));
            }
            if !quoted && !matches!(found, Owner::Sheet(_)) {
                found = owner(name);
            }
            match found {
                Owner::Sheet(sheet) => sheet.clone_into(name),
                Owner::Range if excel => return true,
                // `RowTwo!B1:B3` can be the intersection with a named range.
                _ => known &= quoted || excel,
            }
            false
        };
        match scope {
            SheetScope::Sheet(name) => {
                if spell(name) {
                    let name = std::mem::take(name);
                    *scope = SheetScope::Local;
                    let area = std::mem::replace(expr, Expr::Missing);
                    let range = Expr::Name(NameRef {
                        scope: SheetScope::Local,
                        name,
                    });
                    *expr = Expr::Binary(BinaryOp::Intersect, Box::new(range), Box::new(area));
                }
            },
            SheetScope::Span(first, last) => {
                // The quotes are around both.
                if last.ends_with(QUOTED) {
                    first.push(QUOTED);
                }
                spell(first);
                spell(last);
            },
            _ => {},
        }
    });
    if !known {
        return None;
    }
    print(&expr, excel)
}

/// The OpenFormula text, without a prefix, of the formula of a rule that only
/// Excel can have written. The names of sheets stay.
pub(super) fn rule(source: &str) -> Option<String> {
    let separators = Separators::of(source);
    let (mut expr, marks) = parse(source, &separators)?;
    if !(separators.excel_arrays() || marks.function) {
        return None;
    }
    expr.walk_mut(&mut |expr| {
        if let Expr::Reference(litchi_sheet::formula::Reference { scope, .. })
        | Expr::Name(NameRef { scope, .. }) = expr
            && let SheetScope::Sheet(name) | SheetScope::Span(_, name) = scope
            && name.ends_with(QUOTED)
        {
            name.pop();
        }
    });
    let token = print(&expr, separators.comma)?;
    token.strip_prefix("of:=").map(str::to_owned)
}

fn print(expr: &Expr, excel: bool) -> Option<String> {
    // A function that nobody knows keeps its name.
    if excel {
        open::formula(expr, |_| true).ok()
    } else {
        open::formula_keeping(expr, is_valid_function, |_| true).ok()
    }
}

/// The tree of a formula and what it tells. `None` when Excel could not have
/// written it.
fn parse(source: &str, separators: &Separators) -> Option<(Expr, Marks)> {
    if separators.mixed() {
        return None;
    }
    let source = match separators {
        Separators {
            semicolon: false,
            quote: false,
            array: false,
            ..
        } => Cow::Borrowed(source),
        _ => Cow::Owned(excel_separators(source, separators.excel_arrays())),
    };
    let expr = text::parse(&source).ok()?;
    let mut marks = Marks::default();
    expr.walk(&mut |expr| marks.add(expr, separators.comma));
    (!marks.other).then_some((expr, marks))
}

/// The formula with the separators of Excel, whether its arrays have them
/// already or not. A quoted name gets the mark [`QUOTED`].
fn excel_separators(source: &str, excel_arrays: bool) -> String {
    let mut out = String::with_capacity(source.len() + 4);
    for piece in pieces(source) {
        match (piece.text, piece.in_array) {
            (";", false) => out.push(','),
            (";", true) if !excel_arrays => out.push(','),
            ("|", true) if !excel_arrays => out.push(';'),
            (text, _) => match text.strip_suffix('\'') {
                Some(name) if text.starts_with('\'') => {
                    out.push_str(name);
                    out.push(QUOTED);
                    out.push('\'');
                },
                _ => out.push_str(text),
            },
        }
    }
    out
}

/// The formula with commas between its arguments and the array separators of
/// Excel; `None` when it has none of OpenFormula or is mixed.
pub(super) fn with_commas(source: &str) -> Option<String> {
    let separators = Separators::of(source);
    if !source.contains([';', '|']) || separators.mixed() || separators.excel_arrays() {
        return None;
    }
    let mut out = String::with_capacity(source.len());
    for piece in pieces(source) {
        out.push_str(match (piece.text, piece.in_array) {
            (";", _) => ",",
            ("|", true) => ";",
            (text, _) => text,
        });
    }
    Some(out)
}

impl Marks {
    fn add(&mut self, expr: &Expr, comma: bool) {
        match expr {
            Expr::Reference(reference) => {
                self.bare |= reference.scope == SheetScope::Local
                    || !matches!(reference.target, Target::Cell(_) | Target::Area(..));
            },
            Expr::Name(name) => {
                self.bare |= name.scope != SheetScope::Local;
                // `Sheet1.A2` is a reference to LibreOffice.
                self.other |= !comma
                    && name
                        .name
                        .rsplit_once('.')
                        .is_some_and(|(_, cell)| text::parse_range(cell).is_some());
            },
            Expr::Bool(_) => self.word = true,
            Expr::Binary(BinaryOp::Intersect, ..) => self.word = true,
            // `(A1;B1)` is no union.
            Expr::Binary(BinaryOp::Union, ..) => self.other |= !comma,
            Expr::Call(Function::Named(name), _) => {
                self.function |= !is_valid_function(name) && is_translated(name);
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
