//! Formulas written the way Excel shows them.

use std::borrow::Cow;

use litchi_ods::codec::formula::{
    is_valid_function,
    pieces::{pieces, word},
};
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
    if let Some(token) = simple(source) {
        return Some(token);
    }
    if let Some(stored) = extensions(source, Direction::Write) {
        return Some(stored.into_owned());
    }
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

/// Only change function tokens. Keep OpenFormula arguments, including quoted
/// strings and references, intact in both directions. Mixed or ambiguous
/// spellings stay with the original reader or the Excel parser.
pub(super) fn extensions(source: &str, direction: Direction) -> Option<Cow<'_, str>> {
    const PREFIX: &str = "COM.MICROSOFT.";
    let mut out = String::new();
    let mut start = 0;
    let mut rest = source;
    for piece in pieces(source) {
        let at = source.len() - rest.len();
        rest = &rest[piece.text.len()..];
        let text = piece.text;
        match text.as_bytes()[0] {
            b'[' if text.starts_with("[.") || text.starts_with("[$") => {},
            b'"' | b'(' | b')' | b';' | b'+' | b'-' | b'*' | b'/' | b'=' | b'>' | b'<' => {},
            b'0'..=b'9' if text.bytes().all(|b| b.is_ascii_digit() || b == b'.') => {},
            _ if rest.starts_with('(') => {
                let bare = text.strip_prefix(PREFIX);
                if !open::is_microsoft_extension(bare.unwrap_or(text)) {
                    if !is_valid_function(text) {
                        return None;
                    }
                    continue;
                }
                if bare.is_some() != matches!(direction, Direction::Read) {
                    return None;
                }
                if matches!(direction, Direction::Write) && out.is_empty() {
                    out.push_str("of:=");
                }
                out.push_str(&source[start..at]);
                if bare.is_some() {
                    start = at + PREFIX.len();
                } else {
                    out.push_str(PREFIX);
                    start = at;
                }
            },
            _ => return None,
        }
    }
    if out.is_empty() {
        return (start > 0).then(|| Cow::Borrowed(&source[start..]));
    }
    out.push_str(&source[start..]);
    Some(Cow::Owned(out))
}

pub(super) enum Direction {
    Read,
    Write,
}

/// The token of a formula that has only addresses, plain numbers, operators
/// and functions whose name stays, such as `SUM(A1:A3,B1)*2`. Most are like
/// this, and need no tree.
fn simple(source: &str) -> Option<String> {
    let mut out = String::with_capacity(source.len() + 16);
    out.push_str("of:=");
    let (mut comma, mut semicolon, mut bare, mut calls) = (false, false, false, 0usize);
    let mut rest = source;
    while let Some(first) = rest.bytes().next() {
        let (piece, after) = rest.split_at(word(rest).max(1));
        rest = after;
        match first {
            b'A'..=b'Z' | b'$' if after.starts_with('(') => {
                if open::is_renamed(piece) || !is_valid_function(piece) {
                    return None;
                }
                out.push_str(piece);
                out.push('(');
                rest = &after[1..];
                calls += 1;
            },
            b'A'..=b'Z' | b'$' if is_address(piece) => {
                bare = true;
                out.push_str("[.");
                out.push_str(piece);
                if let Some(range) = after.strip_prefix(':') {
                    let (last, after) = range.split_at(word(range));
                    if !is_address(last) || after.starts_with(['(', ':']) {
                        return None;
                    }
                    out.push_str(":.");
                    out.push_str(last);
                    rest = after;
                }
                out.push(']');
            },
            b'0'..=b'9' if piece.len() < 16 && piece.bytes().all(|b| b.is_ascii_digit()) => {
                out.push_str(piece);
            },
            b')' if calls > 0 => {
                calls -= 1;
                out.push(')');
            },
            b',' | b';' if calls > 0 => {
                comma |= first == b',';
                semicolon |= first == b';';
                out.push(';');
            },
            b'+' | b'-' | b'*' | b'/' | b'^' | b'&' | b'=' | b'<' | b'>' => {
                out.push_str(piece);
            },
            _ => return None,
        }
    }
    (bare && calls == 0 && !(comma && semicolon)).then_some(out)
}

/// Whether `text` is the address of a cell in capital letters.
fn is_address(text: &str) -> bool {
    let text = text.strip_prefix('$').unwrap_or(text);
    let letters = text
        .bytes()
        .position(|b| !b.is_ascii_uppercase())
        .unwrap_or(text.len());
    let (column, row) = text.split_at(letters);
    let row = row.strip_prefix('$').unwrap_or(row);
    (1..=3).contains(&letters)
        && (letters < 3 || column <= "XFD")
        && (1..=6).contains(&row.len())
        && !row.starts_with('0')
        && row.bytes().all(|b| b.is_ascii_digit())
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
        _ => Cow::Owned(excel_separators(source, separators.excel_arrays(), true)),
    };
    let expr = text::parse(&source).ok()?;
    let mut marks = Marks::default();
    expr.walk(&mut |expr| marks.add(expr, separators.comma));
    (!marks.other).then_some((expr, marks))
}

/// The formula with the separators of Excel, whether its arrays have them
/// already or not. With `mark`, a quoted name gets the mark [`QUOTED`].
fn excel_separators(source: &str, excel_arrays: bool, mark: bool) -> String {
    let mut out = String::with_capacity(source.len() + 4);
    for piece in pieces(source) {
        let text = match (piece.text, piece.in_array) {
            (";", false) => ",",
            (";", true) if !excel_arrays => ",",
            ("|", true) if !excel_arrays => ";",
            (text, _) => text,
        };
        match text.strip_suffix('\'') {
            Some(name) if mark && name.starts_with('\'') => {
                out.push_str(name);
                out.push_str("\u{1}'");
            },
            _ => out.push_str(text),
        }
    }
    out
}

/// The formula with commas between its arguments and the array separators of
/// Excel; `None` when it has none of OpenFormula or is mixed.
pub(super) fn with_commas(source: &str) -> Option<String> {
    let separators = Separators::of(source);
    (source.contains([';', '|']) && !separators.mixed() && !separators.excel_arrays())
        .then(|| excel_separators(source, false, false))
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
                self.function |=
                    !is_valid_function(name) && open::is_renamed(&name.to_ascii_uppercase());
            },
            Expr::Structured(_) | Expr::Call(..) => self.other = true,
            _ => {},
        }
    }
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn a_simple_formula_is_the_same_without_a_tree() {
        let owner = |_: &str| Owner::Nothing;
        let mut simple_ones = 0;
        for source in [
            "A1",
            "A1+B1*2",
            "SUM(A1,B1,1)",
            "SUM(A1;B1;1)",
            "SUM($A$1:B$3,1)/COUNT(A1:A3)",
            "IF(A1>=B1,A1-1,-B1)",
            "IF(A1<>B1;;A1)",
            "LOG10(A1)",
            "PI()*XFD999999",
            "-A1^2",
            // These need the tree.
            "LOG10(4)",
            "SUM(A1,B1;1)",
            "CEILING(A1,2)",
            "CEILING(A1;2)",
            "XFE1+A1",
            "A1:B2:C3",
            "SUM(A1:INDEX(B1:B3,2))",
            "SUM((A1,B1),1)",
            "a1+b1",
            "1.50*A1",
            "A1,B1",
            "TRUE+A1",
            "RATE1+A1",
        ] {
            let separators = Separators::of(source);
            let slow = parse(source, &separators).and_then(|(expr, marks)| {
                let any = separators.excel_arrays() || marks.function || marks.word || marks.bare;
                any.then(|| print(&expr, separators.comma))?
            });
            if let Some(token) = simple(source) {
                simple_ones += 1;
                assert_eq!(Some(&token), slow.as_ref(), "{source}");
            }
            assert_eq!(token(source, &owner), slow, "{source}");
        }
        assert_eq!(simple_ones, 10);
    }
}
