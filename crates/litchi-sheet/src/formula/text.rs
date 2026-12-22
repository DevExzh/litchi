//! SpreadsheetML formula text: parsing into an [`Expr`] and printing back.
//!
//! The grammar is the A1 formula syntax SpreadsheetML stores (no leading
//! `=`): numbers, strings, booleans, errors, array constants, cell, area,
//! whole-row and whole-column references with optional sheet, sheet-span
//! and `[n]` external-book prefixes, defined names, structured table
//! references, function calls and the Excel operators with their
//! precedence. Whitespace outside strings is insignificant except as the
//! intersection operator between two operands.

use super::{
    BinaryOp, CellRef, Constant, ErrorValue, Expr, Function, MAX_COLUMN, MAX_ROW, NameRef,
    Reference, SheetScope, Target, UnaryOp,
};

/// Why formula text could not be parsed.
#[derive(Debug, Clone, PartialEq, Eq)]
pub struct ParseError {
    /// The character position where parsing stopped.
    pub position: usize,
}

impl std::fmt::Display for ParseError {
    fn fmt(&self, f: &mut std::fmt::Formatter<'_>) -> std::fmt::Result {
        write!(
            f,
            "formula text is not valid at character {}",
            self.position
        )
    }
}

impl std::error::Error for ParseError {}

/// The deepest nesting the parser follows before refusing the text.
const MAX_DEPTH: usize = 256;

/// Parses formula text, with or without a leading `=`.
pub fn parse(text: &str) -> Result<Expr, ParseError> {
    let text = text.strip_prefix('=').unwrap_or(text);
    let mut parser = Parser {
        chars: text.chars().collect(),
        position: 0,
        depth: 0,
    };
    let expr = parser.expression_with(0, true)?;
    parser.skip_spaces();
    if parser.position != parser.chars.len() {
        return Err(parser.error());
    }
    Ok(expr)
}

struct Parser {
    chars: Vec<char>,
    position: usize,
    depth: usize,
}

/// Postfix and prefix operator strengths, above every binary operator but
/// the reference operators.
const PERCENT_PRECEDENCE: u8 = 7;
const UNARY_PRECEDENCE: u8 = 6;

impl Parser {
    fn error(&self) -> ParseError {
        ParseError {
            position: self.position,
        }
    }

    fn peek(&self) -> Option<char> {
        self.chars.get(self.position).copied()
    }

    fn peek_at(&self, offset: usize) -> Option<char> {
        self.chars.get(self.position + offset).copied()
    }

    fn skip_spaces(&mut self) -> bool {
        let start = self.position;
        while self
            .peek()
            .is_some_and(|c| c == ' ' || c == '\n' || c == '\r' || c == '\t')
        {
            self.position += 1;
        }
        self.position != start
    }

    fn eat(&mut self, expected: char) -> bool {
        if self.peek() == Some(expected) {
            self.position += 1;
            true
        } else {
            false
        }
    }

    fn expect(&mut self, expected: char) -> Result<(), ParseError> {
        if self.eat(expected) {
            Ok(())
        } else {
            Err(self.error())
        }
    }

    /// Precedence climbing over binary operators of at least `minimum`
    /// strength. `union` is false inside function arguments and array
    /// rows, where a comma separates instead of joining.
    fn expression_with(&mut self, minimum: u8, union: bool) -> Result<Expr, ParseError> {
        self.depth += 1;
        if self.depth > MAX_DEPTH {
            return Err(self.error());
        }
        let mut left = self.unary(union)?;
        loop {
            let save = self.position;
            let spaced = self.skip_spaces();
            let Some((operator, width)) = self.binary_operator(union) else {
                // Whitespace between two operands is the intersection.
                if spaced && minimum <= BinaryOp::Intersect.precedence() && self.starts_operand() {
                    let right =
                        self.expression_with(BinaryOp::Intersect.precedence() + 1, union)?;
                    left = Expr::Binary(BinaryOp::Intersect, Box::new(left), Box::new(right));
                    continue;
                }
                self.position = save;
                break;
            };
            let precedence = operator.precedence();
            if precedence < minimum {
                self.position = save;
                break;
            }
            self.position += width;
            self.skip_spaces();
            // `^` is left-associative in Excel like every other operator.
            let right = self.expression_with(precedence + 1, union)?;
            left = Expr::Binary(operator, Box::new(left), Box::new(right));
        }
        self.depth -= 1;
        Ok(left)
    }

    fn starts_operand(&self) -> bool {
        self.peek().is_some_and(|c| {
            c.is_alphanumeric() || matches!(c, '$' | '\'' | '(' | '[' | '_' | '\\' | '#')
        })
    }

    fn binary_operator(&self, union: bool) -> Option<(BinaryOp, usize)> {
        let operator = match (self.peek()?, self.peek_at(1)) {
            ('<', Some('=')) => (BinaryOp::Le, 2),
            ('>', Some('=')) => (BinaryOp::Ge, 2),
            ('<', Some('>')) => (BinaryOp::Ne, 2),
            ('<', _) => (BinaryOp::Lt, 1),
            ('>', _) => (BinaryOp::Gt, 1),
            ('=', _) => (BinaryOp::Eq, 1),
            ('+', _) => (BinaryOp::Add, 1),
            ('-', _) => (BinaryOp::Sub, 1),
            ('*', _) => (BinaryOp::Mul, 1),
            ('/', _) => (BinaryOp::Div, 1),
            ('^', _) => (BinaryOp::Power, 1),
            ('&', _) => (BinaryOp::Concat, 1),
            (':', _) => (BinaryOp::Range, 1),
            (',', _) if union => (BinaryOp::Union, 1),
            _ => return None,
        };
        Some(operator)
    }

    fn unary(&mut self, union: bool) -> Result<Expr, ParseError> {
        self.skip_spaces();
        let operator = match self.peek() {
            Some('-') => Some(UnaryOp::Minus),
            Some('+') => Some(UnaryOp::Plus),
            _ => None,
        };
        if let Some(operator) = operator {
            self.position += 1;
            let operand = self.expression_with(UNARY_PRECEDENCE, union)?;
            return Ok(Expr::Unary(operator, Box::new(operand)));
        }
        let mut operand = self.primary()?;
        loop {
            let save = self.position;
            self.skip_spaces();
            if self.eat('%') {
                operand = Expr::Percent(Box::new(operand));
            } else {
                self.position = save;
                break;
            }
        }
        let _ = PERCENT_PRECEDENCE;
        Ok(operand)
    }

    fn primary(&mut self) -> Result<Expr, ParseError> {
        self.skip_spaces();
        let Some(first) = self.peek() else {
            return Err(self.error());
        };
        match first {
            '(' => {
                self.position += 1;
                self.skip_spaces();
                let inner = self.expression_with(0, true)?;
                self.skip_spaces();
                self.expect(')')?;
                Ok(Expr::Paren(Box::new(inner)))
            },
            '"' => Ok(Expr::Text(self.string()?)),
            '{' => self.array(),
            '#' => self.error_or_ref(SheetScope::Local),
            c if c.is_ascii_digit() || c == '.' => self.number_or_rows(),
            '\'' | '[' => self.prefixed(),
            _ => self.word(),
        }
    }

    fn string(&mut self) -> Result<String, ParseError> {
        self.expect('"')?;
        let mut value = String::new();
        loop {
            match self.peek() {
                None => return Err(self.error()),
                Some('"') if self.peek_at(1) == Some('"') => {
                    value.push('"');
                    self.position += 2;
                },
                Some('"') => {
                    self.position += 1;
                    return Ok(value);
                },
                Some(c) => {
                    value.push(c);
                    self.position += 1;
                },
            }
        }
    }

    fn error_literal(&mut self) -> Option<ErrorValue> {
        const LONGEST: usize = 14;
        for length in (2..=LONGEST).rev() {
            let end = self.position + length;
            if end > self.chars.len() {
                continue;
            }
            let candidate: String = self.chars[self.position..end].iter().collect();
            if let Some(error) = ErrorValue::from_text(&candidate) {
                self.position = end;
                return Some(error);
            }
        }
        None
    }

    fn error_or_ref(&mut self, scope: SheetScope) -> Result<Expr, ParseError> {
        let error = self.error_literal().ok_or_else(|| self.error())?;
        if error == ErrorValue::Ref && scope != SheetScope::Local {
            return Ok(Expr::Reference(Reference {
                scope,
                target: Target::Error,
            }));
        }
        if scope != SheetScope::Local {
            return Err(self.error());
        }
        Ok(Expr::Error(error))
    }

    fn number_text(&mut self) -> String {
        let mut text = String::new();
        while self.peek().is_some_and(|c| c.is_ascii_digit() || c == '.') {
            text.push(self.chars[self.position]);
            self.position += 1;
        }
        if matches!(self.peek(), Some('e' | 'E'))
            && (self.peek_at(1).is_some_and(|c| c.is_ascii_digit())
                || (matches!(self.peek_at(1), Some('+' | '-'))
                    && self.peek_at(2).is_some_and(|c| c.is_ascii_digit())))
        {
            text.push('E');
            self.position += 1;
            if let Some(sign @ ('+' | '-')) = self.peek() {
                text.push(sign);
                self.position += 1;
            }
            while self.peek().is_some_and(|c| c.is_ascii_digit()) {
                text.push(self.chars[self.position]);
                self.position += 1;
            }
        }
        text
    }

    fn number_or_rows(&mut self) -> Result<Expr, ParseError> {
        let start = self.position;
        // A whole-row range such as `1:3`.
        if let Some(target) = self.try_rows() {
            return Ok(Expr::Reference(Reference {
                scope: SheetScope::Local,
                target,
            }));
        }
        self.position = start;
        let text = self.number_text();
        text.parse::<f64>()
            .ok()
            .filter(|value| value.is_finite())
            .map(Expr::Number)
            .ok_or(ParseError { position: start })
    }

    fn array(&mut self) -> Result<Expr, ParseError> {
        self.expect('{')?;
        let mut rows = vec![Vec::new()];
        loop {
            self.skip_spaces();
            let value = self.constant()?;
            if let Some(row) = rows.last_mut() {
                row.push(value);
            }
            self.skip_spaces();
            match self.peek() {
                Some(',') => self.position += 1,
                Some(';') => {
                    self.position += 1;
                    rows.push(Vec::new());
                },
                Some('}') => {
                    self.position += 1;
                    break;
                },
                _ => return Err(self.error()),
            }
        }
        let width = rows.first().map_or(0, Vec::len);
        if rows.iter().any(|row| row.len() != width) {
            return Err(self.error());
        }
        Ok(Expr::Array(rows))
    }

    fn constant(&mut self) -> Result<Constant, ParseError> {
        match self.peek() {
            Some('"') => Ok(Constant::Text(self.string()?)),
            Some('#') => self
                .error_literal()
                .map(Constant::Error)
                .ok_or_else(|| self.error()),
            Some(',' | ';' | '}') => Ok(Constant::Empty),
            Some('-' | '+') => {
                let negative = self.peek() == Some('-');
                self.position += 1;
                let text = self.number_text();
                let value: f64 = text.parse().map_err(|_| self.error())?;
                Ok(Constant::Number(if negative { -value } else { value }))
            },
            Some(c) if c.is_ascii_digit() || c == '.' => {
                let text = self.number_text();
                text.parse().map(Constant::Number).map_err(|_| self.error())
            },
            _ => {
                let word = self.identifier();
                if word.eq_ignore_ascii_case("TRUE") {
                    Ok(Constant::Bool(true))
                } else if word.eq_ignore_ascii_case("FALSE") {
                    Ok(Constant::Bool(false))
                } else {
                    Err(self.error())
                }
            },
        }
    }

    /// A quoted sheet prefix or an `[n]` external-book prefix.
    fn prefixed(&mut self) -> Result<Expr, ParseError> {
        let start = self.position;
        let (book, sheet_text) = if self.peek() == Some('\'') {
            self.position += 1;
            let mut text = String::new();
            loop {
                match self.peek() {
                    None => return Err(self.error()),
                    Some('\'') if self.peek_at(1) == Some('\'') => {
                        text.push('\'');
                        self.position += 2;
                    },
                    Some('\'') => {
                        self.position += 1;
                        break;
                    },
                    Some(c) => {
                        text.push(c);
                        self.position += 1;
                    },
                }
            }
            let (book, rest) = split_book(&text);
            (book, Some(rest))
        } else {
            // `[n]Sheet!A1`, `[n]!Name` or a structured reference `[...]`.
            let close = self.chars[self.position..]
                .iter()
                .position(|c| *c == ']')
                .ok_or_else(|| self.error())?;
            let inside: String = self.chars[self.position + 1..self.position + close]
                .iter()
                .collect();
            match inside.parse::<u32>() {
                Ok(book) => {
                    self.position += close + 1;
                    let rest = if self.peek() == Some('!') {
                        None
                    } else {
                        Some(self.sheet_word())
                    };
                    (Some(book), rest)
                },
                Err(_) => {
                    self.position = start;
                    return self.structured(String::new());
                },
            }
        };
        if !self.eat('!') {
            return Err(ParseError { position: start });
        }
        let scope = scope_for(book, sheet_text.as_deref());
        self.after_prefix(scope)
    }

    /// An unquoted sheet name, possibly a `First:Last` span.
    fn sheet_word(&mut self) -> String {
        let mut text = String::new();
        while let Some(c) = self.peek() {
            if c == '!' || c == '(' || c == ')' || c == ',' || c == ' ' || c == '"' {
                break;
            }
            text.push(c);
            self.position += 1;
        }
        text
    }

    fn after_prefix(&mut self, scope: SheetScope) -> Result<Expr, ParseError> {
        if self.peek() == Some('#') {
            return self.error_or_ref(scope);
        }
        let start = self.position;
        if let Some(target) = self.try_target() {
            return Ok(Expr::Reference(Reference { scope, target }));
        }
        self.position = start;
        let name = self.identifier();
        if name.is_empty() {
            return Err(self.error());
        }
        let name_ref = NameRef { scope, name };
        if self.peek() == Some('(') {
            let arguments = self.arguments()?;
            return Ok(Expr::Call(Function::Custom(name_ref), arguments));
        }
        Ok(Expr::Name(name_ref))
    }

    fn identifier(&mut self) -> String {
        let mut text = String::new();
        while let Some(c) = self.peek() {
            if c.is_alphanumeric() || matches!(c, '_' | '.' | '\\' | '?' | '$') {
                text.push(c);
                self.position += 1;
            } else {
                break;
            }
        }
        text
    }

    fn word(&mut self) -> Result<Expr, ParseError> {
        let start = self.position;
        if let Some(target) = self.try_target() {
            return Ok(Expr::Reference(Reference {
                scope: SheetScope::Local,
                target,
            }));
        }
        self.position = start;
        let word = self.identifier();
        if word.is_empty() {
            return Err(self.error());
        }
        match self.peek() {
            Some('!') => {
                self.position += 1;
                let scope = scope_for(None, Some(&word));
                self.after_prefix(scope)
            },
            Some(':') if is_sheet_span_start(&self.chars, self.position) => {
                // `Sheet1:Sheet3!A1`.
                self.position += 1;
                let last = self.sheet_word();
                if !self.eat('!') {
                    return Err(self.error());
                }
                self.after_prefix(SheetScope::Span(word, last))
            },
            Some('(') => {
                let arguments = self.arguments()?;
                Ok(Expr::Call(Function::Named(function_case(&word)), arguments))
            },
            Some('[') => self.structured(word),
            _ if word.eq_ignore_ascii_case("TRUE") => Ok(Expr::Bool(true)),
            _ if word.eq_ignore_ascii_case("FALSE") => Ok(Expr::Bool(false)),
            _ => Ok(Expr::Name(NameRef {
                scope: SheetScope::Local,
                name: word,
            })),
        }
    }

    /// A structured reference: the table name, then balanced brackets.
    fn structured(&mut self, mut text: String) -> Result<Expr, ParseError> {
        let mut depth = 0usize;
        while let Some(c) = self.peek() {
            match c {
                '[' => depth += 1,
                ']' => {
                    depth = depth.checked_sub(1).ok_or_else(|| self.error())?;
                },
                '\'' if depth > 0 => {
                    // An escape character inside a column name.
                    text.push(c);
                    self.position += 1;
                    if let Some(next) = self.peek() {
                        text.push(next);
                        self.position += 1;
                    }
                    continue;
                },
                _ if depth == 0 => break,
                _ => {},
            }
            text.push(c);
            self.position += 1;
        }
        if depth != 0 {
            return Err(self.error());
        }
        Ok(Expr::Structured(text))
    }

    fn arguments(&mut self) -> Result<Vec<Expr>, ParseError> {
        self.expect('(')?;
        let mut arguments = Vec::new();
        self.skip_spaces();
        if self.eat(')') {
            return Ok(arguments);
        }
        loop {
            self.skip_spaces();
            if matches!(self.peek(), Some(',' | ')')) {
                arguments.push(Expr::Missing);
            } else {
                arguments.push(self.expression_with(0, false)?);
            }
            self.skip_spaces();
            match self.peek() {
                Some(',') => self.position += 1,
                Some(')') => {
                    self.position += 1;
                    return Ok(arguments);
                },
                _ => return Err(self.error()),
            }
        }
    }

    /// A cell, area, whole-column or whole-row reference at the cursor,
    /// leaving the cursor after it; `None` (cursor unspecified) otherwise.
    fn try_target(&mut self) -> Option<Target> {
        let start = self.position;
        if let Some(target) = self.try_rows() {
            return Some(target);
        }
        self.position = start;
        let first = self.cell_part()?;
        match first {
            Part::Cell(cell) => {
                if self.peek() == Some(':') {
                    let save = self.position;
                    self.position += 1;
                    if let Some(Part::Cell(last)) = self.cell_part()
                        && !self.continues_word()
                    {
                        return Some(Target::Area(cell, last));
                    }
                    self.position = save;
                }
                (!self.continues_word()).then_some(Target::Cell(cell))
            },
            Part::Column(first) => {
                if !self.eat(':') {
                    return None;
                }
                let Part::Column(last) = self.cell_part()? else {
                    return None;
                };
                (!self.continues_word()).then_some(Target::Columns(first, last))
            },
        }
    }

    fn continues_word(&self) -> bool {
        self.peek()
            .is_some_and(|c| c.is_alphanumeric() || matches!(c, '_' | '.' | '(' | '!' | '['))
    }

    fn try_rows(&mut self) -> Option<Target> {
        let first = self.row_part()?;
        if !self.eat(':') {
            return None;
        }
        let last = self.row_part()?;
        (!self.continues_word()).then_some(Target::Rows(first, last))
    }

    fn row_part(&mut self) -> Option<CellRef> {
        let absolute = self.eat('$');
        let row = self.digits()?;
        Some(CellRef::new(row.checked_sub(1)?, 0, absolute, false))
    }

    fn digits(&mut self) -> Option<u32> {
        let mut value: u32 = 0;
        let mut any = false;
        while let Some(digit) = self.peek().and_then(|c| c.to_digit(10)) {
            value = value.checked_mul(10)?.checked_add(digit)?;
            self.position += 1;
            any = true;
        }
        (any && value >= 1 && value - 1 <= MAX_ROW).then_some(value)
    }

    fn cell_part(&mut self) -> Option<Part> {
        let column_absolute = self.eat('$');
        let mut column: u32 = 0;
        let mut letters = 0;
        while let Some(c) = self.peek().filter(char::is_ascii_alphabetic) {
            column = column * 26 + (u32::from(c.to_ascii_uppercase()) - u32::from('A') + 1);
            letters += 1;
            self.position += 1;
            if letters > 3 {
                return None;
            }
        }
        if letters == 0 || column - 1 > MAX_COLUMN {
            return None;
        }
        let column = column - 1;
        let row_absolute = self.eat('$');
        if !self.peek().is_some_and(|c| c.is_ascii_digit()) {
            if row_absolute {
                return None;
            }
            return Some(Part::Column(CellRef::new(
                0,
                column,
                false,
                column_absolute,
            )));
        }
        let row = self.digits()?;
        Some(Part::Cell(CellRef::new(
            row - 1,
            column,
            row_absolute,
            column_absolute,
        )))
    }
}

enum Part {
    Cell(CellRef),
    Column(CellRef),
}

/// Whether the `:` at `colon` starts the second sheet of a `First:Last!`
/// span rather than a range operator.
fn is_sheet_span_start(chars: &[char], colon: usize) -> bool {
    let mut index = colon + 1;
    while let Some(c) = chars.get(index) {
        match c {
            '!' => return index > colon + 1,
            c if c.is_alphanumeric() || matches!(c, '_' | '.') => index += 1,
            _ => return false,
        }
    }
    false
}

/// A function name in canonical case: the `_xlfn.`, `_xlws.` and `_xll.`
/// prefixes in lower case, the rest in upper case.
#[must_use]
pub fn function_case(word: &str) -> String {
    let mut rest = word;
    let mut out = String::new();
    loop {
        let lower = rest.to_ascii_lowercase();
        let Some(prefix) = ["_xlfn.", "_xlws.", "_xll."]
            .into_iter()
            .find(|prefix| lower.starts_with(prefix))
        else {
            break;
        };
        out.push_str(prefix);
        rest = &rest[prefix.len()..];
    }
    let upper = rest.to_ascii_uppercase();
    if !out.is_empty() || super::functions::biff12_by_name(&upper).is_some() {
        out.push_str(&upper);
    } else {
        out.push_str(rest);
    }
    out
}

/// Splits `[n]Sheet` into its book number and sheet text.
fn split_book(text: &str) -> (Option<u32>, String) {
    if let Some(rest) = text.strip_prefix('[')
        && let Some(close) = rest.find(']')
        && let Ok(book) = rest[..close].parse::<u32>()
    {
        return (Some(book), rest[close + 1..].to_owned());
    }
    (None, text.to_owned())
}

fn scope_for(book: Option<u32>, sheets: Option<&str>) -> SheetScope {
    let (first, last) = match sheets {
        None => (None, None),
        Some(text) => match text.split_once(':') {
            Some((first, last)) => (Some(first.to_owned()), Some(last.to_owned())),
            None => (Some(text.to_owned()), None),
        },
    };
    // Link zero denotes this workbook, with the same lexical sheet rules.
    match (book.filter(|id| *id != 0), first, last) {
        (Some(book), first, last) => SheetScope::External { book, first, last },
        (None, Some(first), Some(last)) => SheetScope::Span(first, last),
        (None, Some(first), None) => SheetScope::Sheet(first),
        (None, None, _) => SheetScope::Local,
    }
}

/// Removes BIFF renderer grouping while retaining written parentheses
/// and those needed by the surrounding operator. A doubled pair contains
/// one written pair.
#[must_use]
pub fn clean_rendered(expr: Expr) -> Expr {
    clean_grouping(expr, false)
}

/// Remove the grouping introduced by the BIFF8 binary operator renderer.
/// Parentheses around scalar operands are explicit PtgParen tokens.
#[must_use]
pub fn clean_rendered_xls(expr: Expr) -> Expr {
    clean_grouping(expr, true)
}

fn clean_grouping(expr: Expr, xls: bool) -> Expr {
    // `bare_union` holds where a comma can only join references: a union
    // elsewhere stays grouped so its comma cannot separate arguments.
    fn clean(expr: Expr, minimum: u8, bare_union: bool, xls: bool) -> Expr {
        match expr {
            Expr::Paren(inner) => match *inner {
                Expr::Paren(written) if !xls => {
                    Expr::Paren(Box::new(clean(*written, 0, true, xls)))
                },
                Expr::Binary(op, ..)
                    if (op == BinaryOp::Union && !bare_union)
                        || op.precedence() < minimum
                        || (xls && minimum == PERCENT_PRECEDENCE) =>
                {
                    Expr::Paren(Box::new(clean(*inner, 0, true, xls)))
                },
                // A rendered range operator parses as a single area. A
                // scalar in BIFF8 has no implicit grouping to discard.
                Expr::Reference(Reference {
                    target: Target::Area(..) | Target::Rows(..) | Target::Columns(..),
                    ..
                }) if minimum != PERCENT_PRECEDENCE => clean(*inner, minimum, bare_union, xls),
                Expr::Reference(_) | Expr::Name(_) | Expr::Number(_) if !xls => {
                    clean(*inner, minimum, bare_union, xls)
                },
                Expr::Binary(..) => clean(*inner, minimum, bare_union, xls),
                other => Expr::Paren(Box::new(clean(other, 0, true, xls))),
            },
            Expr::Binary(operator, left, right) => {
                let precedence = operator.precedence();
                Expr::Binary(
                    operator,
                    Box::new(clean(
                        *left,
                        precedence,
                        bare_union && operator == BinaryOp::Union,
                        xls,
                    )),
                    Box::new(clean(*right, precedence + 1, false, xls)),
                )
            },
            Expr::Unary(operator, operand) => Expr::Unary(
                operator,
                Box::new(clean(*operand, UNARY_PRECEDENCE, false, xls)),
            ),
            Expr::Percent(operand) => {
                Expr::Percent(Box::new(clean(*operand, PERCENT_PRECEDENCE, false, xls)))
            },
            Expr::Call(function, arguments) => Expr::Call(
                function,
                arguments
                    .into_iter()
                    .map(|arg| clean(arg, 0, false, xls))
                    .collect(),
            ),
            other => other,
        }
    }
    clean(expr, 0, true, xls)
}

/// Prints an expression as SpreadsheetML formula text, without `=`.
#[must_use]
pub fn print(expr: &Expr) -> String {
    let mut out = String::new();
    write_expr(&mut out, expr);
    out
}

fn write_expr(out: &mut String, expr: &Expr) {
    match expr {
        Expr::Number(value) => out.push_str(&number(*value)),
        Expr::Text(value) => write_string(out, value),
        Expr::Bool(value) => out.push_str(if *value { "TRUE" } else { "FALSE" }),
        Expr::Error(error) => out.push_str(error.text()),
        Expr::Missing => {},
        Expr::Array(rows) => {
            out.push('{');
            for (row_index, row) in rows.iter().enumerate() {
                if row_index > 0 {
                    out.push(';');
                }
                for (index, value) in row.iter().enumerate() {
                    if index > 0 {
                        out.push(',');
                    }
                    match value {
                        Constant::Number(value) => out.push_str(&number(*value)),
                        Constant::Text(value) => write_string(out, value),
                        Constant::Bool(value) => {
                            out.push_str(if *value { "TRUE" } else { "FALSE" })
                        },
                        Constant::Error(error) => out.push_str(error.text()),
                        Constant::Empty => {},
                    }
                }
            }
            out.push('}');
        },
        Expr::Reference(reference) => {
            write_scope(out, &reference.scope);
            write_target(out, reference.target);
        },
        Expr::Name(name) => {
            write_scope(out, &name.scope);
            out.push_str(&name.name);
        },
        Expr::Structured(text) => out.push_str(text),
        Expr::Call(function, arguments) => {
            match function {
                Function::Named(name) => out.push_str(name),
                Function::Custom(name) => {
                    write_scope(out, &name.scope);
                    out.push_str(&name.name);
                },
            }
            out.push('(');
            for (index, argument) in arguments.iter().enumerate() {
                if index > 0 {
                    out.push(',');
                }
                write_expr(out, argument);
            }
            out.push(')');
        },
        Expr::Unary(operator, operand) => {
            out.push(match operator {
                UnaryOp::Plus => '+',
                UnaryOp::Minus => '-',
            });
            write_expr(out, operand);
        },
        Expr::Binary(operator, left, right) => {
            write_expr(out, left);
            out.push_str(operator.text());
            write_expr(out, right);
        },
        Expr::Percent(operand) => {
            write_expr(out, operand);
            out.push('%');
        },
        Expr::Paren(inner) => {
            out.push('(');
            write_expr(out, inner);
            out.push(')');
        },
    }
}

fn write_string(out: &mut String, value: &str) {
    out.push('"');
    for c in value.chars() {
        if c == '"' {
            out.push('"');
        }
        out.push(c);
    }
    out.push('"');
}

/// A number as Excel writes it in formula text: the shortest round-trip
/// digits, with `E+nn` exponents for very large or small magnitudes.
#[must_use]
pub fn number(value: f64) -> String {
    let magnitude = value.abs();
    if magnitude != 0.0 && !(1e-9..1e21).contains(&magnitude) {
        let text = format!("{value:E}");
        return match text.split_once('E') {
            Some((mantissa, exponent)) if !exponent.starts_with('-') => {
                format!("{mantissa}E+{exponent}")
            },
            _ => text,
        };
    }
    format!("{value}")
}

/// Whether a sheet name must be quoted in a reference prefix.
#[must_use]
pub fn needs_quotes(name: &str) -> bool {
    let mut chars = name.chars();
    let Some(first) = chars.next() else {
        return true;
    };
    if first.is_ascii_digit() || !(first.is_alphabetic() || first == '_') {
        return true;
    }
    if name
        .chars()
        .any(|c| !(c.is_alphanumeric() || c == '_' || c == '.'))
    {
        return true;
    }
    // A name that reads as a cell reference or an R1C1 reference.
    let mut probe = Parser {
        chars: name.chars().collect(),
        position: 0,
        depth: 0,
    };
    if matches!(probe.cell_part(), Some(Part::Cell(_))) && probe.position == probe.chars.len() {
        return true;
    }
    let upper = name.to_ascii_uppercase();
    upper.starts_with('R') && upper[1..].chars().all(|c| c.is_ascii_digit() || c == 'C')
        || upper == "TRUE"
        || upper == "FALSE"
}

fn quote_into(out: &mut String, text: &str) {
    out.push('\'');
    for c in text.chars() {
        if c == '\'' {
            out.push('\'');
        }
        out.push(c);
    }
    out.push('\'');
}

fn write_scope(out: &mut String, scope: &SheetScope) {
    match scope {
        SheetScope::Local => {},
        SheetScope::Sheet(name) => {
            if needs_quotes(name) {
                quote_into(out, name);
            } else {
                out.push_str(name);
            }
            out.push('!');
        },
        SheetScope::Span(first, last) => {
            if needs_quotes(first) || needs_quotes(last) {
                quote_into(out, &format!("{first}:{last}"));
            } else {
                out.push_str(first);
                out.push(':');
                out.push_str(last);
            }
            out.push('!');
        },
        SheetScope::Deleted => out.push_str("#REF!"),
        SheetScope::External { book, first, last } => {
            let sheets = match (first, last) {
                (Some(first), Some(last)) => format!("{first}:{last}"),
                (Some(first), None) => first.clone(),
                _ => String::new(),
            };
            let quoted = first.as_deref().is_some_and(needs_quotes)
                || last.as_deref().is_some_and(needs_quotes);
            if quoted {
                quote_into(out, &format!("[{book}]{sheets}"));
            } else {
                out.push('[');
                out.push_str(&book.to_string());
                out.push(']');
                out.push_str(&sheets);
            }
            out.push('!');
        },
    }
}

/// The column letters of a zero-based column.
#[must_use]
pub fn column_letters(column: u32) -> String {
    let mut letters = Vec::new();
    let mut value = column + 1;
    while value > 0 {
        let remainder = (value - 1) % 26;
        letters.push(char::from(b'A' + u8::try_from(remainder).unwrap_or(0)));
        value = (value - 1) / 26;
    }
    letters.iter().rev().collect()
}

fn write_cell(out: &mut String, cell: CellRef) {
    if cell.column_absolute {
        out.push('$');
    }
    out.push_str(&column_letters(cell.column));
    if cell.row_absolute {
        out.push('$');
    }
    out.push_str(&(cell.row + 1).to_string());
}

fn write_target(out: &mut String, target: Target) {
    match target {
        Target::Cell(cell) => write_cell(out, cell),
        Target::Area(first, last) => {
            write_cell(out, first);
            out.push(':');
            write_cell(out, last);
        },
        Target::Columns(first, last) => {
            for (index, cell) in [first, last].into_iter().enumerate() {
                if index > 0 {
                    out.push(':');
                }
                if cell.column_absolute {
                    out.push('$');
                }
                out.push_str(&column_letters(cell.column));
            }
        },
        Target::Rows(first, last) => {
            for (index, cell) in [first, last].into_iter().enumerate() {
                if index > 0 {
                    out.push(':');
                }
                if cell.row_absolute {
                    out.push('$');
                }
                out.push_str(&(cell.row + 1).to_string());
            }
        },
        Target::Error => out.push_str("#REF!"),
    }
}

/// An `A1` or `A1:B2` range text of zero-based inclusive bounds.
#[must_use]
pub fn range_text(first_row: u32, first_column: u32, last_row: u32, last_column: u32) -> String {
    let mut out = String::new();
    write_cell(
        out_ref(&mut out),
        CellRef::new(first_row, first_column, false, false),
    );
    if (first_row, first_column) != (last_row, last_column) {
        out.push(':');
        write_cell(&mut out, CellRef::new(last_row, last_column, false, false));
    }
    out
}

fn out_ref(out: &mut String) -> &mut String {
    out
}

/// Parses `A1` or `A1:B2` (with optional `$`) into zero-based inclusive
/// bounds `(first_row, first_column, last_row, last_column)`.
#[must_use]
pub fn parse_range(text: &str) -> Option<(u32, u32, u32, u32)> {
    let mut parser = Parser {
        chars: text.trim().chars().collect(),
        position: 0,
        depth: 0,
    };
    let target = parser.try_target()?;
    if parser.position != parser.chars.len() {
        return None;
    }
    match target {
        Target::Cell(cell) => Some((cell.row, cell.column, cell.row, cell.column)),
        Target::Area(first, last) => Some((
            first.row.min(last.row),
            first.column.min(last.column),
            first.row.max(last.row),
            first.column.max(last.column),
        )),
        Target::Columns(first, last) => Some((0, first.column, MAX_ROW, last.column)),
        Target::Rows(first, last) => Some((first.row, 0, last.row, MAX_COLUMN)),
        Target::Error => None,
    }
}

#[cfg(test)]
mod tests {
    use super::*;

    #[track_caller]
    fn round_trip(text: &str) {
        let parsed = parse(text).unwrap_or_else(|error| panic!("{text}: {error:?}"));
        assert_eq!(print(&parsed), text, "{parsed:?}");
    }

    #[test]
    fn formulas_round_trip_through_text() {
        for text in [
            "1+2*3",
            "(1+2)*3",
            "-A1^2",
            "A1%",
            "SUM(A1:B2,$C$3,D:D,1:1,$E:$F,$2:$3)",
            "Sheet1!A1+'My Sheet'!$B$2",
            "SUM(Sheet1:Sheet3!A1)",
            "SUM('Jan 1:Mar 3'!A1)",
            "[1]Sheet1!A1",
            "'[2]Other sheet'!A1:B2",
            "[1]!Name",
            "Sheet1!Name+Total",
            "IF(A1>0,\"yes\",\"say \"\"no\"\"\")",
            "{1,2;3,4}",
            "{\"a\",TRUE,#N/A,-1.5}",
            "#DIV/0!",
            "Sheet1!#REF!",
            "IF(,1,)",
            "_xlfn.IFS(A1,1)",
            "_xlfn._xlws.SORT(A1:A3)",
            "Table1[[#This Row],[Col]]",
            "Table1[Col]",
            "SUM((A1,B1))",
            "A1:B2 B1:C3",
            "TRUE+FALSE",
            "1E+21",
            "0.5",
            "A1<>B1",
            "A1>=B1",
            "XFD1048576",
            "MyFunc(1,2)",
            "Sheet1!$A:$A,Sheet1!$1:$1",
        ] {
            round_trip(text);
        }
    }

    #[test]
    fn rendered_grouping_is_undone() {
        let clean = |text: &str| print(&clean_rendered(parse(text).unwrap()));
        assert_eq!(clean("(A1+B1)"), "A1+B1");
        assert_eq!(clean("(((A1+B1))*2)"), "(A1+B1)*2");
        assert_eq!(clean("-(A1)"), "-A1");
        assert_eq!(clean("SUM((A1*2),3)"), "SUM(A1*2,3)");
        assert_eq!(clean("(A:A,1:1)"), "A:A,1:1");
        assert_eq!(clean("((A1,B1),C1)"), "A1,B1,C1");
        assert_eq!(clean("((A1,B1))"), "(A1,B1)");
        assert_eq!(clean("SUM((A1,B1))"), "SUM((A1,B1))");
        assert_eq!(clean("SUM(((A1,B1),C1),2)"), "SUM((A1,B1,C1),2)");
        assert_eq!(clean("SUM(((A1,B1) C1))"), "SUM((A1,B1) C1)");
    }

    #[test]
    fn leading_equals_and_spaces_are_tolerated() {
        assert_eq!(print(&parse("= SUM( A1 , B1 )").unwrap()), "SUM(A1,B1)");
        assert_eq!(print(&parse("A1 + 1").unwrap()), "A1+1");
    }

    #[test]
    fn names_that_look_like_cells_beyond_the_grid_are_names() {
        assert!(matches!(parse("XFE1").unwrap(), Expr::Name(_)));
        assert!(matches!(parse("TAX2024").unwrap(), Expr::Reference(_)));
        assert!(matches!(parse("Sales_2024").unwrap(), Expr::Name(_)));
    }

    #[test]
    fn invalid_text_is_refused() {
        for text in ["1+", "SUM(1", "\"open", "{1,2;3}", ")"] {
            assert!(parse(text).is_err(), "{text}");
        }
    }

    #[test]
    fn sheet_names_are_quoted_when_needed() {
        assert!(!needs_quotes("Sheet1"));
        assert!(needs_quotes("My Sheet"));
        assert!(needs_quotes("A1"));
        assert!(needs_quotes("R1C1"));
        assert!(needs_quotes("1abc"));
        assert_eq!(column_letters(0), "A");
        assert_eq!(column_letters(16_383), "XFD");
        assert_eq!(parse_range("B2:A1"), Some((0, 0, 1, 1)));
        assert_eq!(range_text(0, 0, 1, 1), "A1:B2");
    }
}
