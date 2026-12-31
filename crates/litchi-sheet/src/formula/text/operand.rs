//! Operands and the nodes built from them.
//!
//! A level of nesting keeps one frame of each function on the recursive path
//! on the stack. Everything that does not lead to a deeper level therefore
//! happens in functions of its own, which return before the parser descends.

use super::{
    BinaryOp, ErrorValue, Expr, Function, ParseError, Parser, Reference, SheetScope, UnaryOp,
};

/// What the parser finds where an operand starts.
pub(super) enum Operand {
    /// An operand read completely.
    Whole(Expr),
    /// A sign whose operand follows.
    Signed(UnaryOp),
    /// An opening parenthesis whose content follows.
    Group,
    /// A function whose argument list follows.
    Callee(Function),
}

impl Parser {
    /// Read an operand, or what precedes the deeper level it holds.
    pub(super) fn operand(&mut self) -> Result<Operand, ParseError> {
        self.skip_spaces();
        let Some(first) = self.peek() else {
            return Err(self.error());
        };
        let nested = match first {
            '-' => Operand::Signed(UnaryOp::Minus),
            '+' => Operand::Signed(UnaryOp::Plus),
            '(' => Operand::Group,
            '"' => return self.string().map(Expr::Text).map(Operand::Whole),
            '{' => return self.array().map(Operand::Whole),
            '#' => {
                let error = self.error_or_ref(SheetScope::Local)?;
                // Excel keeps the cell or area after a deleted sheet prefix.
                if matches!(error, Expr::Error(ErrorValue::Ref)) {
                    if self.peek() == Some('#') {
                        return self.after_prefix(SheetScope::Deleted);
                    }
                    let start = self.position;
                    if let Some(target) = self.try_target() {
                        return Ok(Operand::Whole(Expr::Reference(Reference {
                            scope: SheetScope::Deleted,
                            target,
                        })));
                    }
                    self.position = start;
                }
                return Ok(Operand::Whole(error));
            },
            c if c.is_ascii_digit() || c == '.' => {
                return self.number_or_rows().map(Operand::Whole);
            },
            '\'' | '[' => return self.prefixed(),
            _ => return self.word(),
        };
        self.position += 1;
        if matches!(nested, Operand::Group) {
            self.skip_spaces();
        }
        Ok(nested)
    }

    pub(super) fn signed(&mut self, operator: UnaryOp, operand: Expr) -> Result<Expr, ParseError> {
        self.extend_tree(0)?;
        Ok(Expr::Unary(operator, Box::new(operand)))
    }

    /// Finish a call. `height` is that of its highest argument.
    pub(super) fn close_call(
        &mut self,
        function: Function,
        arguments: Vec<Expr>,
        height: Option<usize>,
    ) -> Result<Expr, ParseError> {
        if let Some(height) = height {
            self.extend_tree(height)?;
        }
        self.percents(Expr::Call(function, arguments))
    }

    /// Read the parenthesis that closes a group around `inner`, and the
    /// percent signs that follow it.
    pub(super) fn close_group(&mut self, inner: Expr) -> Result<Expr, ParseError> {
        self.skip_spaces();
        self.expect(')')?;
        self.extend_tree(0)?;
        self.percents(Expr::Paren(Box::new(inner)))
    }

    /// Wrap an operand in the percent signs that follow it.
    pub(super) fn percents(&mut self, mut operand: Expr) -> Result<Expr, ParseError> {
        loop {
            let save = self.position;
            self.skip_spaces();
            if !self.eat('%') {
                self.position = save;
                return Ok(operand);
            }
            self.extend_tree(0)?;
            operand = Expr::Percent(Box::new(operand));
        }
    }
}

#[test]
fn a_deleted_sheet_keeps_its_reference_target() {
    use super::{parse, print};

    for text in [
        "#REF!E2",
        "#REF!$A$2:$C$4",
        "#REF!A:B",
        "#REF!1:3",
        "#REF!#REF!",
    ] {
        let expr = parse(text).unwrap();
        assert!(matches!(
            expr,
            Expr::Reference(Reference {
                scope: SheetScope::Deleted,
                ..
            })
        ));
        assert_eq!(print(&expr), text);
    }
    assert!(matches!(parse("#REF!"), Ok(Expr::Error(ErrorValue::Ref))));
    assert!(parse("#REF!missing").is_err());
}

pub(super) fn joined(operator: BinaryOp, left: Expr, right: Expr) -> Expr {
    Expr::Binary(operator, Box::new(left), Box::new(right))
}

#[test]
fn a_nesting_level_fits_a_small_stack() {
    use super::parse;
    let run = || {
        for (prefix, suffix) in [
            ("(", ")"),
            ("SUM(", ")"),
            ("1+LOG10 (", ")"),
            ("-Sheet1!F(", ")"),
            ("1 '[1]My sheet'!F(1,", ")%"),
        ] {
            let nested = |levels| {
                let (open, close) = (prefix.repeat(levels), suffix.repeat(levels));
                parse(&format!("{open}1{close}"))
            };
            assert!(nested(64).is_ok(), "{prefix}");
            assert!(nested(100_000).is_err(), "{prefix}");
        }
    };
    // Unoptimized frames are several times larger, and their size differs
    // between platforms. A thread has 2 MiB unless it asks for more.
    let size = if cfg!(debug_assertions) { 1536 } else { 512 };
    std::thread::Builder::new()
        .stack_size(size << 10)
        .spawn(run)
        .unwrap()
        .join()
        .unwrap();
}
