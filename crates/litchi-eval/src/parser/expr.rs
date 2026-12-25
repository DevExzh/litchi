//! Expression parsing with explicit operator and operand stacks.

use super::ast::{BinaryOp, Expr};
use super::literal::parse_literal;
use super::reference::{parse_range_reference, parse_single_cell_reference};

#[derive(Debug, Clone)]
enum Token {
    Atom(String),
    Plus,
    Minus,
    Star,
    Slash,
    Comma,
    LParen,
    RParen,
    Eq,
    Lt,
    Gt,
    Le,
    Ge,
    Ne,
}

/// Parse a full expression string into an AST.
///
/// Supported grammar (minimal subset):
///
/// expr  := term (("+" | "-") term)*
/// term  := factor (("*" | "/") factor)*
/// factor:= "-" factor
///        | primary
/// primary := ATOM        // literal, reference, or function name
///          | "(" expr ")"
pub fn parse_expression(current_sheet: &str, input: &str) -> Option<Expr> {
    parse_tree(current_sheet, input).map(|mut tree| std::mem::replace(&mut tree.expr, LEAF))
}

/// Recognize a call even within another expression, without treating a
/// quoted string, a worksheet name or a longer identifier as a call.
pub(crate) fn calls_subtotal(input: &str) -> bool {
    input.as_bytes().windows(8).any(|part| part.eq_ignore_ascii_case(b"SUBTOTAL"))
        && tokenize(input).is_some_and(|tokens| {
            tokens.windows(2).any(|pair| {
                matches!(pair, [Token::Atom(name), Token::LParen] if name.eq_ignore_ascii_case("SUBTOTAL"))
            })
        })
}

fn tokenize(input: &str) -> Option<Vec<Token>> {
    let mut tokens = Vec::new();
    let mut chars = input.chars().peekable();

    while let Some(ch) = chars.peek().copied() {
        if ch.is_whitespace() {
            chars.next();
            continue;
        }

        // String literal starting with '"' – consume until the matching
        // closing quote, allowing for doubled quotes inside (Excel-style
        // escaping). The whole literal, including quotes, becomes a single
        // Atom token so that parse_literal can handle it.
        if ch == '"' {
            let mut buf = String::new();
            buf.push('"');
            chars.next();

            while let Some(c) = chars.next() {
                buf.push(c);
                if c == '"' {
                    // Escaped quote "" inside the string – keep both
                    // characters and continue.
                    if chars.peek() == Some(&'"') {
                        buf.push('"');
                        chars.next();
                        continue;
                    }
                    // Closing quote.
                    break;
                }
            }

            if !buf.ends_with('"') {
                // Unterminated string literal.
                return None;
            }

            tokens.push(Token::Atom(buf));
            continue;
        }

        match ch {
            '+' => {
                tokens.push(Token::Plus);
                chars.next();
            },
            '-' => {
                tokens.push(Token::Minus);
                chars.next();
            },
            '*' => {
                tokens.push(Token::Star);
                chars.next();
            },
            '/' => {
                tokens.push(Token::Slash);
                chars.next();
            },
            '=' => {
                tokens.push(Token::Eq);
                chars.next();
            },
            '<' => {
                chars.next();
                match chars.peek().copied() {
                    Some('=') => {
                        chars.next();
                        tokens.push(Token::Le);
                    },
                    Some('>') => {
                        chars.next();
                        tokens.push(Token::Ne);
                    },
                    _ => tokens.push(Token::Lt),
                }
            },
            '>' => {
                chars.next();
                match chars.peek().copied() {
                    Some('=') => {
                        chars.next();
                        tokens.push(Token::Ge);
                    },
                    _ => tokens.push(Token::Gt),
                }
            },
            ',' => {
                tokens.push(Token::Comma);
                chars.next();
            },
            '(' => {
                tokens.push(Token::LParen);
                chars.next();
            },
            ')' => {
                tokens.push(Token::RParen);
                chars.next();
            },
            _ => {
                // Collect an atom until we hit whitespace or an operator/paren.
                let mut buf = String::new();
                while let Some(c) = chars.peek().copied() {
                    // The slash in #N/A or #DIV/0! belongs to the error
                    // constant. A subsequent slash is still division.
                    if c == '/'
                        && (buf.eq_ignore_ascii_case("#N") || buf.eq_ignore_ascii_case("#DIV"))
                    {
                        buf.push(c);
                        chars.next();
                        continue;
                    }
                    if c.is_whitespace()
                        || matches!(c, '+' | '-' | '*' | '/' | '(' | ')' | ',' | '<' | '>' | '=')
                    {
                        break;
                    }
                    buf.push(c);
                    chars.next();
                }

                if buf.is_empty() {
                    return None;
                }

                tokens.push(Token::Atom(buf));
            },
        }
    }

    Some(tokens)
}

/// A parsed expression that is destroyed without deep recursion: a long chain
/// of operators makes a tree as high as the formula is long.
pub(crate) struct Tree {
    expr: Expr,
    height: usize,
}

/// The height a tree may have to be dropped by recursion.
const RECURSION: usize = 64;

impl std::ops::Deref for Tree {
    type Target = Expr;

    fn deref(&self) -> &Expr {
        &self.expr
    }
}

impl Drop for Tree {
    fn drop(&mut self) {
        if self.height > RECURSION {
            dismantle(&mut self.expr);
        }
    }
}

/// Operands with their heights, dropped like a [`Tree`] when the formula
/// turns out to be invalid.
#[derive(Default)]
struct Operands(Vec<(Expr, usize)>);

impl Drop for Operands {
    fn drop(&mut self) {
        for (expr, height) in &mut self.0 {
            if *height > RECURSION {
                dismantle(expr);
            }
        }
    }
}

const LEAF: Expr = Expr::Literal(litchi_core::sheet::CellValue::Empty);

fn dismantle(expr: &mut Expr) {
    let mut pending = Vec::new();
    detach_operands(expr, &mut pending);
    while let Some(mut expr) = pending.pop() {
        detach_operands(&mut expr, &mut pending);
    }
}

/// Move the operands that hold further operands to `pending`.
fn detach_operands(expr: &mut Expr, pending: &mut Vec<Expr>) {
    let mut detach = |operand: &mut Expr| {
        if matches!(
            operand,
            Expr::UnaryMinus(_) | Expr::Binary { .. } | Expr::FunctionCall { .. }
        ) {
            pending.push(std::mem::replace(operand, LEAF));
        }
    };
    match expr {
        Expr::UnaryMinus(operand) => detach(operand),
        Expr::Binary { left, right, .. } => {
            detach(left);
            detach(right);
        },
        Expr::FunctionCall { args, .. } => args.iter_mut().for_each(detach),
        _ => {},
    }
}

enum Pending {
    Minus,
    Binary(BinaryOp, u8),
    Group {
        function: Option<String>,
        start: usize,
    },
}

fn atom(sheet: &str, text: String) -> Expr {
    if let Some(range) = parse_range_reference(sheet, &text) {
        Expr::Range(range)
    } else if let Some((sheet, row, col)) = parse_single_cell_reference(sheet, &text) {
        Expr::Reference { sheet, row, col }
    } else {
        Expr::Name(text)
    }
}

pub(crate) fn parse_tree(sheet: &str, input: &str) -> Option<Tree> {
    let mut tokens = tokenize(input)?.into_iter().peekable();
    let mut pending = Vec::new();
    let mut operands = Operands::default();
    let values = &mut operands.0;
    let mut needs_operand = true;
    loop {
        let token = tokens.next();
        if needs_operand {
            match token {
                Some(Token::Minus) => pending.push(Pending::Minus),
                Some(Token::LParen) => pending.push(Pending::Group {
                    function: None,
                    start: values.len(),
                }),
                Some(Token::Atom(text)) => {
                    let expr = if let Some(value) = parse_literal(&text) {
                        Expr::Literal(value)
                    } else if tokens.next_if(|t| matches!(t, Token::LParen)).is_some() {
                        let name = text.to_uppercase();
                        if tokens.next_if(|t| matches!(t, Token::RParen)).is_none() {
                            pending.push(Pending::Group {
                                function: Some(name),
                                start: values.len(),
                            });
                            continue;
                        }
                        Expr::FunctionCall {
                            name,
                            args: Vec::new(),
                        }
                    } else {
                        atom(sheet, text)
                    };
                    values.push((expr, 0));
                    needs_operand = false;
                },
                _ => return None,
            }
            continue;
        }
        let (op, strength) = match token {
            Some(Token::Eq) => (Some(BinaryOp::Eq), 1),
            Some(Token::Ne) => (Some(BinaryOp::Ne), 1),
            Some(Token::Gt) => (Some(BinaryOp::Gt), 1),
            Some(Token::Ge) => (Some(BinaryOp::Ge), 1),
            Some(Token::Lt) => (Some(BinaryOp::Lt), 1),
            Some(Token::Le) => (Some(BinaryOp::Le), 1),
            Some(Token::Plus) => (Some(BinaryOp::Add), 2),
            Some(Token::Minus) => (Some(BinaryOp::Sub), 2),
            Some(Token::Star) => (Some(BinaryOp::Mul), 3),
            Some(Token::Slash) => (Some(BinaryOp::Div), 3),
            Some(Token::Comma | Token::RParen) | None => (None, 0),
            _ => return None,
        };
        while let Some(last) = pending.last() {
            let result = match *last {
                Pending::Group { .. } => break,
                Pending::Binary(op, priority) => {
                    if priority < strength {
                        break;
                    }
                    let (Some(right), Some(left)) = (values.pop(), values.pop()) else {
                        return None;
                    };
                    let height = 1 + left.1.max(right.1);
                    let expr = Expr::Binary {
                        op,
                        left: Box::new(left.0),
                        right: Box::new(right.0),
                    };
                    (expr, height)
                },
                Pending::Minus => {
                    let inner = values.pop()?;
                    (Expr::UnaryMinus(Box::new(inner.0)), 1 + inner.1)
                },
            };
            pending.pop();
            values.push(result);
        }
        if let Some(op) = op {
            pending.push(Pending::Binary(op, strength));
            needs_operand = true;
        } else if matches!(token, Some(Token::Comma)) {
            if !matches!(
                pending.last(),
                Some(Pending::Group {
                    function: Some(_),
                    ..
                })
            ) {
                return None;
            }
            needs_operand = true;
        } else if token.is_none() {
            return if pending.is_empty() && values.len() == 1 {
                values.pop().map(|(expr, height)| Tree { expr, height })
            } else {
                None
            };
        } else {
            let Some(Pending::Group { function, start }) = pending.pop() else {
                return None;
            };
            if let Some(name) = function {
                let height = values[start..].iter().map(|value| value.1).max();
                let args = values.drain(start..).map(|value| value.0).collect();
                let call = Expr::FunctionCall { name, args };
                values.push((call, 1 + height.unwrap_or(0)));
            }
        }
    }
}

#[cfg(test)]
mod tests {
    use super::{parse_expression, tokenize};

    #[test]
    fn error_literals_can_be_divided_or_quoted() {
        use crate::parser::{BinaryOp, Expr};
        use litchi_core::sheet::CellValue;

        for code in ["#N/A", "#DIV/0!", "#NAME?", "#REF!", "#VALUE!", "#NUM!"] {
            let input = format!("{}/2", code.to_ascii_lowercase());
            let Some(Expr::Binary {
                op: BinaryOp::Div,
                left,
                ..
            }) = parse_expression("Sheet1", &input)
            else {
                panic!("expected division in {input}");
            };
            assert!(matches!(*left, Expr::Literal(CellValue::Error(ref text)) if text == code));
            assert!(matches!(
                parse_expression("Sheet1", &format!("\"{code}\"")),
                Some(Expr::Literal(CellValue::String(ref text))) if text == code
            ));
        }
    }

    #[test]
    fn subtotal_calls_are_distinct_from_labels_and_names() {
        assert!(super::calls_subtotal("=1+subtotal(9,A1:A3)"));
        assert!(super::calls_subtotal("IF(B4,SUBTOTAL(2,A1:A3),0)"));
        assert!(!super::calls_subtotal(r#"LEN("SUBTOTAL(9,A1)")"#));
        assert!(!super::calls_subtotal("MY_SUBTOTAL(9,A1)"));
        assert!(!super::calls_subtotal("'SUBTOTAL(9)'!A1"));
    }

    #[test]
    fn parses_function_with_range_arguments() {
        let expr = parse_expression("Sheet1", "SUMXMY2(A1:A2,B1:B2)");
        assert!(
            expr.is_some(),
            "parser failed on SUMXMY2 with ranges; tokens: {:?}",
            tokenize("SUMXMY2(A1:A2,B1:B2)")
        );
    }
}

#[test]
fn deep_trees_are_built_evaluated_and_dropped_without_recursion() {
    use crate::engine::{evaluate_expression, test_helpers::TestEngine, to_number};

    let engine = TestEngine::new();
    for (prefix, suffix, expected) in [
        ("(", ")", 1.0),
        ("SUM(", ")", 1.0),
        ("-", "", 1.0),
        ("1+", "", 100_001.0),
    ] {
        let input = format!("{}1{}", prefix.repeat(100_000), suffix.repeat(100_000));
        let expr = parse_tree("Sheet1", &input).unwrap();
        let value = evaluate_expression(engine.ctx(), "Sheet1", &expr).unwrap();
        assert_eq!(to_number(&value), Some(expected), "{prefix}");
    }
    // An unfinished formula drops the operands read so far.
    assert!(parse_tree("Sheet1", &format!("{}1", "ABS(-".repeat(100_000))).is_none());
    assert!(parse_tree("Sheet1", &format!("{}1 1", "1+".repeat(100_000))).is_none());
}
