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
    checked_expression(current_sheet, input).ok().flatten()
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

// Grouping does not add an AST node. Account for operators as they are
// reduced, including left-associated chains that don't nest in the text.
// This bounds recursive destruction of a completed or partially built tree.
// The evaluator accounts for actual call frames separately.
const MAX_DEPTH: usize = 4096;

struct Operand {
    expr: Expr,
    depth: usize,
}

impl Operand {
    fn checked(expr: Expr, depth: usize) -> litchi_core::sheet::Result<Self> {
        if depth > MAX_DEPTH {
            return Err(litchi_core::sheet::Error::Limit {
                kind: litchi_core::sheet::LimitKind::Depth,
                observed: depth,
                maximum: MAX_DEPTH,
            });
        }
        Ok(Self { expr, depth })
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

pub(crate) fn checked_expression(
    sheet: &str,
    input: &str,
) -> litchi_core::sheet::Result<Option<Expr>> {
    let Some(tokens) = tokenize(input) else {
        return Ok(None);
    };
    let mut tokens = tokens.into_iter().peekable();
    let mut pending = Vec::new();
    let mut values = Vec::<Operand>::new();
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
                    values.push(Operand { expr, depth: 0 });
                    needs_operand = false;
                },
                _ => return Ok(None),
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
            _ => return Ok(None),
        };
        while let Some(last) = pending.last() {
            let result = match *last {
                Pending::Group { .. } => break,
                Pending::Binary(op, priority) => {
                    if priority < strength {
                        break;
                    }
                    let (Some(right), Some(left)) = (values.pop(), values.pop()) else {
                        return Ok(None);
                    };
                    Operand::checked(
                        Expr::Binary {
                            op,
                            left: Box::new(left.expr),
                            right: Box::new(right.expr),
                        },
                        1 + left.depth.max(right.depth),
                    )?
                },
                Pending::Minus => {
                    let Some(inner) = values.pop() else {
                        return Ok(None);
                    };
                    Operand::checked(Expr::UnaryMinus(Box::new(inner.expr)), 1 + inner.depth)?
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
                return Ok(None);
            }
            needs_operand = true;
        } else if token.is_none() {
            return Ok(if pending.is_empty() && values.len() == 1 {
                values.pop().map(|value| value.expr)
            } else {
                None
            });
        } else {
            let Some(Pending::Group { function, start }) = pending.pop() else {
                return Ok(None);
            };
            if let Some(name) = function {
                let depth = values[start..].iter().map(|v| v.depth).max().unwrap_or(0);
                let args = values.drain(start..).map(|v| v.expr).collect();
                values.push(Operand::checked(
                    Expr::FunctionCall { name, args },
                    depth + 1,
                )?);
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
fn nesting_limits_apply_to_the_evaluated_tree() {
    use litchi_core::sheet::{Error, LimitKind};

    let grouped = format!("{}1{}", "(".repeat(100_000), ")".repeat(100_000));
    assert!(matches!(
        checked_expression("Sheet1", &grouped),
        Ok(Some(Expr::Literal(_)))
    ));
    for (prefix, suffix) in [("SUM(", ")"), ("-", ""), ("1+", "")] {
        let input = format!("{}1{}", prefix.repeat(100_000), suffix.repeat(100_000));
        assert!(matches!(
            checked_expression("Sheet1", &input),
            Err(Error::Limit {
                kind: LimitKind::Depth,
                ..
            })
        ));
    }
}

#[test]
fn the_deepest_admitted_expressions_can_be_evaluated() {
    use crate::engine::{evaluate_expression, test_helpers::TestEngine};

    let engine = TestEngine::new();
    for (prefix, suffix, count) in [
        ("SUM(", ")", MAX_DEPTH),
        ("-", "", MAX_DEPTH),
        ("1+", "", MAX_DEPTH),
    ] {
        let input = format!("{}1{}", prefix.repeat(count), suffix.repeat(count));
        let expr = checked_expression("Sheet1", &input).unwrap().unwrap();
        let value = evaluate_expression(engine.ctx(), "Sheet1", &expr).unwrap();
        let expected = if prefix == "1+" { 4097.0 } else { 1.0 };
        assert_eq!(crate::engine::to_number(&value), Some(expected));
    }
}
