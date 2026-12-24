//! Printing an expression as SpreadsheetML formula text.

use super::{number, write_scope, write_string, write_target};
use crate::formula::{Constant, Expr, Function, UnaryOp};

/// What remains to be written, last first.
enum Step<'a> {
    Expr(&'a Expr),
    Text(&'static str),
}

/// Prints an expression as SpreadsheetML formula text, without `=`.
#[must_use]
pub fn print(expr: &Expr) -> String {
    let mut out = String::new();
    let mut pending = Vec::new();
    let mut next = Some(Step::Expr(expr));
    while let Some(step) = next {
        match step {
            Step::Expr(expr) => write_node(&mut out, expr, &mut pending),
            Step::Text(text) => out.push_str(text),
        }
        next = pending.pop();
    }
    out
}

/// Write a node up to its first operand and queue the rest.
fn write_node<'a>(out: &mut String, expr: &'a Expr, pending: &mut Vec<Step<'a>>) {
    match expr {
        Expr::Number(value) => out.push_str(&number(*value)),
        Expr::Text(value) => write_string(out, value),
        Expr::Bool(value) => out.push_str(if *value { "TRUE" } else { "FALSE" }),
        Expr::Error(error) => out.push_str(error.text()),
        Expr::Missing => {},
        Expr::Array(rows) => write_array(out, rows),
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
            pending.push(Step::Text(")"));
            for (index, argument) in arguments.iter().enumerate().rev() {
                pending.push(Step::Expr(argument));
                if index > 0 {
                    pending.push(Step::Text(","));
                }
            }
        },
        Expr::Unary(operator, operand) => {
            out.push(match operator {
                UnaryOp::Plus => '+',
                UnaryOp::Minus => '-',
            });
            pending.push(Step::Expr(operand));
        },
        Expr::Binary(operator, left, right) => pending.extend([
            Step::Expr(right),
            Step::Text(operator.text()),
            Step::Expr(left),
        ]),
        Expr::Percent(operand) => pending.extend([Step::Text("%"), Step::Expr(operand)]),
        Expr::Paren(inner) => {
            out.push('(');
            pending.extend([Step::Text(")"), Step::Expr(inner)]);
        },
    }
}

fn write_array(out: &mut String, rows: &[Vec<Constant>]) {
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
                Constant::Bool(value) => out.push_str(if *value { "TRUE" } else { "FALSE" }),
                Constant::Error(error) => out.push_str(error.text()),
                Constant::Empty => {},
            }
        }
    }
    out.push('}');
}
