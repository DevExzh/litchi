//! Printing an expression as SpreadsheetML formula text.

use super::{number, write_scope, write_string, write_target};
use crate::formula::{Constant, Expr, Function, NameRef, UnaryOp};

/// What remains to be written, last first.
enum Step<'a> {
    Expr(&'a Expr),
    Text(&'static str),
}

/// Prints an expression as SpreadsheetML formula text, without `=`.
#[must_use]
pub fn print(expr: &Expr) -> String {
    let mut out = String::new();
    let mut pending = Vec::with_capacity(16);
    write_node(&mut out, expr, &mut pending);
    while let Some(step) = pending.pop() {
        match step {
            Step::Expr(expr) => write_node(&mut out, expr, &mut pending),
            Step::Text(text) => out.push_str(text),
        }
    }
    out
}

/// Write a node down to the end of its first operand and queue the rest.
#[inline(never)]
fn write_node<'a>(out: &mut String, mut expr: &'a Expr, pending: &mut Vec<Step<'a>>) {
    loop {
        expr = match expr {
            Expr::Call(function, arguments) => {
                match function {
                    Function::Named(name) => out.push_str(name),
                    Function::Custom(name) => write_name(out, name),
                }
                out.push('(');
                pending.push(Step::Text(")"));
                let Some((first, rest)) = arguments.split_first() else {
                    return;
                };
                for argument in rest.iter().rev() {
                    pending.push(Step::Expr(argument));
                    pending.push(Step::Text(","));
                }
                first
            },
            Expr::Unary(operator, operand) => {
                out.push(match operator {
                    UnaryOp::Plus => '+',
                    UnaryOp::Minus => '-',
                });
                operand
            },
            Expr::Binary(operator, left, right) => {
                pending.push(Step::Expr(right));
                pending.push(Step::Text(operator.text()));
                left
            },
            Expr::Percent(operand) => {
                pending.push(Step::Text("%"));
                operand
            },
            Expr::Paren(inner) => {
                out.push('(');
                pending.push(Step::Text(")"));
                inner
            },
            operand => return write_operand(out, operand),
        };
    }
}

/// Write a node without operands.
fn write_operand(out: &mut String, expr: &Expr) {
    match expr {
        Expr::Number(value) => write_number(out, *value),
        Expr::Text(value) => write_string(out, value),
        Expr::Bool(value) => out.push_str(if *value { "TRUE" } else { "FALSE" }),
        Expr::Error(error) => out.push_str(error.text()),
        Expr::Array(rows) => write_array(out, rows),
        Expr::Reference(reference) => {
            write_scope(out, &reference.scope);
            write_target(out, reference.target);
        },
        Expr::Name(name) => write_name(out, name),
        Expr::Structured(text) => out.push_str(text),
        _ => {},
    }
}

#[inline(never)]
fn write_name(out: &mut String, name: &NameRef) {
    write_scope(out, &name.scope);
    out.push_str(&name.name);
}

#[inline(never)]
fn write_number(out: &mut String, value: f64) {
    out.push_str(&number(value));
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
                Constant::Number(value) => write_number(out, *value),
                Constant::Text(value) => write_string(out, value),
                Constant::Bool(value) => out.push_str(if *value { "TRUE" } else { "FALSE" }),
                Constant::Error(error) => out.push_str(error.text()),
                Constant::Empty => {},
            }
        }
    }
    out.push('}');
}
