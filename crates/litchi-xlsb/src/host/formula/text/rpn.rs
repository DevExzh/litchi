//! One pass from infix text to BIFF12 postfix tokens. Parentheses and
//! calls delimit slices of the operator and argument stacks.

use super::super::{Error, MAX_CELL_FORMULA_BYTES, ParsedFormula, Result, ptg_types as ptg};
use super::ast::CompileExpr;
use super::builtin::BuiltinFunction;
use super::compiler::Compiler;
use super::model::FormulaEncoding;

struct Group {
    function: Option<BuiltinFunction>,
    operators: usize,
    arguments: usize,
}

impl Compiler<'_> {
    pub(super) fn compile_rpn(&mut self, encoding: FormulaEncoding) -> Result<ParsedFormula> {
        let mut rgce = Vec::new();
        let mut rgcb = Vec::new();
        let mut operators = Vec::<(u8, u8)>::new();
        let mut groups = Vec::<Group>::new();
        let mut ends = Vec::new();
        let mut needs_operand = true;
        loop {
            // Each pending operator or open group must emit at least one byte.
            if rgce.len() + operators.len() + groups.len() > MAX_CELL_FORMULA_BYTES {
                return Err(Error::InvalidFormula(
                    "formula exceeds the XLSB token limit",
                ));
            }
            self.skip_spaces();
            let next = self.input.as_bytes().get(self.offset).copied();
            let base = groups.last().map_or(0, |group| group.operators);
            if needs_operand && !matches!(next, Some(b',' | b')')) {
                let function = match next {
                    Some(sign @ (b'+' | b'-')) => {
                        self.offset += 1;
                        operators.push((
                            7,
                            if sign == b'+' {
                                ptg::PTG_UPLUS
                            } else {
                                ptg::PTG_UMINUS
                            },
                        ));
                        continue;
                    },
                    Some(b'(') => {
                        self.offset += 1;
                        None
                    },
                    _ => match self.parse_primary()? {
                        CompileExpr::Function(function) => Some(function),
                        atom => {
                            Self::emit(&atom, &mut rgce, &mut rgcb, encoding)?;
                            needs_operand = false;
                            continue;
                        },
                    },
                };
                groups.push(Group {
                    function,
                    operators: operators.len(),
                    arguments: ends.len(),
                });
                continue;
            }

            let (precedence, token, width) = match next {
                Some(b'<') if self.input[self.offset..].starts_with("<>") => (1, ptg::PTG_NE, 2),
                Some(b'<') if self.input[self.offset..].starts_with("<=") => (1, ptg::PTG_LE, 2),
                Some(b'>') if self.input[self.offset..].starts_with(">=") => (1, ptg::PTG_GE, 2),
                Some(b'=') => (1, ptg::PTG_EQ, 1),
                Some(b'<') => (1, ptg::PTG_LT, 1),
                Some(b'>') => (1, ptg::PTG_GT, 1),
                Some(b'&') => (2, ptg::PTG_CONCAT, 1),
                Some(b'+') => (3, ptg::PTG_ADD, 1),
                Some(b'-') => (3, ptg::PTG_SUB, 1),
                Some(b'*') => (4, ptg::PTG_MUL, 1),
                Some(b'/') => (4, ptg::PTG_DIV, 1),
                Some(b'^') => (5, ptg::PTG_POWER, 1),
                Some(b'%') => (6, ptg::PTG_PERCENT, 1),
                Some(b',' | b')') => (0, 0, 1),
                None => (0, 0, 0),
                _ => return Err(self.error("expected operator")),
            };
            if needs_operand && operators.len() != base {
                return Err(self.error("missing operand"));
            }
            // Excel operators, including powers, associate left to right.
            while operators.len() > base
                && let Some(&(strength, pending)) = operators.last()
            {
                if strength < precedence {
                    break;
                }
                rgce.push(pending);
                operators.pop();
            }
            self.offset += width;
            if precedence != 0 {
                operators.push((precedence, token));
                needs_operand = token != ptg::PTG_PERCENT;
                continue;
            }
            let Some(group) = groups.last() else {
                if next.is_some() || needs_operand {
                    return Err(self.error("unexpected delimiter"));
                }
                break;
            };
            if let Some(function) = group.function {
                let comma = next == Some(b',');
                if !needs_operand || comma || ends.len() != group.arguments {
                    if needs_operand {
                        rgce.push(ptg::PTG_MISSING_ARG);
                    }
                    ends.push(rgce.len());
                }
                if comma {
                    needs_operand = true;
                    continue;
                }
                Self::emit_call(function, &ends[group.arguments..], &mut rgce)?;
                ends.truncate(group.arguments);
            } else if !needs_operand {
                rgce.push(ptg::PTG_PAREN);
            } else {
                return Err(self.error("empty parentheses"));
            }
            if next != Some(b')') {
                return Err(self.error("expected ')'"));
            }
            groups.pop();
            needs_operand = false;
        }
        Ok(ParsedFormula { rgce, rgcb })
    }
}
