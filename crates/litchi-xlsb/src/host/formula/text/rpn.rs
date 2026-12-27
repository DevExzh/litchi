//! One pass from infix text to BIFF12 postfix tokens. Parentheses and
//! calls delimit slices of the operator and argument stacks.

use super::super::{Error, MAX_CELL_FORMULA_BYTES, ParsedFormula, Result, ptg_types as ptg};
use super::ast::CompileExpr;
use super::builtin::BuiltinFunction;
use super::classes::{self, Step};
use super::compiler::Compiler;
use super::model::FormulaEncoding;
use litchi_sheet::formula::classes::Slot;

pub(super) struct ArgumentEnd {
    pub byte: usize,
    pub step: usize,
}

struct Group {
    function: Option<BuiltinFunction>,
    operators: usize,
    arguments: usize,
    signed_operand: bool,
}

impl Compiler<'_> {
    // None signals that the encoding would exceed the BIFF12 byte budget.
    pub(super) fn compile_rpn(
        &mut self,
        encoding: FormulaEncoding,
        compact: bool,
        root: Slot,
    ) -> Result<Option<ParsedFormula>> {
        let mut rgce = Vec::new();
        let mut rgcb = Vec::new();
        let mut operators = Vec::<(u8, u8)>::new();
        let mut groups = Vec::<Group>::new();
        let mut ends = Vec::new();
        let mut steps = Vec::new();
        let mut needs_operand = true;
        let mut reference = None;
        let mut compound_reference = false;
        loop {
            // Bound open groups even when some delimiters need no token.
            if rgce.len() + operators.len() > MAX_CELL_FORMULA_BYTES
                || groups.len() > MAX_CELL_FORMULA_BYTES
            {
                return Ok(None);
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
                    _ => {
                        let atom = self.parse_primary()?;
                        if let CompileExpr::Function(function) = atom {
                            Some(function)
                        } else {
                            compound_reference = false;
                            reference = matches!(
                                atom,
                                CompileExpr::Ref(_)
                                    | CompileExpr::Area(..)
                                    | CompileExpr::Ref3d(..)
                                    | CompileExpr::Area3d(..)
                                    | CompileExpr::Name(_)
                            )
                            .then_some(rgce.len());
                            let start = rgce.len();
                            Self::emit(&atom, &mut rgce, &mut rgcb, encoding)?;
                            steps.push(Step::atom(rgce.len() - start));
                            needs_operand = false;
                            continue;
                        }
                    },
                };
                groups.push(Group {
                    function,
                    operators: operators.len(),
                    arguments: ends.len(),
                    signed_operand: compact
                        && operators.len() > base
                        && matches!(
                            operators.last(),
                            Some((_, ptg::PTG_UPLUS | ptg::PTG_UMINUS))
                        ),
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
                // Only a comma at the call's own level separates arguments.
                Some(b',')
                    if !needs_operand && groups.last().is_none_or(|g| g.function.is_none()) =>
                {
                    (8, ptg::PTG_UNION, 1)
                },
                Some(b',' | b')') => (0, 0, 1),
                Some(_)
                    if reference.is_some()
                        && self.input[..self.offset].ends_with(char::is_whitespace) =>
                {
                    (9, ptg::PTG_ISECT, 0)
                },
                None => (0, 0, 0),
                _ => return Err(self.error("expected operator")),
            };
            if needs_operand && operators.len() != base {
                return Err(self.error("missing operand"));
            }
            let wraps_operation = compact
                && operators
                    .get(base)
                    .is_some_and(|&(_, token)| !matches!(token, ptg::PTG_UPLUS | ptg::PTG_UMINUS));
            // Excel operators, including powers, associate left to right.
            while operators.len() > base
                && let Some(&(strength, pending)) = operators.last()
            {
                if strength < precedence {
                    break;
                }
                compound_reference = matches!(pending, ptg::PTG_UNION | ptg::PTG_ISECT);
                if compound_reference {
                    require_reference(&mut rgce, reference)?;
                } else {
                    reference = None;
                }
                rgce.push(pending);
                steps.push(Step::atom(1));
                operators.pop();
            }
            self.offset += width;
            if precedence != 0 {
                if matches!(token, ptg::PTG_UNION | ptg::PTG_ISECT) {
                    require_reference(&mut rgce, reference)?;
                }
                if token == ptg::PTG_PERCENT {
                    reference = None;
                }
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
                        steps.push(Step::atom(1));
                    }
                    ends.push(ArgumentEnd {
                        byte: rgce.len(),
                        step: steps.len() - 1,
                    });
                }
                if comma {
                    needs_operand = true;
                    continue;
                }
                let arguments = &ends[group.arguments..];
                Self::emit_call(function, arguments, &mut rgce, &mut steps)?;
                steps.push(Step {
                    size: if function.min_args == function.max_args {
                        3
                    } else {
                        4
                    },
                    arguments: arguments.len(),
                });
                reference = None;
                compound_reference = false;
                ends.truncate(group.arguments);
            } else if needs_operand {
                return Err(self.error("empty parentheses"));
            } else if !wraps_operation && !group.signed_operand {
                rgce.push(ptg::PTG_PAREN);
                steps.push(Step::atom(1));
            }
            if next != Some(b')') {
                return Err(self.error("expected ')'"));
            }
            groups.pop();
            needs_operand = false;
        }
        let volatile = classes::assign(&mut rgce, &steps, root)?;
        // Reference operators need a memory token in their owner's class.
        if compound_reference {
            if rgce.len() + 3 > MAX_CELL_FORMULA_BYTES {
                return Ok(None);
            }
            crate::formula::wrap_reference(
                &mut rgce,
                root.reference_class() == litchi_sheet::formula::functions::Class::Value,
            )?;
        }
        // Excel accepts and preserves unmarked volatile calls at the byte limit.
        if volatile && rgce.len() + 4 <= MAX_CELL_FORMULA_BYTES {
            rgce.splice(..0, [ptg::PTG_ATTR, 1, 0, 0]);
        }
        Ok(Some(ParsedFormula { rgce, rgcb }))
    }
}

// PtgUnion and PtgIsect take reference-class operands. Converting the class
// keeps the token id and all row, column and sheet bits intact.
fn require_reference(tokens: &mut [u8], position: Option<usize>) -> Result<()> {
    let index = position.ok_or(Error::InvalidFormula("expected a reference operand"))?;
    tokens[index] = (tokens[index] & 0x1f) | 0x20;
    Ok(())
}

#[test]
fn reference_classes_and_precedence() {
    let root = Compiler::compile("A1,B1").unwrap();
    assert_eq!(&root.rgce[..3], &[0x49, 15, 0]);
    let formula = Compiler::compile("SUM((A1,B1 C1),D1)").unwrap();
    let bytes = formula.rgce;
    assert_eq!([bytes[0], bytes[7], bytes[14]], [ptg::PTG_REF; 3]);
    assert_eq!(
        &bytes[21..25],
        &[ptg::PTG_ISECT, ptg::PTG_UNION, ptg::PTG_PAREN, ptg::PTG_REF]
    );
    assert_eq!(&bytes[31..], &[0x42, 2, 4, 0]);
    for invalid in ["1 2", "(1,A1)", "A1,2", "A1,,B1", "SUM(A1+,B1)", "A1%,B1"] {
        assert!(Compiler::compile(invalid).is_err(), "{invalid}");
    }
}
