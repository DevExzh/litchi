#![allow(
    clippy::cast_possible_truncation,
    clippy::cast_sign_loss,
    clippy::map_err_ignore,
    reason = "legacy module confines validated BIFF12 field narrowing or exact signed-bit reinterpretation, normalization into the module's stable typed public error to this codec boundary"
)]

//! XLSB formula-text token codec.

use super::super::{ArrayValue, Error, Result, ptg_types};
use super::ast::CompileExpr;
use super::builtin::BuiltinFunction;
use super::compiler::Compiler;
use super::model::FormulaEncoding;
use super::references::{
    emit_reference, emit_shared_reference, encode_shared_reference, reference_column_bits,
};
use super::validation::validate_xnum;

impl<'a> Compiler<'a> {
    pub(super) fn emit(
        expression: &CompileExpr,
        output: &mut Vec<u8>,
        extra: &mut Vec<u8>,
        encoding: FormulaEncoding,
    ) -> Result<()> {
        match expression {
            CompileExpr::Number(value) => {
                validate_xnum(*value, "compiled number")?;
                if value.fract() == 0.0 && *value >= 0.0 && *value <= f64::from(u16::MAX) {
                    output.push(ptg_types::PTG_INT);
                    output.extend_from_slice(&(*value as u16).to_le_bytes());
                } else {
                    output.push(ptg_types::PTG_NUM);
                    output.extend_from_slice(&value.to_le_bytes());
                }
            },
            CompileExpr::String(value) => {
                let utf16: Vec<u16> = value.encode_utf16().collect();
                output.push(ptg_types::PTG_STR);
                output.extend_from_slice(&(utf16.len() as u16).to_le_bytes());
                for unit in utf16 {
                    output.extend_from_slice(&unit.to_le_bytes());
                }
            },
            CompileExpr::Bool(value) => {
                output.push(ptg_types::PTG_BOOL);
                output.push(u8::from(*value));
            },
            CompileExpr::Error(error) => {
                output.push(ptg_types::PTG_ERR);
                output.push(*error);
            },
            CompileExpr::Array { rows, cols, values } => {
                if matches!(encoding, FormulaEncoding::Offset { shared: true, .. }) {
                    return Err(Error::InvalidFormula(
                        "shared formulas cannot contain PtgArray",
                    ));
                }
                output.push(0x40); // PtgArray, VALUE class
                output.extend_from_slice(&[0; 14]);
                extra.extend_from_slice(&rows.to_le_bytes());
                extra.extend_from_slice(&cols.to_le_bytes());
                for value in values {
                    match value {
                        ArrayValue::Number(value) => {
                            extra.push(0x00);
                            extra.extend_from_slice(&value.to_le_bytes());
                        },
                        ArrayValue::String(value) => {
                            let utf16: Vec<u16> = value.encode_utf16().collect();
                            extra.push(0x01);
                            extra.extend_from_slice(&(utf16.len() as u16).to_le_bytes());
                            for unit in utf16 {
                                extra.extend_from_slice(&unit.to_le_bytes());
                            }
                        },
                        ArrayValue::Bool(value) => {
                            extra.extend_from_slice(&[0x02, u8::from(*value)]);
                        },
                        ArrayValue::Error(error) => {
                            extra.extend_from_slice(&[0x04, *error, 0, 0, 0]);
                        },
                    }
                }
            },
            CompileExpr::Ref(reference) => match encoding {
                FormulaEncoding::Cell => emit_reference(output, 0x44, *reference),
                FormulaEncoding::Offset {
                    base_row, base_col, ..
                } => emit_shared_reference(output, 0x4C, *reference, base_row, base_col)?,
            },
            CompileExpr::Area(first, last) => {
                match encoding {
                    FormulaEncoding::Cell => {
                        use crate::formula::order_axis;
                        let (mut first, mut last) = (*first, *last);
                        order_axis(
                            &mut first.row,
                            &mut last.row,
                            &mut first.row_relative,
                            &mut last.row_relative,
                        );
                        order_axis(
                            &mut first.col,
                            &mut last.col,
                            &mut first.col_relative,
                            &mut last.col_relative,
                        );
                        output.push(0x25); // PtgArea, REFERENCE class
                        output.extend_from_slice(&first.row.to_le_bytes());
                        output.extend_from_slice(&last.row.to_le_bytes());
                        output.extend_from_slice(&reference_column_bits(first).to_le_bytes());
                        output.extend_from_slice(&reference_column_bits(last).to_le_bytes());
                    },
                    FormulaEncoding::Offset {
                        base_row, base_col, ..
                    } => {
                        output.push(0x2D); // PtgAreaN, REFERENCE class
                        let (first_row, first_col) =
                            encode_shared_reference(*first, base_row, base_col)?;
                        let (last_row, last_col) =
                            encode_shared_reference(*last, base_row, base_col)?;
                        output.extend_from_slice(&first_row.to_le_bytes());
                        output.extend_from_slice(&last_row.to_le_bytes());
                        output.extend_from_slice(&first_col.to_le_bytes());
                        output.extend_from_slice(&last_col.to_le_bytes());
                    },
                }
            },
            CompileExpr::Ref3d(sheet_index, reference) => {
                output.push(0x5A); // PtgRef3d, VALUE class
                output.extend_from_slice(&sheet_index.to_le_bytes());
                output.extend_from_slice(&reference.row.to_le_bytes());
                output.extend_from_slice(&reference_column_bits(*reference).to_le_bytes());
            },
            CompileExpr::Area3d(sheet_index, first, last) => {
                output.push(0x5B); // PtgArea3d, VALUE class
                output.extend_from_slice(&sheet_index.to_le_bytes());
                output.extend_from_slice(&first.row.to_le_bytes());
                output.extend_from_slice(&last.row.to_le_bytes());
                output.extend_from_slice(&reference_column_bits(*first).to_le_bytes());
                output.extend_from_slice(&reference_column_bits(*last).to_le_bytes());
            },
            CompileExpr::Name(index) => {
                output.push(0x43); // PtgName, VALUE class
                output.extend_from_slice(&index.to_le_bytes());
            },
            CompileExpr::TableReference(reference) => {
                // The text compiler has no opened owner; it emits under the
                // documented default authoring profile.
                let (token, payload) = reference.to_extended_binary(crate::raw::Limits::DEFAULT)?;
                output.extend_from_slice(&token);
                extra.extend_from_slice(&payload);
            },
            CompileExpr::Function(_) => return Err(Error::InvalidFormula("expected operand")),
        }
        Ok(())
    }

    // Argument ends are offsets into the emitted stream. Only the branching
    // functions need attributes inserted between their argument tokens.
    pub(super) fn emit_call(
        function: BuiltinFunction,
        ends: &[super::rpn::ArgumentEnd],
        output: &mut Vec<u8>,
        steps: &mut [super::classes::Step],
    ) -> Result<()> {
        let count = u8::try_from(ends.len())
            .map_err(|_| Error::InvalidFormula("has more than 255 arguments"))?;
        if !function.accepts_arg_count(count) {
            return Err(Error::InvalidFormula("does not accept arguments (range)"));
        }
        if matches!(function.index, 1 | 100 | 480) {
            // Attach each inserted attribute to its preceding operand so
            // that the reverse class pass can skip the jump table and GoTos.
            for end in ends {
                steps[end.step].size += 4;
            }
            if function.index == 100 {
                steps[ends[0].step].size += 2 * ends.len();
            }
            let start = ends[0].byte;
            let branches = output.split_off(start);
            let arguments = ends
                .windows(2)
                .map(|pair| &branches[pair[0].byte - start..pair[1].byte - start]);
            if function.index == 100 {
                return Self::emit_choose(arguments, output, count);
            }
            let selector = if function.index == 1 { 0x02 } else { 0x80 };
            let attr = append_attribute(output, selector, 0);
            let mut first = 0;
            let mut last = 0;
            for (i, argument) in arguments.enumerate() {
                output.extend_from_slice(argument);
                last = append_attribute(output, 0x08, 0);
                if i == 0 {
                    first = last;
                }
            }
            if function.index == 1 {
                output.extend_from_slice(&[0x42, count, 0x01, 0x00]);
            } else {
                output.extend_from_slice(&[0x41, 0xE0, 0x01]);
            }
            // Excel jumps to the GoTo for IFERROR and past it for IF.
            let target = if function.index == 480 {
                first - 4
            } else {
                first
            };
            patch_attribute_offset(output, attr, target - attr)?;
            patch_skip_to_end(output, first)?;
            if first != last {
                patch_skip_to_end(output, last)?;
            }
        } else {
            if function.min_args == function.max_args {
                output.push(0x41); // PtgFunc, VALUE class
            } else {
                output.extend_from_slice(&[0x42, count]); // PtgFuncVar, VALUE class
            }
            output.extend_from_slice(&function.index.to_le_bytes());
        }
        Ok(())
    }

    fn emit_choose<'b>(
        arguments: impl Iterator<Item = &'b [u8]>,
        output: &mut Vec<u8>,
        count: u8,
    ) -> Result<()> {
        let choice_count = usize::from(count) - 1;
        let attr_choose = output.len();
        output.extend_from_slice(&[ptg_types::PTG_ATTR, 0x04]);
        output.extend_from_slice(&(choice_count as u16).to_le_bytes());
        output.resize(output.len() + (choice_count + 1) * 2, 0);
        let attr_size = output.len() - attr_choose;
        patch_u16(
            output,
            attr_choose + 4,
            attr_size - 4,
            "PtgAttrChoose first offset",
        )?;

        let mut gotos = Vec::with_capacity(choice_count);
        for (index, argument) in arguments.enumerate() {
            output.extend_from_slice(argument);
            gotos.push(append_attribute(output, 0x08, 0));
            let cumulative = output.len() - (attr_choose + 4);
            patch_u16(
                output,
                attr_choose + 6 + index * 2,
                cumulative,
                "PtgAttrChoose branch offset",
            )?;
        }
        output.extend_from_slice(&[0x42, count, 0x64, 0x00]);
        for goto in gotos {
            patch_skip_to_end(output, goto)?;
        }
        Ok(())
    }
}

fn append_attribute(output: &mut Vec<u8>, selector: u8, offset: u16) -> usize {
    let position = output.len();
    output.extend_from_slice(&[ptg_types::PTG_ATTR, selector]);
    output.extend_from_slice(&offset.to_le_bytes());
    position
}

fn patch_attribute_offset(output: &mut [u8], position: usize, offset: usize) -> Result<()> {
    patch_u16(output, position + 2, offset, "PtgAttr offset")
}

fn patch_skip_to_end(output: &mut [u8], position: usize) -> Result<()> {
    let remaining = output
        .len()
        .checked_sub(position + 4)
        .ok_or(Error::InvalidFormula(
            "PtgAttrGoTo position exceeds formula",
        ))?;
    let offset = remaining
        .checked_sub(1)
        .ok_or(Error::InvalidFormula("PtgAttrGoTo has no following token"))?;
    patch_attribute_offset(output, position, offset)
}

fn patch_u16(output: &mut [u8], position: usize, value: usize, _context: &str) -> Result<()> {
    let value = u16::try_from(value).map_err(|_| Error::InvalidFormula("exceeds 65,535 bytes"))?;
    let target = output
        .get_mut(position..position + 2)
        .ok_or(Error::InvalidFormula("position is outside formula"))?;
    target.copy_from_slice(&value.to_le_bytes());
    Ok(())
}
