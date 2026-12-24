//! BIFF8 formula tokens (`Ptg`, [MS-XLS] 2.5.198) as a typed expression
//! tree: [`crate::formula_expr::decode`] turns a token stream into a
//! [`litchi_sheet::formula::Expr`], and [`crate::formula_expr::encode`] turns an expression back
//! into tokens with the operand classes Excel expects, `tAttrIf`/`tAttrGoto`
//! jumps for `IF` and `CHOOSE`, and `tAttrVolatile` for volatile functions.
//!
//! The workbook tables a formula refers through (EXTERNSHEET entries,
//! NAME records, add-in and future-function names) are supplied by the
//! caller through [`crate::formula_expr::DecodeContext`] and
//! [`crate::formula_expr::EncodeContext`], so the codec works
//! for cell, shared, array, defined-name, validation and conditional-format
//! formulas alike.

use litchi_sheet::formula::functions::{self, Biff8Function, Class};
use litchi_sheet::formula::{
    BinaryOp, CellRef, Constant, ErrorValue, Expr, Function, NameRef, Reference, SheetScope,
    Target, UnaryOp,
};

/// A BIFF8 ceiling an expression exceeded.
#[derive(Debug, Clone, Copy, PartialEq, Eq, Hash)]
pub enum FormulaLimit {
    /// A referenced row is beyond row 65,536.
    Rows,
    /// A referenced column is beyond column IV (256).
    Columns,
    /// A function call has more than 30 arguments, or fewer or more than
    /// the function accepts.
    FunctionArguments,
    /// Function calls nest deeper than seven levels.
    Nesting,
    /// The formula text is longer than 1,024 characters.
    TextLength,
    /// The token stream is longer than Excel accepts.
    TokenBytes,
    /// A string constant is longer than 255 characters.
    StringLength,
}

impl std::fmt::Display for FormulaLimit {
    fn fmt(&self, f: &mut std::fmt::Formatter<'_>) -> std::fmt::Result {
        f.write_str(match self {
            Self::Rows => "row",
            Self::Columns => "column",
            Self::FunctionArguments => "function argument count",
            Self::Nesting => "function nesting depth",
            Self::TextLength => "formula text length",
            Self::TokenBytes => "formula token length",
            Self::StringLength => "string constant length",
        })
    }
}

/// The last BIFF8 row.
pub const MAX_ROW: u32 = 65_535;
/// The last BIFF8 column.
pub const MAX_COLUMN: u32 = 255;
/// The most arguments a BIFF8 function call takes.
pub const MAX_ARGUMENTS: usize = 30;
/// The deepest function nesting Excel 97-2003 accepts.
pub const MAX_NESTING: usize = 7;
/// The most characters of formula text Excel 97-2003 accepts.
pub const MAX_FORMULA_CHARS: usize = 1024;
/// The most bytes of tokens one formula may use.
pub const MAX_TOKEN_BYTES: usize = 1800;
/// The most characters of a string constant.
pub const MAX_STRING: usize = 255;

/// How a name operand resolves during decoding.
#[derive(Debug, Clone, PartialEq, Eq)]
pub enum NameTarget {
    /// A defined name of this workbook; `qualified` when written with the
    /// sheet of its scope.
    Defined(NameRef),
    /// A function name: add-in or future function.
    Function(String),
}

/// What the decoder needs from the workbook.
pub trait DecodeContext {
    /// The sheet scope of EXTERNSHEET entry `ixti`.
    fn scope(&self, ixti: u16) -> Option<SheetScope>;
    /// The defined name of one-based NAME index `index`.
    fn name(&self, index: u16) -> Option<NameTarget>;
    /// The name `index` (one-based) of the book behind `ixti`.
    fn extern_name(&self, ixti: u16, index: u16) -> Option<NameTarget>;
}

/// Why a token stream could not be decoded.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub enum DecodeError {
    /// The stream is a `PtgExp` pointing at a shared or array formula
    /// anchored at `(row, column)`.
    Exp(u16, u16),
    /// A data table (`PtgTbl`).
    Table,
    /// A malformed or unsupported token stream.
    Invalid,
}

/// Decodes `rgce` (with `extra`, the trailing array data) of a formula on
/// cell `origin` (used by relative `PtgRefN`/`PtgAreaN` tokens).
pub fn decode(
    rgce: &[u8],
    extra: &[u8],
    origin: (u32, u32),
    context: &dyn DecodeContext,
) -> Result<Expr, DecodeError> {
    decode_with_origin(rgce, extra, origin, context, false)
}

/// Decode a conditional-format or validation operand relative to the top-left
/// of its first range. In these records Excel producers can store offsets in
/// ordinary reference tokens as well as in PtgRefN and PtgAreaN.
pub fn decode_rule(
    rgce: &[u8],
    origin: (u32, u32),
    context: &dyn DecodeContext,
) -> Result<Expr, DecodeError> {
    decode_with_origin(rgce, &[], origin, context, true)
}

/// Decode a BIFF worksheet rule at its source range, then place its relative
/// references at an output range in the wider SpreadsheetML grid. Resolving
/// the BIFF coordinates first preserves references that wrap at column IV.
pub fn decode_rebased_rule(
    rgce: &[u8],
    source: (u32, u32),
    target: (u32, u32),
    context: &dyn DecodeContext,
) -> Result<Expr, DecodeError> {
    let mut expr = decode_rule(rgce, source, context)?;
    if source != target {
        rebase_rule(&mut expr, source, target, false)?;
    }
    Ok(expr)
}

/// Decode an individual area of a disjoint rule. A BIFF displacement can
/// cross row 65536 or column IV at just one area. Preserve its signed offset
/// across the upper edge and the source anchor's resolved lower-edge wrap.
pub fn decode_rule_area(
    tokens: &[u8],
    source: (u32, u32),
    target: (u32, u32),
    context: &dyn DecodeContext,
) -> Result<Expr, DecodeError> {
    let mut expr = decode_rule(tokens, source, context)?;
    rebase_rule(&mut expr, source, target, true)?;
    Ok(expr)
}

fn relative_axes(expr: &mut Expr, mut visit: impl FnMut(&mut u32, usize)) {
    expr.walk_mut(&mut |node| {
        if let Expr::Reference(reference) = node {
            let (cells, rows, columns) = match &mut reference.target {
                Target::Cell(a) => ([Some(a), None], true, true),
                Target::Area(a, b) => ([Some(a), Some(b)], true, true),
                Target::Rows(a, b) => ([Some(a), Some(b)], true, false),
                Target::Columns(a, b) => ([Some(a), Some(b)], false, true),
                Target::Error => return,
            };
            for cell in cells.into_iter().flatten() {
                if rows && !cell.row_absolute {
                    visit(&mut cell.row, 0);
                }
                if columns && !cell.column_absolute {
                    visit(&mut cell.column, 1);
                }
            }
        }
    });
}

fn rebase_rule(
    expr: &mut Expr,
    source: (u32, u32),
    target: (u32, u32),
    split: bool,
) -> Result<(), DecodeError> {
    let mut valid = true;
    relative_axes(expr, |value, axis| {
        let size = i64::from([MAX_ROW + 1, MAX_COLUMN + 1][axis]);
        let mut delta = i64::from(*value) - i64::from([source.0, source.1][axis]);
        if split && delta < -size / 2 {
            delta += size;
        }
        let mut shifted = i64::from([target.0, target.1][axis]) + delta;
        if split && shifted < 0 {
            shifted = shifted.rem_euclid(size);
        }
        let maximum = [
            litchi_sheet::formula::MAX_ROW,
            litchi_sheet::formula::MAX_COLUMN,
        ][axis];
        if let Ok(new) = u32::try_from(shifted)
            && new <= maximum
        {
            *value = new;
        } else {
            valid = false;
        }
    });
    valid.then_some(()).ok_or(DecodeError::Invalid)
}

/// Whether disjoint ranges need individual formula origins. The first origin
/// is the anchor encoded by the source. Comparing the bounding origins keeps
/// the check linear in the number of ranges and formula tokens.
pub fn rule_needs_separate_origins(
    operands: &[&[u8]],
    origins: &[(u32, u32)],
    context: &dyn DecodeContext,
) -> bool {
    if origins.len() < 2 {
        return false;
    }
    let source = origins[0];
    let mut lo = [source.0, source.1];
    let mut hi = lo;
    for &(r, c) in origins {
        lo = [lo[0].min(r), lo[1].min(c)];
        hi = [hi[0].max(r), hi[1].max(c)];
    }
    operands.iter().any(|tokens| {
        let Ok(mut expr) = decode_rule(tokens, source, context) else {
            return false;
        };
        let mut split = false;
        relative_axes(&mut expr, |value, axis| {
            let size = i64::from([MAX_ROW + 1, MAX_COLUMN + 1][axis]);
            let delta = i64::from(*value) - i64::from([source.0, source.1][axis]);
            let offset = if delta < -size / 2 {
                delta + size
            } else {
                delta
            };
            let low = i64::from(lo[axis]) + offset;
            let high = i64::from(hi[axis]) + offset;
            split |= low < 0 || (offset <= size / 2 && low < size && high >= size);
        });
        split
    })
}

fn decode_with_origin(
    rgce: &[u8],
    extra: &[u8],
    origin: (u32, u32),
    context: &dyn DecodeContext,
    rule_offsets: bool,
) -> Result<Expr, DecodeError> {
    if rgce.len() == 5 && rgce[0] == 0x01 {
        return Err(DecodeError::Exp(
            u16::from_le_bytes([rgce[1], rgce[2]]),
            u16::from_le_bytes([rgce[3], rgce[4]]),
        ));
    }
    if rgce.first() == Some(&0x02) {
        return Err(DecodeError::Table);
    }
    let mut decoder = Decoder {
        data: rgce,
        position: 0,
        extra,
        extra_position: 0,
        stack: Vec::new(),
        origin,
        context: Some(context),
        rule_offsets,
    };
    decoder.run()
}

pub(crate) mod legacy;

/// Decode the scalar grammar of a PivotParsedFormula ([MS-XLS] 2.5.198.24).
/// PtgSxName addresses the following SxName records, not workbook NAMEs.
pub(crate) fn decode_pivot(tokens: &[u8], names: &[Option<&str>]) -> Result<Expr, DecodeError> {
    let mut decoder = Decoder {
        data: tokens,
        position: 0,
        extra: &[],
        extra_position: 0,
        stack: Vec::new(),
        origin: (0, 0),
        context: None,
        rule_offsets: false,
    };
    let mut depths = Vec::new();
    while decoder.position < tokens.len() {
        let op = decoder.byte()?;
        match op {
            0x18 if decoder.byte()? == 0x1d => {
                let index = decoder.u32()? as usize;
                let name = names
                    .get(index)
                    .copied()
                    .flatten()
                    .ok_or(DecodeError::Invalid)?;
                decoder.push(Expr::Name(NameRef {
                    scope: SheetScope::Local,
                    name: name.into(),
                }))?;
            },
            0x03..=0x0e | 0x12..=0x17 | 0x1c..=0x1f => decoder.base(op)?,
            0x19 => {
                let flags = *tokens.get(decoder.position).ok_or(DecodeError::Invalid)?;
                if !matches!(flags, 0x02 | 0x04 | 0x08 | 0x10 | 0x40) {
                    return Err(DecodeError::Invalid);
                }
                decoder.attribute()?;
                if flags != 0x10 {
                    continue;
                }
            },
            0x21 | 0x41 | 0x61 | 0x22 | 0x42 | 0x62 => {
                let variable = op & 0x1f == 2;
                let pos = decoder.position + usize::from(variable);
                let bytes = tokens.get(pos..pos + 2).ok_or(DecodeError::Invalid)?;
                let func = u16::from_le_bytes([bytes[0], bytes[1]]);
                if (variable && (func & 0x8000 != 0 || matches!(func, 0xff | 0x166)))
                    || (!variable && matches!(func, 0x28..=0x2d | 0x2f | 0xbd | 0xc3 | 0xc4 | 0xc7))
                {
                    return Err(DecodeError::Invalid);
                }
                decoder.classified(op)?;
            },
            _ => return Err(DecodeError::Invalid),
        }
        // Bound the tree before it reaches recursive expression consumers.
        // Every admitted token replaces its consumed operands with one node.
        let kept = decoder
            .stack
            .len()
            .checked_sub(1)
            .ok_or(DecodeError::Invalid)?;
        let depth = 1 + depths.drain(kept..).max().unwrap_or(0);
        if depth > MAX_EXPRESSION_DEPTH {
            return Err(DecodeError::Invalid);
        }
        depths.push(depth);
    }
    if decoder.stack.len() != 1 {
        return Err(DecodeError::Invalid);
    }
    decoder.pop()
}

struct Decoder<'a> {
    data: &'a [u8],
    position: usize,
    extra: &'a [u8],
    extra_position: usize,
    stack: Vec<Expr>,
    origin: (u32, u32),
    context: Option<&'a dyn DecodeContext>,
    rule_offsets: bool,
}

const STACK_LIMIT: usize = 4096;
const MAX_EXPRESSION_DEPTH: usize = 256;

impl Decoder<'_> {
    fn byte(&mut self) -> Result<u8, DecodeError> {
        let value = *self.data.get(self.position).ok_or(DecodeError::Invalid)?;
        self.position += 1;
        Ok(value)
    }

    fn u16(&mut self) -> Result<u16, DecodeError> {
        Ok(u16::from_le_bytes([self.byte()?, self.byte()?]))
    }

    fn u32(&mut self) -> Result<u32, DecodeError> {
        Ok(u32::from(self.u16()?) | (u32::from(self.u16()?) << 16))
    }

    fn skip(&mut self, count: usize) -> Result<(), DecodeError> {
        if self.position + count > self.data.len() {
            return Err(DecodeError::Invalid);
        }
        self.position += count;
        Ok(())
    }

    fn extra_byte(&mut self) -> Result<u8, DecodeError> {
        let value = *self
            .extra
            .get(self.extra_position)
            .ok_or(DecodeError::Invalid)?;
        self.extra_position += 1;
        Ok(value)
    }

    fn extra_u16(&mut self) -> Result<u16, DecodeError> {
        Ok(u16::from_le_bytes([self.extra_byte()?, self.extra_byte()?]))
    }

    fn extra_bytes(&mut self, count: usize) -> Result<&[u8], DecodeError> {
        let bytes = self
            .extra
            .get(self.extra_position..self.extra_position + count)
            .ok_or(DecodeError::Invalid)?;
        self.extra_position += count;
        Ok(bytes)
    }

    fn push(&mut self, expr: Expr) -> Result<(), DecodeError> {
        if self.stack.len() >= STACK_LIMIT {
            return Err(DecodeError::Invalid);
        }
        self.stack.push(expr);
        Ok(())
    }

    fn pop(&mut self) -> Result<Expr, DecodeError> {
        self.stack.pop().ok_or(DecodeError::Invalid)
    }

    fn run(&mut self) -> Result<Expr, DecodeError> {
        while self.position < self.data.len() {
            let opcode = self.byte()?;
            if opcode < 0x20 {
                self.base(opcode)?;
            } else {
                self.classified(opcode)?;
            }
        }
        let result = self.pop()?;
        if !self.stack.is_empty() {
            return Err(DecodeError::Invalid);
        }
        Ok(result)
    }

    fn binary(&mut self, operator: BinaryOp) -> Result<(), DecodeError> {
        let right = self.pop()?;
        let left = self.pop()?;
        self.push(Expr::Binary(operator, Box::new(left), Box::new(right)))
    }

    fn base(&mut self, opcode: u8) -> Result<(), DecodeError> {
        let operator = match opcode {
            0x03 => Some(BinaryOp::Add),
            0x04 => Some(BinaryOp::Sub),
            0x05 => Some(BinaryOp::Mul),
            0x06 => Some(BinaryOp::Div),
            0x07 => Some(BinaryOp::Power),
            0x08 => Some(BinaryOp::Concat),
            0x09 => Some(BinaryOp::Lt),
            0x0A => Some(BinaryOp::Le),
            0x0B => Some(BinaryOp::Eq),
            0x0C => Some(BinaryOp::Ge),
            0x0D => Some(BinaryOp::Gt),
            0x0E => Some(BinaryOp::Ne),
            0x0F => Some(BinaryOp::Intersect),
            0x10 => Some(BinaryOp::Union),
            0x11 => Some(BinaryOp::Range),
            _ => None,
        };
        if let Some(operator) = operator {
            return self.binary(operator);
        }
        match opcode {
            0x12 | 0x13 => {
                let operand = self.pop()?;
                let operator = if opcode == 0x12 {
                    UnaryOp::Plus
                } else {
                    UnaryOp::Minus
                };
                self.push(Expr::Unary(operator, Box::new(operand)))
            },
            0x14 => {
                let operand = self.pop()?;
                self.push(Expr::Percent(Box::new(operand)))
            },
            0x15 => {
                let operand = self.pop()?;
                self.push(Expr::Paren(Box::new(operand)))
            },
            0x16 => self.push(Expr::Missing),
            0x17 => {
                let count = usize::from(self.byte()?);
                let wide = self.byte()? & 1 != 0;
                let text = self.chars(count, wide)?;
                self.push(Expr::Text(text))
            },
            0x19 => self.attribute(),
            0x1C => {
                let error = ErrorValue::from_code(self.byte()?).ok_or(DecodeError::Invalid)?;
                self.push(Expr::Error(error))
            },
            0x1D => {
                let value = self.byte()? != 0;
                self.push(Expr::Bool(value))
            },
            0x1E => {
                let value = self.u16()?;
                self.push(Expr::Number(f64::from(value)))
            },
            0x1F => {
                let bytes: [u8; 8] = self
                    .data
                    .get(self.position..self.position + 8)
                    .and_then(|bytes| bytes.try_into().ok())
                    .ok_or(DecodeError::Invalid)?;
                self.position += 8;
                let value = f64::from_le_bytes(bytes);
                if !value.is_finite() {
                    return Err(DecodeError::Invalid);
                }
                self.push(Expr::Number(value))
            },
            0x01 | 0x02 => Err(DecodeError::Invalid),
            _ => Err(DecodeError::Invalid),
        }
    }

    fn chars(&mut self, count: usize, wide: bool) -> Result<String, DecodeError> {
        if wide {
            let bytes = self
                .data
                .get(self.position..self.position + count * 2)
                .ok_or(DecodeError::Invalid)?;
            self.position += count * 2;
            let units: Vec<u16> = bytes
                .chunks_exact(2)
                .map(|pair| u16::from_le_bytes([pair[0], pair[1]]))
                .collect();
            Ok(String::from_utf16_lossy(&units))
        } else {
            let bytes = self
                .data
                .get(self.position..self.position + count)
                .ok_or(DecodeError::Invalid)?;
            self.position += count;
            Ok(bytes.iter().map(|byte| char::from(*byte)).collect())
        }
    }

    fn attribute(&mut self) -> Result<(), DecodeError> {
        let options = self.byte()?;
        let data = usize::from(self.u16()?);
        if options & 0x04 != 0 {
            // tAttrChoose: a jump table of data + 1 offsets.
            self.skip((data + 1) * 2)?;
        }
        if options & 0x10 != 0 {
            let operand = self.pop()?;
            return self.push(Expr::Call(Function::Named("SUM".to_owned()), vec![operand]));
        }
        Ok(())
    }

    fn reference_field(&self, row: u16, column: u16, relative_origin: bool) -> CellRef {
        let row_relative = column & 0x8000 != 0;
        let column_relative = column & 0x4000 != 0;
        let raw_column = column & 0x00FF;
        let (row, column) = if relative_origin || self.rule_offsets {
            let row = if row_relative {
                (self.origin.0 as i64 + i64::from(i16::from_le_bytes(row.to_le_bytes())))
                    .rem_euclid(i64::from(MAX_ROW) + 1)
            } else {
                i64::from(row)
            };
            let column = if column_relative {
                let offset = i8::from_le_bytes([u8::try_from(raw_column).unwrap_or(0)]);
                (self.origin.1 as i64 + i64::from(offset)).rem_euclid(i64::from(MAX_COLUMN) + 1)
            } else {
                i64::from(raw_column)
            };
            (row, column)
        } else {
            (i64::from(row), i64::from(raw_column))
        };
        CellRef::new(
            u32::try_from(row).unwrap_or(0),
            u32::try_from(column).unwrap_or(0),
            !row_relative,
            !column_relative,
        )
    }

    fn cell(&mut self, relative_origin: bool) -> Result<Target, DecodeError> {
        let row = self.u16()?;
        let column = self.u16()?;
        Ok(Target::Cell(self.reference_field(
            row,
            column,
            relative_origin,
        )))
    }

    fn area(&mut self, relative_origin: bool) -> Result<Target, DecodeError> {
        let first_row = self.u16()?;
        let last_row = self.u16()?;
        let first_column = self.u16()?;
        let last_column = self.u16()?;
        let first = self.reference_field(first_row, first_column, relative_origin);
        let last = self.reference_field(last_row, last_column, relative_origin);
        Ok(area_target(first, last))
    }

    fn classified(&mut self, opcode: u8) -> Result<(), DecodeError> {
        let base = (opcode & 0x1F) | 0x20;
        match base {
            0x20 => {
                self.skip(7)?;
                let array = self.array_constant()?;
                self.push(array)
            },
            0x21 => {
                let index = self.u16()?;
                let function = functions::biff8_by_index(index).ok_or(DecodeError::Invalid)?;
                if !function.fixed() {
                    return Err(DecodeError::Invalid);
                }
                self.call(function.name, usize::from(function.min))
            },
            0x22 => {
                let count = usize::from(self.byte()? & 0x7F);
                let index = self.u16()? & 0x7FFF;
                if index == 0xFF {
                    return self.custom_call(count);
                }
                let function = functions::biff8_by_index(index).ok_or(DecodeError::Invalid)?;
                self.call(function.name, count)
            },
            0x23 => {
                let index = self.u32()?;
                let target = u16::try_from(index)
                    .ok()
                    .and_then(|index| self.context?.name(index))
                    .ok_or(DecodeError::Invalid)?;
                self.push_name(target)
            },
            0x24 => {
                let target = self.cell(false)?;
                self.push_reference(SheetScope::Local, target)
            },
            0x25 => {
                let target = self.area(false)?;
                self.push_reference(SheetScope::Local, target)
            },
            0x26 => {
                self.skip(6)?;
                // PtgExtraMem: a count and that many Ref8U rectangles.
                let count = usize::from(self.extra_u16()?);
                self.extra_bytes(count * 8)?;
                Ok(())
            },
            0x27 | 0x28 => self.skip(6),
            0x29 | 0x2E => self.skip(2),
            0x2A => {
                self.skip(4)?;
                self.push_reference(SheetScope::Local, Target::Error)
            },
            0x2B => {
                self.skip(8)?;
                self.push_reference(SheetScope::Local, Target::Error)
            },
            0x2C => {
                let target = self.cell(true)?;
                self.push_reference(SheetScope::Local, target)
            },
            0x2D => {
                let target = self.area(true)?;
                self.push_reference(SheetScope::Local, target)
            },
            0x39 => {
                let ixti = self.u16()?;
                let index = self.u16()?;
                self.skip(2)?;
                let target = self
                    .context
                    .ok_or(DecodeError::Invalid)?
                    .extern_name(ixti, index)
                    .ok_or(DecodeError::Invalid)?;
                self.push_name(target)
            },
            0x3A..=0x3D => {
                let ixti = self.u16()?;
                let scope = self
                    .context
                    .ok_or(DecodeError::Invalid)?
                    .scope(ixti)
                    .ok_or(DecodeError::Invalid)?;
                let target = match base {
                    0x3A => self.cell(false)?,
                    0x3B => self.area(false)?,
                    0x3C => {
                        self.skip(4)?;
                        Target::Error
                    },
                    _ => {
                        self.skip(8)?;
                        Target::Error
                    },
                };
                self.push_reference(scope, target)
            },
            _ => Err(DecodeError::Invalid),
        }
    }

    fn push_reference(&mut self, scope: SheetScope, target: Target) -> Result<(), DecodeError> {
        self.push(Expr::Reference(Reference { scope, target }))
    }

    fn push_name(&mut self, target: NameTarget) -> Result<(), DecodeError> {
        match target {
            NameTarget::Defined(name) => self.push(Expr::Name(name)),
            NameTarget::Function(name) => self.push(Expr::Call(Function::Named(name), Vec::new())),
        }
    }

    fn arguments(&mut self, count: usize) -> Result<Vec<Expr>, DecodeError> {
        if self.stack.len() < count {
            return Err(DecodeError::Invalid);
        }
        Ok(self.stack.split_off(self.stack.len() - count))
    }

    fn call(&mut self, name: &str, count: usize) -> Result<(), DecodeError> {
        let arguments = self.arguments(count)?;
        self.push(Expr::Call(Function::Named(name.to_owned()), arguments))
    }

    /// `PtgFuncVar` with index 0xFF: the first operand names the function.
    fn custom_call(&mut self, count: usize) -> Result<(), DecodeError> {
        if count == 0 {
            return Err(DecodeError::Invalid);
        }
        let mut arguments = self.arguments(count)?;
        let callee = arguments.remove(0);
        let function = match callee {
            Expr::Call(Function::Named(name), held) if held.is_empty() => Function::Named(name),
            Expr::Name(name) => Function::Custom(name),
            _ => return Err(DecodeError::Invalid),
        };
        self.push(Expr::Call(function, arguments))
    }

    fn array_constant(&mut self) -> Result<Expr, DecodeError> {
        let columns = usize::from(self.extra_byte()?) + 1;
        let rows = usize::from(self.extra_u16()?) + 1;
        if columns * rows > 65_536 {
            return Err(DecodeError::Invalid);
        }
        let mut values = Vec::with_capacity(rows);
        for _ in 0..rows {
            let mut row = Vec::with_capacity(columns);
            for _ in 0..columns {
                let kind = self.extra_byte()?;
                let value = match kind {
                    0x00 => {
                        self.extra_bytes(8)?;
                        Constant::Empty
                    },
                    0x01 => {
                        let bytes: [u8; 8] = self
                            .extra_bytes(8)?
                            .try_into()
                            .map_err(|_| DecodeError::Invalid)?;
                        Constant::Number(f64::from_le_bytes(bytes))
                    },
                    0x02 => {
                        let count = usize::from(self.extra_u16()?);
                        let wide = self.extra_byte()? & 1 != 0;
                        let bytes = self.extra_bytes(if wide { count * 2 } else { count })?;
                        let text = if wide {
                            let units: Vec<u16> = bytes
                                .chunks_exact(2)
                                .map(|pair| u16::from_le_bytes([pair[0], pair[1]]))
                                .collect();
                            String::from_utf16_lossy(&units)
                        } else {
                            bytes.iter().map(|byte| char::from(*byte)).collect()
                        };
                        Constant::Text(text)
                    },
                    0x04 => {
                        let bytes = self.extra_bytes(8)?;
                        Constant::Bool(bytes[0] != 0)
                    },
                    0x10 => {
                        let bytes = self.extra_bytes(8)?;
                        Constant::Error(
                            ErrorValue::from_code(bytes[0]).ok_or(DecodeError::Invalid)?,
                        )
                    },
                    _ => return Err(DecodeError::Invalid),
                };
                row.push(value);
            }
            values.push(row);
        }
        Ok(Expr::Array(values))
    }
}

/// An area of two ends, recognizing whole rows and whole columns.
fn area_target(first: CellRef, last: CellRef) -> Target {
    if first.row == 0 && last.row == MAX_ROW && first.row_absolute == last.row_absolute {
        Target::Columns(first, last)
    } else if first.column == 0
        && last.column == MAX_COLUMN
        && first.column_absolute == last.column_absolute
    {
        Target::Rows(first, last)
    } else {
        Target::Area(first, last)
    }
}

impl std::fmt::Display for DecodeError {
    fn fmt(&self, f: &mut std::fmt::Formatter<'_>) -> std::fmt::Result {
        match self {
            Self::Exp(row, column) => write!(
                f,
                "the formula refers to the shared or array formula at row {row}, column {column}"
            ),
            Self::Table => f.write_str("the formula is a data table"),
            Self::Invalid => f.write_str("the formula tokens are malformed or unsupported"),
        }
    }
}

impl std::error::Error for DecodeError {}

/// How a name operand is written.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub enum NameToken {
    /// `PtgName` with a one-based NAME index.
    Name(u16),
    /// `PtgNameX` with an EXTERNSHEET index and a one-based name index.
    NameX(u16, u16),
}

/// What the encoder needs from the workbook being written.
pub trait EncodeContext {
    /// The EXTERNSHEET index of a sheet scope, registering it as needed.
    fn ixti(&mut self, scope: &SheetScope) -> Option<u16>;
    /// The token of a defined-name operand.
    fn name(&mut self, name: &NameRef) -> Option<NameToken>;
    /// The token of a function BIFF8 calls through a name (add-in and
    /// future functions, user-defined functions).
    fn function(&mut self, function: &Function) -> Option<NameToken>;
}

/// Why an expression has no BIFF8 encoding.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub enum EncodeError {
    /// A ceiling of BIFF8 was exceeded.
    Limit {
        /// Which ceiling.
        limit: FormulaLimit,
        /// The value the expression needs.
        value: u64,
        /// The largest value BIFF8 allows.
        maximum: u64,
    },
    /// A function BIFF8 cannot call.
    Function,
    /// A reference, name or structure BIFF8 cannot express.
    Reference,
}

impl std::fmt::Display for EncodeError {
    fn fmt(&self, f: &mut std::fmt::Formatter<'_>) -> std::fmt::Result {
        match self {
            Self::Limit {
                limit,
                value,
                maximum,
            } => write!(f, "the {limit} {value} exceeds the BIFF8 maximum {maximum}"),
            Self::Function => f.write_str("the function cannot be called from BIFF8"),
            Self::Reference => f.write_str("the reference, name or structure has no BIFF8 form"),
        }
    }
}

impl std::error::Error for EncodeError {}

/// The kind of formula being encoded, which sets the class of its root.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub enum Root {
    /// A cell formula.
    Cell,
    /// An array formula.
    Array,
    /// A defined name, conditional-format or validation formula.
    Name,
}

/// The encoded token stream.
#[derive(Debug, Clone, PartialEq, Eq, Default)]
pub struct Encoded {
    /// The `rgce` token bytes.
    pub rgce: Vec<u8>,
    /// The `rgcb` data that follows them (array constants).
    pub extra: Vec<u8>,
}

/// Encodes an expression.
pub fn encode(
    expr: &Expr,
    root: Root,
    context: &mut dyn EncodeContext,
) -> Result<Encoded, EncodeError> {
    encode_with_origin(expr, root, context, None)
}

pub(crate) fn encode_with_origin(
    expr: &Expr,
    root: Root,
    context: &mut dyn EncodeContext,
    rule_origin: Option<(u32, u32)>,
) -> Result<Encoded, EncodeError> {
    let depth = expr.call_depth();
    if depth > MAX_NESTING {
        return Err(EncodeError::Limit {
            limit: FormulaLimit::Nesting,
            value: depth as u64,
            maximum: MAX_NESTING as u64,
        });
    }
    let length = litchi_sheet::formula::text::print(expr).chars().count();
    if length > MAX_FORMULA_CHARS {
        return Err(EncodeError::Limit {
            limit: FormulaLimit::TextLength,
            value: length as u64,
            maximum: MAX_FORMULA_CHARS as u64,
        });
    }
    let mut encoder = Encoder {
        out: Encoded::default(),
        context,
        rule_origin,
    };
    let volatile = is_volatile(expr);
    if volatile {
        encoder
            .out
            .rgce
            .extend_from_slice(&[0x19, 0x01, 0x00, 0x00]);
    }
    let class = match root {
        Root::Cell => Class::Value,
        Root::Array => Class::Array,
        Root::Name => Class::Reference,
    };
    encoder.emit(expr, class, false)?;
    if encoder.out.rgce.len() > MAX_TOKEN_BYTES {
        return Err(EncodeError::Limit {
            limit: FormulaLimit::TokenBytes,
            value: encoder.out.rgce.len() as u64,
            maximum: MAX_TOKEN_BYTES as u64,
        });
    }
    Ok(encoder.out)
}

fn is_volatile(expr: &Expr) -> bool {
    let mut volatile = false;
    expr.walk(&mut |node| {
        if let Expr::Call(Function::Named(name), _) = node
            && functions::biff8_by_name(name).is_some_and(|function| function.volatile)
        {
            volatile = true;
        }
    });
    volatile
}

struct Encoder<'a> {
    rule_origin: Option<(u32, u32)>,
    out: Encoded,
    context: &'a mut dyn EncodeContext,
}

/// The class bits of a classified token: reference 0x20, value 0x40,
/// array 0x60.
const fn class_bits(class: Class) -> u8 {
    match class {
        Class::Reference => 0x20,
        Class::Value => 0x40,
        Class::Array => 0x60,
    }
}

/// The class an operand token takes given the class its parent expects
/// (Apache POI's `OperandClassTransformer.transformClass`).
const fn operand_class(current: Class, desired: Class, force_array: bool) -> Class {
    match desired {
        Class::Value if !force_array => Class::Value,
        Class::Value | Class::Array => Class::Array,
        Class::Reference if !force_array => current,
        Class::Reference => Class::Reference,
    }
}

fn check_cell(cell: CellRef) -> Result<(), EncodeError> {
    if cell.row > MAX_ROW {
        return Err(EncodeError::Limit {
            limit: FormulaLimit::Rows,
            value: u64::from(cell.row) + 1,
            maximum: u64::from(MAX_ROW) + 1,
        });
    }
    if cell.column > MAX_COLUMN {
        return Err(EncodeError::Limit {
            limit: FormulaLimit::Columns,
            value: u64::from(cell.column) + 1,
            maximum: u64::from(MAX_COLUMN) + 1,
        });
    }
    Ok(())
}

/// Encode a checked reference or area using the supplied operand class
/// and (for worksheet rules) the first range's origin.
pub(crate) fn push_reference(
    out: &mut Vec<u8>,
    first: CellRef,
    last: Option<CellRef>,
    bits: u8,
    three_d: Option<u16>,
    origin: Option<(u32, u32)>,
) {
    // Store rule-relative axes as offsets from the first range. Use the
    // explicit N token for a local reference with any relative axis.
    let relative = |cell: CellRef| !cell.row_absolute || !cell.column_absolute;
    let offset_token =
        origin.is_some() && three_d.is_none() && (relative(first) || last.is_some_and(relative));
    let offset = |mut cell: CellRef| {
        if let Some((row, column)) = origin {
            if !cell.row_absolute {
                cell.row = cell.row.wrapping_sub(row) & MAX_ROW;
            }
            if !cell.column_absolute {
                cell.column = cell.column.wrapping_sub(column) & MAX_COLUMN;
            }
        }
        cell
    };
    let first = offset(first);
    let last = last.map(offset);
    let opcode = match (three_d.is_some(), last.is_some()) {
        (false, false) if offset_token => 0x0C,
        (false, true) if offset_token => 0x0D,
        (false, false) => 0x04,
        (false, true) => 0x05,
        (true, false) => 0x1A,
        (true, true) => 0x1B,
    };
    out.push(opcode | bits);
    if let Some(ixti) = three_d {
        out.extend_from_slice(&ixti.to_le_bytes());
    }
    match last {
        None => push_cell_fields(out, [first.row, 0], &[first]),
        Some(last) => push_cell_fields(out, [first.row, last.row], &[first, last]),
    }
}

fn push_cell_fields(out: &mut Vec<u8>, rows: [u32; 2], cells: &[CellRef]) {
    for row in rows.iter().take(cells.len()) {
        out.extend_from_slice(&u16::try_from(*row).unwrap_or(0).to_le_bytes());
    }
    for cell in cells {
        let mut column = u16::try_from(cell.column).unwrap_or(0);
        if !cell.column_absolute {
            column |= 0x4000;
        }
        if !cell.row_absolute {
            column |= 0x8000;
        }
        out.extend_from_slice(&column.to_le_bytes());
    }
}

impl Encoder<'_> {
    fn push(&mut self, byte: u8) {
        self.out.rgce.push(byte);
    }

    fn emit(&mut self, expr: &Expr, desired: Class, force_array: bool) -> Result<(), EncodeError> {
        match expr {
            Expr::Number(value) => {
                if value.fract() == 0.0 && (0.0..=65_535.0).contains(value) {
                    self.push(0x1E);
                    let integer = u16::try_from(*value as i64).unwrap_or(0);
                    self.out.rgce.extend_from_slice(&integer.to_le_bytes());
                } else {
                    self.push(0x1F);
                    self.out.rgce.extend_from_slice(&value.to_le_bytes());
                }
            },
            Expr::Text(text) => {
                self.push(0x17);
                push_short_string(&mut self.out.rgce, text)?;
            },
            Expr::Bool(value) => {
                self.push(0x1D);
                self.push(u8::from(*value));
            },
            Expr::Error(error) => {
                if !error.in_biff8() {
                    return Err(EncodeError::Reference);
                }
                self.push(0x1C);
                self.push(error.code());
            },
            Expr::Missing => self.push(0x16),
            Expr::Array(rows) => {
                let class = operand_class(Class::Array, desired, force_array);
                self.push(class_bits(class));
                self.out.rgce.extend_from_slice(&[0; 7]);
                self.array_data(rows)?;
            },
            Expr::Reference(reference) => self.reference(reference, desired, force_array)?,
            Expr::Name(name) => {
                let class = operand_class(Class::Reference, desired, force_array);
                match self.context.name(name).ok_or(EncodeError::Reference)? {
                    NameToken::Name(index) => {
                        self.push(0x03 | class_bits(class));
                        self.out
                            .rgce
                            .extend_from_slice(&u32::from(index).to_le_bytes());
                    },
                    NameToken::NameX(ixti, index) => {
                        self.push(0x19 | class_bits(class));
                        self.out.rgce.extend_from_slice(&ixti.to_le_bytes());
                        self.out.rgce.extend_from_slice(&index.to_le_bytes());
                        self.out.rgce.extend_from_slice(&[0, 0]);
                    },
                }
            },
            Expr::Structured(_) => return Err(EncodeError::Reference),
            Expr::Call(function, arguments) => {
                self.call(function, arguments, desired, force_array)?;
            },
            Expr::Unary(operator, operand) => {
                self.operator_operand(operand, desired, force_array)?;
                self.push(match operator {
                    UnaryOp::Plus => 0x12,
                    UnaryOp::Minus => 0x13,
                });
            },
            Expr::Percent(operand) => {
                self.operator_operand(operand, desired, force_array)?;
                self.push(0x14);
            },
            Expr::Paren(inner) => {
                self.emit(inner, desired, force_array)?;
                self.push(0x15);
            },
            Expr::Binary(operator, left, right) => {
                let reference_operator = matches!(
                    operator,
                    BinaryOp::Range | BinaryOp::Union | BinaryOp::Intersect
                );
                // PtgRange, PtgUnion and PtgIsect have no class bits. A
                // PtgMemFunc owns the reference expression and supplies the
                // array class when the consumer needs its values.
                let memory = (reference_operator && desired == Class::Array).then(|| {
                    self.out
                        .rgce
                        .extend_from_slice(&[0x09 | class_bits(Class::Array), 0, 0]);
                    self.out.rgce.len()
                });
                if reference_operator {
                    self.emit(left, Class::Reference, force_array)?;
                    self.emit(right, Class::Reference, force_array)?;
                } else {
                    self.operator_operand(left, desired, force_array)?;
                    self.operator_operand(right, desired, force_array)?;
                }
                self.push(match operator {
                    BinaryOp::Add => 0x03,
                    BinaryOp::Sub => 0x04,
                    BinaryOp::Mul => 0x05,
                    BinaryOp::Div => 0x06,
                    BinaryOp::Power => 0x07,
                    BinaryOp::Concat => 0x08,
                    BinaryOp::Lt => 0x09,
                    BinaryOp::Le => 0x0A,
                    BinaryOp::Eq => 0x0B,
                    BinaryOp::Ge => 0x0C,
                    BinaryOp::Gt => 0x0D,
                    BinaryOp::Ne => 0x0E,
                    BinaryOp::Intersect => 0x0F,
                    BinaryOp::Union => 0x10,
                    BinaryOp::Range => 0x11,
                });
                if let Some(start) = memory {
                    let length = self.out.rgce.len() - start;
                    let bytes = u16::try_from(length).map_err(|_| EncodeError::Limit {
                        limit: FormulaLimit::TokenBytes,
                        value: length as u64,
                        maximum: MAX_TOKEN_BYTES as u64,
                    })?;
                    self.out.rgce[start - 2..start].copy_from_slice(&bytes.to_le_bytes());
                }
            },
        }
        Ok(())
    }

    /// An operand of a value operator: a reference parent becomes value.
    fn operator_operand(
        &mut self,
        operand: &Expr,
        desired: Class,
        force_array: bool,
    ) -> Result<(), EncodeError> {
        let local = if desired == Class::Reference {
            Class::Value
        } else {
            desired
        };
        self.emit(operand, local, force_array)
    }

    fn reference(
        &mut self,
        reference: &Reference,
        desired: Class,
        force_array: bool,
    ) -> Result<(), EncodeError> {
        let class = operand_class(Class::Reference, desired, force_array);
        let bits = class_bits(class);
        let three_d = match &reference.scope {
            SheetScope::Local => None,
            scope => Some(self.context.ixti(scope).ok_or(EncodeError::Reference)?),
        };
        let (first, last) = match reference.target {
            Target::Cell(cell) => (cell, None),
            Target::Area(first, last) => (first, Some(last)),
            Target::Columns(first, last) => (
                CellRef::new(0, first.column, true, first.column_absolute),
                Some(CellRef::new(
                    MAX_ROW,
                    last.column,
                    true,
                    last.column_absolute,
                )),
            ),
            Target::Rows(first, last) => (
                CellRef::new(first.row, 0, first.row_absolute, true),
                Some(CellRef::new(last.row, MAX_COLUMN, last.row_absolute, true)),
            ),
            Target::Error => {
                match three_d {
                    None => {
                        self.push(0x0A | bits);
                        self.out.rgce.extend_from_slice(&[0; 4]);
                    },
                    Some(ixti) => {
                        self.push(0x1C | bits);
                        self.out.rgce.extend_from_slice(&ixti.to_le_bytes());
                        self.out.rgce.extend_from_slice(&[0; 4]);
                    },
                }
                return Ok(());
            },
        };
        check_cell(first)?;
        if let Some(last) = last {
            check_cell(last)?;
        }
        push_reference(
            &mut self.out.rgce,
            first,
            last,
            bits,
            three_d,
            self.rule_origin,
        );
        Ok(())
    }

    fn array_data(&mut self, rows: &[Vec<Constant>]) -> Result<(), EncodeError> {
        let columns = rows.first().map_or(0, Vec::len);
        if columns == 0 || columns > 256 || rows.len() > 65_536 {
            return Err(EncodeError::Reference);
        }
        let extra = &mut self.out.extra;
        extra.push(u8::try_from(columns - 1).unwrap_or(0));
        extra.extend_from_slice(&u16::try_from(rows.len() - 1).unwrap_or(0).to_le_bytes());
        for row in rows {
            for value in row {
                match value {
                    Constant::Empty => {
                        extra.push(0x00);
                        extra.extend_from_slice(&[0; 8]);
                    },
                    Constant::Number(number) => {
                        extra.push(0x01);
                        extra.extend_from_slice(&number.to_le_bytes());
                    },
                    Constant::Text(text) => {
                        extra.push(0x02);
                        let units: Vec<u16> = text.encode_utf16().collect();
                        if units.len() > MAX_STRING {
                            return Err(EncodeError::Limit {
                                limit: FormulaLimit::StringLength,
                                value: units.len() as u64,
                                maximum: MAX_STRING as u64,
                            });
                        }
                        extra.extend_from_slice(
                            &u16::try_from(units.len()).unwrap_or(0).to_le_bytes(),
                        );
                        push_units(extra, &units);
                    },
                    Constant::Bool(flag) => {
                        extra.push(0x04);
                        extra.push(u8::from(*flag));
                        extra.extend_from_slice(&[0; 7]);
                    },
                    Constant::Error(error) => {
                        if !error.in_biff8() {
                            return Err(EncodeError::Reference);
                        }
                        extra.push(0x10);
                        extra.push(error.code());
                        extra.extend_from_slice(&[0; 7]);
                    },
                }
            }
        }
        Ok(())
    }

    fn call(
        &mut self,
        function: &Function,
        arguments: &[Expr],
        desired: Class,
        force_array: bool,
    ) -> Result<(), EncodeError> {
        if arguments.len() > MAX_ARGUMENTS {
            return Err(EncodeError::Limit {
                limit: FormulaLimit::FunctionArguments,
                value: arguments.len() as u64,
                maximum: MAX_ARGUMENTS as u64,
            });
        }
        let builtin = match function {
            Function::Named(name) => functions::biff8_by_name(name),
            Function::Custom(_) => None,
        };
        let Some(builtin) = builtin else {
            return self.custom_call(function, arguments, desired, force_array);
        };
        if arguments.len() < usize::from(builtin.min) || arguments.len() > usize::from(builtin.max)
        {
            return Err(EncodeError::Function);
        }
        let (class, local_force) = function_class(builtin, arguments.len(), desired, force_array);
        if builtin.name == "IF" {
            return self.if_call(builtin, arguments, class, local_force);
        }
        for (index, argument) in arguments.iter().enumerate() {
            self.emit(argument, builtin.param(index), local_force)?;
        }
        self.function_token(builtin, arguments.len(), class);
        Ok(())
    }

    fn function_token(&mut self, function: &Biff8Function, count: usize, class: Class) {
        if function.fixed() {
            self.push(0x01 | class_bits(class));
        } else {
            self.push(0x02 | class_bits(class));
            self.push(u8::try_from(count).unwrap_or(0));
        }
        self.out
            .rgce
            .extend_from_slice(&function.index.to_le_bytes());
    }

    /// `IF` with the `tAttrIf` and `tAttrGoto` jumps Excel writes.
    fn if_call(
        &mut self,
        function: &Biff8Function,
        arguments: &[Expr],
        class: Class,
        force: bool,
    ) -> Result<(), EncodeError> {
        self.emit(&arguments[0], function.param(0), force)?;
        let if_at = self.out.rgce.len();
        self.out.rgce.extend_from_slice(&[0x19, 0x02, 0, 0]);
        self.emit(&arguments[1], function.param(1), force)?;
        let goto_at = self.out.rgce.len();
        self.out.rgce.extend_from_slice(&[0x19, 0x08, 0, 0]);
        let after_true = self.out.rgce.len();
        let mut second_goto = None;
        if let Some(otherwise) = arguments.get(2) {
            self.emit(otherwise, function.param(2), force)?;
            second_goto = Some(self.out.rgce.len());
            self.out.rgce.extend_from_slice(&[0x19, 0x08, 0, 0]);
        }
        let before_function = self.out.rgce.len();
        self.function_token(function, arguments.len(), class);
        let function_size = self.out.rgce.len() - before_function;
        let jump = |value: usize| u16::try_from(value).unwrap_or(0).to_le_bytes();
        let if_jump = jump(after_true - (if_at + 4));
        self.out.rgce[if_at + 2..if_at + 4].copy_from_slice(&if_jump);
        let goto_jump = jump(before_function + function_size - (goto_at + 4) - 1);
        self.out.rgce[goto_at + 2..goto_at + 4].copy_from_slice(&goto_jump);
        if let Some(second) = second_goto {
            let second_jump = jump(function_size - 1);
            self.out.rgce[second + 2..second + 4].copy_from_slice(&second_jump);
        }
        Ok(())
    }

    /// A function BIFF8 calls through a name: the name operand, the
    /// arguments, then `PtgFuncVar` 0xFF.
    fn custom_call(
        &mut self,
        function: &Function,
        arguments: &[Expr],
        desired: Class,
        force_array: bool,
    ) -> Result<(), EncodeError> {
        if arguments.len() + 1 > MAX_ARGUMENTS {
            return Err(EncodeError::Limit {
                limit: FormulaLimit::FunctionArguments,
                value: arguments.len() as u64,
                maximum: MAX_ARGUMENTS as u64 - 1,
            });
        }
        let token = self
            .context
            .function(function)
            .ok_or(EncodeError::Function)?;
        match token {
            NameToken::Name(index) => {
                self.push(0x23);
                self.out
                    .rgce
                    .extend_from_slice(&u32::from(index).to_le_bytes());
            },
            NameToken::NameX(ixti, index) => {
                self.push(0x39);
                self.out.rgce.extend_from_slice(&ixti.to_le_bytes());
                self.out.rgce.extend_from_slice(&index.to_le_bytes());
                self.out.rgce.extend_from_slice(&[0, 0]);
            },
        }
        for argument in arguments {
            self.emit(argument, Class::Reference, force_array)?;
        }
        let class = if force_array || desired == Class::Array {
            Class::Array
        } else {
            Class::Value
        };
        self.push(0x02 | class_bits(class));
        self.push(u8::try_from(arguments.len() + 1).unwrap_or(0));
        self.out.rgce.extend_from_slice(&0x00FF_u16.to_le_bytes());
        Ok(())
    }
}

/// The class a function token takes and whether its arguments are forced
/// into array class (Apache POI's `transformFunctionNode`).
fn function_class(
    function: &Biff8Function,
    count: usize,
    desired: Class,
    force_array: bool,
) -> (Class, bool) {
    let simple_value = function.returns == Class::Value
        && (0..count).all(|index| function.param(index) == Class::Value);
    if simple_value {
        let class = if force_array || desired == Class::Array {
            Class::Array
        } else {
            Class::Value
        };
        return (class, desired == Class::Array);
    }
    let returns = function.returns;
    if force_array {
        return match returns {
            Class::Reference if desired == Class::Reference => (Class::Reference, false),
            Class::Reference | Class::Array => (Class::Array, false),
            Class::Value => (Class::Array, true),
        };
    }
    if returns == desired {
        return (returns, false);
    }
    match desired {
        Class::Value => (Class::Value, false),
        Class::Array => match returns {
            // An array result must supply values even when a function such
            // as IF or INDEX can return a reference. Keep the reference
            // parameters of the function itself in their declared classes.
            Class::Reference => (Class::Array, false),
            _ => (Class::Array, true),
        },
        Class::Reference => match returns {
            Class::Array => (Class::Array, false),
            _ => (Class::Value, false),
        },
    }
}

fn push_units(out: &mut Vec<u8>, units: &[u16]) {
    if units.iter().all(|unit| *unit <= 0xFF) {
        out.push(0);
        out.extend(units.iter().map(|unit| u8::try_from(*unit).unwrap_or(b'?')));
    } else {
        out.push(1);
        for unit in units {
            out.extend_from_slice(&unit.to_le_bytes());
        }
    }
}

fn push_short_string(out: &mut Vec<u8>, text: &str) -> Result<(), EncodeError> {
    let units: Vec<u16> = text.encode_utf16().collect();
    if units.len() > MAX_STRING {
        return Err(EncodeError::Limit {
            limit: FormulaLimit::StringLength,
            value: units.len() as u64,
            maximum: MAX_STRING as u64,
        });
    }
    out.push(u8::try_from(units.len()).unwrap_or(0));
    push_units(out, &units);
    Ok(())
}

#[cfg(test)]
mod tests {
    use super::*;
    use litchi_sheet::formula::text;

    /// A workbook of three sheets and two names for codec tests.
    #[derive(Default)]
    struct Book {
        xti: Vec<SheetScope>,
        names: Vec<String>,
        functions: Vec<String>,
    }

    impl DecodeContext for Book {
        fn scope(&self, ixti: u16) -> Option<SheetScope> {
            self.xti.get(usize::from(ixti)).cloned()
        }

        fn name(&self, index: u16) -> Option<NameTarget> {
            let name = self.names.get(usize::from(index).checked_sub(1)?)?;
            Some(NameTarget::Defined(NameRef {
                scope: SheetScope::Local,
                name: name.clone(),
            }))
        }

        fn extern_name(&self, _ixti: u16, index: u16) -> Option<NameTarget> {
            let name = self.functions.get(usize::from(index).checked_sub(1)?)?;
            Some(NameTarget::Function(name.clone()))
        }
    }

    impl EncodeContext for Book {
        fn ixti(&mut self, scope: &SheetScope) -> Option<u16> {
            let index = match self.xti.iter().position(|held| held == scope) {
                Some(index) => index,
                None => {
                    self.xti.push(scope.clone());
                    self.xti.len() - 1
                },
            };
            u16::try_from(index).ok()
        }

        fn name(&mut self, name: &NameRef) -> Option<NameToken> {
            let index = match self.names.iter().position(|held| *held == name.name) {
                Some(index) => index,
                None => {
                    self.names.push(name.name.clone());
                    self.names.len() - 1
                },
            };
            Some(NameToken::Name(u16::try_from(index + 1).ok()?))
        }

        fn function(&mut self, function: &Function) -> Option<NameToken> {
            let Function::Named(name) = function else {
                return None;
            };
            let index = match self.functions.iter().position(|held| held == name) {
                Some(index) => index,
                None => {
                    self.functions.push(name.clone());
                    self.functions.len() - 1
                },
            };
            Some(NameToken::NameX(0, u16::try_from(index + 1).ok()?))
        }
    }

    #[track_caller]
    fn round_trip(book: &mut Book, formula: &str) -> String {
        let expr = text::parse(formula).unwrap();
        let encoded =
            encode(&expr, Root::Cell, book).unwrap_or_else(|error| panic!("{formula}: {error:?}"));
        let decoded = decode(&encoded.rgce, &encoded.extra, (0, 0), book)
            .unwrap_or_else(|error| panic!("{formula}: {error:?} {:02X?}", encoded.rgce));
        text::print(&decoded)
    }

    #[test]
    fn supported_fixture_formulas_round_trip() {
        let mut dirs =
            vec![std::path::Path::new(env!("CARGO_MANIFEST_DIR")).join("../../test-data")];
        let mut total = 0;
        let tokenizer = crate::writer::FormulaTokenizer::new();
        let mut compiled = 0;
        let mut typed = 0;
        while let Some(dir) = dirs.pop() {
            for entry in std::fs::read_dir(dir).unwrap() {
                let entry = entry.unwrap();
                let path = entry.path();
                if entry.file_type().unwrap().is_dir() {
                    dirs.push(path);
                } else if path
                    .extension()
                    .is_some_and(|ext| ext.eq_ignore_ascii_case("xls"))
                    && let Ok(reader) = crate::raw::Reader::new(std::fs::File::open(&path).unwrap())
                {
                    for index in 0..reader.sheets().len() {
                        let Ok(sheet) = reader.xls_worksheet(index) else {
                            continue;
                        };
                        for formula in sheet.stored_cells().filter_map(crate::Cell::formula) {
                            total += 1;
                            let text = formula.strip_prefix('=').unwrap_or(formula);
                            if let Ok(bytes) = tokenizer.compile_cell(text) {
                                let rendered = crate::formula::render_cell(&bytes, None).unwrap();
                                assert_eq!(
                                    tokenizer.compile_cell(rendered.display()).unwrap(),
                                    bytes,
                                    "{formula}"
                                );
                                compiled += 1;
                            }
                            // The typed codec also covers names, functions and sheet scopes
                            // outside the cell writer's subset.
                            let mut book = Book::default();
                            let expr = text::parse(text).unwrap();
                            let encoded = match encode(&expr, Root::Cell, &mut book) {
                                Ok(encoded) => encoded,
                                Err(EncodeError::Limit {
                                    limit: FormulaLimit::Nesting,
                                    ..
                                }) => continue,
                                Err(e) => panic!("{formula}: {e}"),
                            };
                            let decoded =
                                decode(&encoded.rgce, &encoded.extra, (0, 0), &book).unwrap();
                            let reparsed = text::parse(&text::print(&decoded)).unwrap();
                            assert_eq!(
                                encode(&reparsed, Root::Cell, &mut book).unwrap(),
                                encoded,
                                "{formula}"
                            );
                            typed += 1;
                        }
                    }
                }
            }
        }
        eprintln!("cell writer {compiled}, typed codec {typed}, total {total}");
        assert!(compiled >= 3_750 && typed >= 15_102);
    }

    #[test]
    fn known_token_streams() {
        let mut book = Book::default();
        let name = encode(&text::parse("(2+3)*4").unwrap(), Root::Name, &mut book).unwrap();
        assert_eq!(
            name.rgce,
            [0x1e, 2, 0, 0x1e, 3, 0, 0x03, 0x15, 0x1e, 4, 0, 0x05]
        );
        let encoded = encode(&text::parse("A1+1").unwrap(), Root::Cell, &mut book).unwrap();
        assert_eq!(encoded.rgce, [0x44, 0, 0, 0, 0xC0, 0x1E, 1, 0, 0x03]);
        let encoded = encode(
            &text::parse("SUM($A$1:$B$2)").unwrap(),
            Root::Cell,
            &mut book,
        )
        .unwrap();
        assert_eq!(encoded.rgce, [0x25, 0, 0, 1, 0, 0, 0, 1, 0, 0x42, 1, 4, 0]);
        let encoded = encode(&text::parse("ABS(A1)").unwrap(), Root::Cell, &mut book).unwrap();
        assert_eq!(encoded.rgce, [0x44, 0, 0, 0, 0xC0, 0x41, 24, 0]);
    }

    #[test]
    fn if_jumps_match_excel() {
        let mut book = Book::default();
        let encoded = encode(&text::parse("IF(A1,1,2)").unwrap(), Root::Cell, &mut book).unwrap();
        assert_eq!(
            encoded.rgce,
            [
                0x44, 0, 0, 0, 0xC0, // A1
                0x19, 0x02, 7, 0, // tAttrIf: skip 1 and the goto
                0x1E, 1, 0, // 1
                0x19, 0x08, 10, 0, // tAttrGoto
                0x1E, 2, 0, // 2
                0x19, 0x08, 3, 0, // tAttrGoto
                0x42, 3, 1, 0, // IF
            ]
        );
    }

    #[test]
    fn formulas_round_trip_through_tokens() {
        let mut book = Book::default();
        for formula in [
            "1+2*3",
            "(1+2)*3",
            "-A1^2%",
            "SUM(A1:B2,$C$3,D:D,1:1)",
            "Sheet2!A1+'My Sheet'!$B$2:C3",
            "SUM(Sheet1:Sheet3!A1)",
            "[1]Ext!A1",
            "IF(A1>0,\"yes\",\"no\")",
            "IF(A1,B1)",
            "{1,2;3,4}",
            "SUM({1,\"a\";TRUE,#N/A})",
            "#DIV/0!",
            "Sheet2!#REF!",
            "VLOOKUP(A1,B1:C9,2,FALSE)",
            "Total*2",
            "IFERROR(A1,0)",
            "_xlfn.STDEV.S(A1:A9)",
            "NOW()",
            "INDEX(A1:B2,1,1):B2",
            "A1:B2 B1:C3",
            "SUM((A1,B1))",
            "TRUE",
            "\"\"",
            "0.1+65536",
            "ROUND(PI(),2)",
        ] {
            assert_eq!(round_trip(&mut book, formula), formula);
        }
    }

    #[test]
    fn every_reference_operator_and_constant_form_round_trips() {
        let mut book = Book::default();
        let formulas = [
            // Operators, alone and combined.
            "A1+B1",
            "A1-B1",
            "A1*B1",
            "A1/B1",
            "A1^B1",
            "A1&B1",
            "A1=B1",
            "A1<>B1",
            "A1<B1",
            "A1<=B1",
            "A1>B1",
            "A1>=B1",
            "-A1",
            "+A1",
            "A1%",
            "-A1%",
            "(A1+B1)*(C1-D1)",
            "A1^B1^C1",
            "-(A1)",
            "\"a\"&\"b\"&C1",
            // Reference forms.
            "A1",
            "$A1",
            "A$1",
            "$A$1",
            "IV65536",
            "A:IV",
            "$A$1:$B$2",
            "A:A",
            "$A:$C",
            "1:1",
            "$1:$3",
            "Sheet2!A1",
            "Sheet2!$A$1:$C$3",
            "Sheet2!A:A",
            "Sheet2!1:2",
            "'My Sheet'!A1",
            "SUM(Sheet1:Sheet3!A1:B2)",
            "[1]Ext!A1:B2",
            "Sheet2!#REF!",
            "#REF!",
            "A1:B2 B1:C3",
            "SUM((A1:B2,C3))",
            "SUM(A1:B2 B2:C3)",
            "INDEX(A1:C3,2,2):C3",
            "Sheet2!A1:Sheet2!B2",
            // Constants.
            "0",
            "65535",
            "65536",
            "-1",
            "0.5",
            "1E+100",
            "1E-100",
            "TRUE",
            "FALSE",
            "\"\"",
            "\"quote \"\"inside\"\"\"",
            "#NULL!",
            "#DIV/0!",
            "#VALUE!",
            "#NAME?",
            "#NUM!",
            "#N/A",
            "{1}",
            "{1,2,3}",
            "{1;2;3}",
            "{1,\"a\";TRUE,#N/A}",
            "{-1.5,0}",
            // Names and calls through names.
            "Total",
            "MyUdf(1,A1)",
            "_xlfn.CONCAT(A1,B1)",
            "IFERROR(A1,0)",
            "WORKDAY(A1,5)",
            "_xlfn._xlws.SORT(A1:A9)",
            // Missing arguments.
            "IF(A1,,B1)",
            "IF(A1,B1,)",
            "INDEX(A1:B9,,2)",
        ];
        for formula in formulas {
            assert_eq!(round_trip(&mut book, formula), formula);
        }
    }

    #[test]
    fn every_function_round_trips_at_its_argument_bounds() {
        let mut book = Book::default();
        let mut checked = 0;
        for function in functions::BIFF8 {
            if function.name.contains('.') || function.name == "IF" || function.name == "CHOOSE" {
                continue;
            }
            let upper = usize::from(function.max)
                .min(usize::from(function.min) + 3)
                .min(MAX_ARGUMENTS);
            for count in [usize::from(function.min), upper] {
                let arguments = vec!["1"; count].join(",");
                let formula = format!("{}({arguments})", function.name);
                assert_eq!(round_trip(&mut book, &formula), formula, "{formula}");
                checked += 1;
            }
            if function.min > 0 {
                let arguments = vec!["1"; usize::from(function.min) - 1].join(",");
                let formula = text::parse(&format!("{}({arguments})", function.name)).unwrap();
                if function.min > 1 || !arguments.is_empty() || function.min == 1 {
                    assert!(
                        encode(&formula, Root::Cell, &mut book).is_err(),
                        "{} with too few arguments",
                        function.name
                    );
                }
            }
            if usize::from(function.max) < MAX_ARGUMENTS {
                let arguments = vec!["1"; usize::from(function.max) + 1].join(",");
                let formula = text::parse(&format!("{}({arguments})", function.name)).unwrap();
                assert!(
                    encode(&formula, Root::Cell, &mut book).is_err(),
                    "{} with too many",
                    function.name
                );
            }
        }
        assert!(checked > 400, "{checked} calls checked");
    }

    #[test]
    fn limits_are_reported() {
        let mut book = Book::default();
        let expr = text::parse("A65537").unwrap();
        assert!(matches!(
            encode(&expr, Root::Cell, &mut book),
            Err(EncodeError::Limit {
                limit: FormulaLimit::Rows,
                ..
            })
        ));
        let expr = text::parse("IV1+IW1").unwrap();
        assert!(matches!(
            encode(&expr, Root::Cell, &mut book),
            Err(EncodeError::Limit {
                limit: FormulaLimit::Columns,
                ..
            })
        ));
        let nested = "ABS(ABS(ABS(ABS(ABS(ABS(ABS(ABS(1))))))))";
        assert!(matches!(
            encode(&text::parse(nested).unwrap(), Root::Cell, &mut book),
            Err(EncodeError::Limit {
                limit: FormulaLimit::Nesting,
                ..
            })
        ));
        let many = format!("SUM({})", vec!["1"; 31].join(","));
        assert!(matches!(
            encode(&text::parse(&many).unwrap(), Root::Cell, &mut book),
            Err(EncodeError::Limit {
                limit: FormulaLimit::FunctionArguments,
                ..
            })
        ));
        assert_eq!(
            encode(&text::parse("Table1[Col]").unwrap(), Root::Cell, &mut book),
            Err(EncodeError::Reference)
        );
        assert_eq!(
            encode(&text::parse("#SPILL!").unwrap(), Root::Cell, &mut book),
            Err(EncodeError::Reference)
        );
    }

    #[test]
    fn conditional_rule_uses_the_first_range_origin_only_for_relative_axes() {
        let mut book = Book::default();
        for ptg in [0x44, 0x4c] {
            let expr = decode_rule(&[ptg, 1, 0, 2, 0x80], (1, 4), &book).unwrap();
            assert_eq!(text::print(&expr), "$C3");
            let encoded = encode_with_origin(&expr, Root::Cell, &mut book, Some((1, 4))).unwrap();
            assert_eq!(encoded.rgce, [0x4c, 1, 0, 2, 0x80]);
        }
    }

    #[test]
    fn shared_relative_tokens_resolve_against_the_cell() {
        let book = Book::default();
        // PtgRefN with row offset -1 and column offset +1, both relative.
        let rgce = [0x4C, 0xFF, 0xFF, 0x01, 0xC0];
        let expr = decode(&rgce, &[], (5, 2), &book).unwrap();
        assert_eq!(text::print(&expr), "D5");
        assert_eq!(
            decode(&[0x01, 1, 0, 2, 0], &[], (0, 0), &book),
            Err(DecodeError::Exp(1, 2))
        );
        assert_eq!(
            decode(&[0x99], &[], (0, 0), &book),
            Err(DecodeError::Invalid)
        );
    }
}
