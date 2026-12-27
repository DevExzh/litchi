//! Encoding operators. A long chain such as `1+1+1+…` is a tree as deep as
//! it is long, so the first operands are followed in a loop.

use super::{Class, EncodeError, Encoder, FormulaLimit, MAX_TOKEN_BYTES, Slot, class_bits};
use litchi_sheet::formula::{BinaryOp, Expr, UnaryOp};

/// An operator whose first operand is being encoded.
struct Open<'a> {
    operator: &'a Expr,
    slot: Slot,
    /// Where the tokens start that a `PtgMemFunc` owns.
    memory: Option<usize>,
}

const fn reference_operator(operator: BinaryOp) -> bool {
    matches!(
        operator,
        BinaryOp::Range | BinaryOp::Union | BinaryOp::Intersect
    )
}

impl Encoder<'_> {
    pub(super) fn emit(&mut self, mut expr: &Expr, mut slot: Slot) -> Result<(), EncodeError> {
        let mut open = Vec::new();
        loop {
            let (operand, inner) = match expr {
                Expr::Unary(_, operand) | Expr::Percent(operand) => (operand, slot.operand()),
                Expr::Paren(inner) => (inner, slot),
                Expr::Binary(operator, left, _) if reference_operator(*operator) => {
                    (left, slot.references())
                },
                Expr::Binary(_, left, _) => (left, slot.operand()),
                _ => break,
            };
            // PtgRange, PtgUnion and PtgIsect have no class bits. A
            // PtgMemFunc owns the reference expression and supplies the
            // class when the consumer needs its values.
            let consumed = slot.reference_class();
            let memory = matches!(expr, Expr::Binary(operator, ..)
                if reference_operator(*operator) && consumed != Class::Reference)
            .then(|| {
                if self.rule {
                    // Excel does not open a rule with PtgMemFunc.
                    return Err(EncodeError::Reference);
                }
                self.out
                    .rgce
                    .extend_from_slice(&[0x09 | class_bits(consumed), 0, 0]);
                Ok(self.out.rgce.len())
            })
            .transpose()?;
            open.push(Open {
                operator: expr,
                slot,
                memory,
            });
            expr = operand;
            slot = inner;
        }
        self.operand(expr, slot)?;
        while let Some(operator) = open.pop() {
            self.close(&operator)?;
        }
        Ok(())
    }

    /// Encode what follows the first operand: the second one and the token.
    fn close(&mut self, open: &Open<'_>) -> Result<(), EncodeError> {
        let token = match open.operator {
            Expr::Unary(UnaryOp::Plus, _) => 0x12,
            Expr::Unary(UnaryOp::Minus, _) => 0x13,
            Expr::Percent(_) => 0x14,
            Expr::Paren(_) => 0x15,
            Expr::Binary(operator, _, right) => {
                let slot = if reference_operator(*operator) {
                    open.slot.references()
                } else {
                    open.slot.operand()
                };
                self.emit(right, slot)?;
                match operator {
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
                }
            },
            _ => return Ok(()),
        };
        self.push(token);
        if let Some(start) = open.memory {
            let length = self.out.rgce.len() - start;
            let bytes = u16::try_from(length).map_err(|_| EncodeError::Limit {
                limit: FormulaLimit::TokenBytes,
                value: length as u64,
                maximum: MAX_TOKEN_BYTES as u64,
            })?;
            self.out.rgce[start - 2..start].copy_from_slice(&bytes.to_le_bytes());
        }
        Ok(())
    }
}
