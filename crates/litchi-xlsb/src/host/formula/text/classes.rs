//! Propagate Excel's operand classes from a formula's result towards its leaves.
//! Postfix order lets us do this iteratively, even for deeply nested formulas.

use super::super::{Error, Result, ptg_types as ptg};
use litchi_sheet::formula::{
    classes::Slot,
    functions::{Class, biff12_signature},
};

/// The size includes any control attributes immediately following the token.
pub(super) struct Step {
    pub size: usize,
    pub arguments: usize,
}

impl Step {
    pub(super) fn atom(size: usize) -> Self {
        Self { size, arguments: 0 }
    }
}

pub(super) fn assign(bytes: &mut [u8], steps: &[Step], root: Slot) -> Result<bool> {
    let mut pending = vec![root];
    let mut at = bytes.len();
    let mut volatile = false;
    for step in steps.iter().rev() {
        at -= step.size;
        let token = bytes[at];
        if token == ptg::PTG_PAREN {
            continue;
        }
        let slot = pending
            .pop()
            .ok_or(Error::InvalidFormula("unexpected operand"))?;
        let class = match token {
            ptg::PTG_ADD..=ptg::PTG_NE | ptg::PTG_UPLUS..=ptg::PTG_PERCENT => {
                let operand = slot.operand();
                pending.push(operand);
                if token <= ptg::PTG_NE {
                    pending.push(operand);
                }
                continue;
            },
            ptg::PTG_ISECT | ptg::PTG_UNION => {
                pending.extend([slot.references(); 2]);
                continue;
            },
            ptg::PTG_EXTENDED => {
                // PtgList has its class in bits 10 and 11 of the flags.
                let bits = match slot.reference_class() {
                    Class::Reference => 0,
                    Class::Value => 4,
                    Class::Array => 8,
                };
                bytes[at + 5] = bytes[at + 5] & !12 | bits;
                continue;
            },
            0..=0x1f => continue,
            0x40 => slot.array_class(),
            0x41 | 0x42 => {
                let i = at + usize::from(token == 0x42) + 1;
                let id = u16::from_le_bytes([bytes[i], bytes[i + 1]]);
                let function =
                    biff12_signature(id).ok_or(Error::InvalidFormula("unknown function"))?;
                volatile |= function.volatile;
                let class = slot.function_class(function.returns);
                for index in 0..step.arguments {
                    pending.push(slot.argument(&function, class, index));
                }
                // Excel encodes SUM with a single argument as PtgAttrSum.
                if id == 4 && step.arguments == 1 {
                    bytes[at..at + 4].copy_from_slice(&[ptg::PTG_ATTR, 0x10, 0, 0]);
                    continue;
                }
                class
            },
            _ => slot.reference_class(),
        };
        bytes[at] = token & 0x1f
            | match class {
                Class::Reference => 0x20,
                Class::Value => 0x40,
                Class::Array => 0x60,
            };
    }
    Ok(volatile)
}
