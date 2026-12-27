//! Check the final tokens as well as text edits. Some workbook builders
//! supply only precompiled formulas.
use crate::formula::{ParsedFormula, Parser, Token, ptg_types};

pub(crate) fn check(formula: &ParsedFormula) -> Result<(), &'static str> {
    // A root reference operation compiled as a value gets PtgMemFunc.
    // The same operation passed as a reference to SUM has no wrapper.
    if formula.rgce.first() == Some(&(ptg_types::PTG_MEM_FUNC + 0x20)) {
        return Err("Excel does not accept a wrapped reference operator in a rule formula");
    }
    if !formula.rgcb.is_empty()
        && Parser::with_base_cell_and_extra(
            &formula.rgce,
            &formula.rgcb,
            0,
            0,
            crate::raw::Limits::DEFAULT,
        )
        .parse()
        .is_ok_and(|tokens| {
            tokens
                .iter()
                .any(|token| matches!(token, Token::Array { .. }))
        })
    {
        return Err("Excel does not accept an array constant in this rule formula");
    }
    Ok(())
}
