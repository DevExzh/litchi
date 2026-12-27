//! Compare the same cell spelling that the workbook reader exposes.

use super::CellFormula;
use crate::formula::{Compiler, Parser, Token};

pub(super) fn matches_display(
    stored: &CellFormula,
    compiled: &CellFormula,
    expression: &str,
    limits: crate::raw::Limits,
) -> bool {
    // The renderer adds grouping to binary operations. Preserve the original
    // spelling on disk unless it has incorrect operand classes or jumps.
    let Ok(tokens) =
        Parser::with_extra(stored.tokens(), stored.ancillary(), limits).parse_spanned()
    else {
        return false;
    };
    let mut classes = Vec::new();
    let mut display = Vec::with_capacity(tokens.len());
    for (token, span) in tokens {
        let bytes = &stored.tokens()[span.clone()];
        if let Token::Attribute(selector) = token {
            // Older writers pointed IFERROR past the GoTo and counted
            // CHOOSE offsets from the end of the jump table.
            let tail = &stored.tokens()[span.start + 4..];
            match selector {
                0x80 => {
                    let offset = usize::from(u16::from_le_bytes([bytes[2], bytes[3]]));
                    if !tail
                        .get(offset..)
                        .is_some_and(|rest| rest.starts_with(&[0x19, 0x08]))
                    {
                        return false;
                    }
                },
                0x04 if !Parser::excel_choose(tail, bytes.len() - 4) => return false,
                _ => {},
            }
        }
        if let Some(class) = operand_class(&token, bytes[0]) {
            classes.push(class);
        }
        display.push(token);
    }
    Compiler::try_tokens_to_string(&display).is_ok_and(|text| text == expression)
        && Parser::with_extra(compiled.tokens(), compiled.ancillary(), limits)
            .parse_spanned()
            .is_ok_and(|tokens| {
                classes
                    .into_iter()
                    .eq(tokens.iter().filter_map(|(token, span)| {
                        operand_class(token, compiled.tokens()[span.start])
                    }))
            })
}

fn operand_class(token: &Token, byte: u8) -> Option<u8> {
    // Excel may encode a one-argument SUM as an unclassed attribute.
    // A deleted cell or range renders as the unclassed #REF! literal.
    if matches!(
        token,
        Token::Function {
            index: 4,
            arg_count: 1,
            ..
        } | Token::Memory { .. }
            | Token::ReferenceError { .. }
    ) {
        return None;
    }
    (byte >= 0x20).then_some(byte & 0x60)
}
