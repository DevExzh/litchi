//! Compare the same cell spelling that the workbook reader exposes.

use super::CellFormula;
use crate::formula::{Compiler, Parser};

pub(super) fn matches_display(
    stored: &CellFormula,
    expression: &str,
    limits: crate::raw::Limits,
) -> bool {
    // The renderer adds grouping to binary operations. Saving those
    // parentheses again would change both the tokens and the cached value.
    Parser::with_extra(stored.tokens(), stored.ancillary(), limits)
        .parse()
        .and_then(|tokens| Compiler::try_tokens_to_string(&tokens))
        .is_ok_and(|text| text == expression)
}
