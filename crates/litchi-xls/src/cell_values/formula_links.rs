//! Bind cell operands only when the standalone tokenizer needs workbook tables.

use super::{Edit, MAX_FORMULA_TOKEN_BYTES};
use crate::error::{Error, Result};
use crate::sheet_features::edit::CellLinks;

impl Edit {
    pub(super) fn compile_formula(
        &self,
        sheet: usize,
        expression: &str,
    ) -> Result<(Vec<u8>, Option<Box<CellLinks>>)> {
        let expr = crate::writer::FormulaTokenizer::compile_edit(expression)?;
        match crate::formula_expr::same_sheet::standalone(&expr, None) {
            Ok(tokens) if tokens.is_empty() || tokens.len() > MAX_FORMULA_TOKEN_BYTES => {
                Err(Error::InvalidFormula(
                    "the formula token length exceeds the BIFF8 record limit".into(),
                ))
            },
            Ok(tokens) => Ok((tokens, None)),

            Err(_) => {
                let (tokens, links) = CellLinks::compile(
                    self.formula_links.as_deref(),
                    &self.source.inner.workbook_stream,
                    self.source.inner.sheets[sheet].workbook_index,
                    expr,
                )?;
                Ok((tokens, Some(links)))
            },
        }
    }
}
