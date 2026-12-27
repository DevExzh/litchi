//! Bind cell operands only when the standalone tokenizer needs workbook tables.

use super::{
    DiagnosticFingerprint, Edit, MAX_FORMULA_TOKEN_BYTES, PatchOperation, ReversibleOperation,
    patch_error, semantic_patch_limits,
};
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

// A token's ordinal must select the same name. In particular, an inverse
// may only drop appended links from the workbook that received them.
pub(super) fn operation(
    before: &[u8],
    after: &[u8],
    links: &CellLinks,
) -> Result<ReversibleOperation> {
    let (undo, value) = links.additions();
    let make = |remove: bool, bytes: &[u8]| {
        PatchOperation::new(
            semantic_patch_limits(),
            if remove {
                "formula.unbind"
            } else {
                "formula.bind"
            },
            "workbook/formula-links",
            [(
                "workbook".into(),
                DiagnosticFingerprint::of(bytes).as_hex().into(),
            )]
            .into(),
            value.clone(),
        )
        .map_err(patch_error)
    };
    Ok(ReversibleOperation::new(
        make(undo, before)?,
        make(!undo, after)?,
    ))
}

pub(super) fn stage(edit: &mut Edit, op: &PatchOperation) -> Result<()> {
    let bytes = &edit.source.inner.workbook_stream;
    if edit.formula_links.is_some()
        || op.target != "workbook/formula-links"
        || op
            .preconditions
            .get("workbook")
            .and_then(serde_json::Value::as_str)
            != Some(DiagnosticFingerprint::of(bytes).as_hex().as_str())
    {
        return Err(Error::PatchConflict {
            operation: "edit cells",
            reason: "the workbook for the formula links has changed",
        });
    }
    edit.formula_links = Some(CellLinks::restore(
        bytes,
        op.op == "formula.unbind",
        &op.value,
    )?);
    Ok(())
}
