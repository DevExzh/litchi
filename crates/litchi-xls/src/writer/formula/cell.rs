//! The tokens of cell formulas.

use super::{Error, FormulaTokenizer, numbers};
use crate::formula_expr::same_sheet;

impl FormulaTokenizer {
    /// Compile a cell formula with the operand classes Excel needs. The
    /// tokens of [`tokenize`](Self::tokenize) carry no classes, and Excel
    /// calculates `#VALUE!` from them.
    pub(crate) fn compile_cell(&self, formula: &str) -> Result<Vec<u8>, Error> {
        self.compile(formula, None)
    }

    /// Compile a shared formula, whose relative references are offsets from
    /// `anchor`.
    pub(crate) fn compile_shared(
        &self,
        formula: &str,
        anchor: (u32, u32),
    ) -> Result<Vec<u8>, Error> {
        self.compile(formula, Some(anchor))
    }

    fn compile(&self, formula: &str, anchor: Option<(u32, u32)>) -> Result<Vec<u8>, Error> {
        let formula = formula.trim();
        if formula.is_empty() {
            return Ok(Vec::new());
        }
        numbers::check(formula)?;
        same_sheet::compile_cell(formula, anchor).map_err(|error| {
            // The tokenizer names more causes.
            self.parse(formula).err().unwrap_or(error)
        })
    }

    pub(crate) fn compile_edit(formula: &str) -> Result<litchi_sheet::formula::Expr, Error> {
        numbers::check(formula)?;
        same_sheet::parse(formula.trim())
    }

    /// What earlier versions stored for a cell formula: every reference by
    /// reference, which Excel cannot use as a value.
    fn superseded_tokens(&self, formula: &str) -> Option<Vec<u8>> {
        let mut output = self.parse(formula).ok()?;
        if output.ends_in_reference_operator() {
            let [lo, hi] = u16::try_from(output.bytes.len()).ok()?.to_le_bytes();
            output.bytes.splice(..0, [0x49, lo, hi]);
        }
        output.flush().ok()?;
        Some(output.bytes)
    }
}

/// Whether `tokens` are the ones an earlier version stored for `formula`,
/// and Excel needs others.
pub(crate) fn needs_repair(formula: &str, tokens: &[u8]) -> bool {
    let tokenizer = FormulaTokenizer::new();
    tokenizer.superseded_tokens(formula).as_deref() == Some(tokens)
        && tokenizer
            .compile_cell(formula)
            .is_ok_and(|current| current != tokens)
}

#[test]
fn a_formula_reads_its_operands_as_values() {
    let tokenizer = FormulaTokenizer::new();
    let a1 = [0x44, 0, 0, 0, 0xc0];
    let b1 = [0x44, 0, 0, 1, 0xc0];
    for (formula, expected) in [
        ("A1", a1.to_vec()),
        ("A1+B1", [&a1[..], &b1, &[0x03]].concat()),
        ("A1%", [&a1[..], &[0x14]].concat()),
        ("-A1%", [&a1[..], &[0x13, 0x14]].concat()),
        ("-(A1%)", [&a1[..], &[0x14, 0x15, 0x13]].concat()),
        ("--1%%", vec![0x1e, 1, 0, 0x13, 0x13, 0x14, 0x14]),
        ("LEN(A1)", [&a1[..], &[0x41, 32, 0]].concat()),
        (
            "SUM(A1:B2)",
            [&[0x25, 0, 0, 1, 0, 0, 0xc0, 1, 0xc0][..], &[0x42, 1, 4, 0]].concat(),
        ),
        ("SUM(A:A)", {
            let area = [0x25, 0, 0, 0xff, 0xff, 0, 0x40, 0, 0x40];
            [&area[..], &[0x42, 1, 4, 0]].concat()
        }),
    ] {
        assert_eq!(
            tokenizer.compile_cell(formula).unwrap(),
            expected,
            "{formula}"
        );
    }
}

#[test]
fn only_the_tokens_of_earlier_versions_need_a_repair() {
    let old = [0x24, 0, 0, 0, 0xc0, 0x24, 0, 0, 1, 0xc0, 0x03];
    assert!(needs_repair("A1+B1", &old));
    assert!(!needs_repair("A1+B2", &old));
    let current = FormulaTokenizer::new().compile_cell("A1+B1").unwrap();
    assert!(!needs_repair("A1+B1", &current));
    assert!(!needs_repair("1+2", &[0x1e, 1, 0, 0x1e, 2, 0, 0x03]));
}
