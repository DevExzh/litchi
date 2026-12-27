//! Public formula-text compiler facade implementation.

use super::super::{Error, ParsedFormula, Result};
use super::model::{CompilationContext, FormulaEncoding};
use litchi_sheet::formula::classes::Slot;

/// Compiles standards-defined Excel formula text to XLSB RPN tokens.
///
/// The compiler supports literals, A1 references and ranges, parentheses,
/// arithmetic/comparison/concatenation operators, percent, and the built-in
/// non-macro built-in functions from [MS-XLSB]'s `Ftab` table, and typed array
/// constants. Unsupported constructs return an error; they are never replaced
/// by a cached value.
pub struct Compiler<'a> {
    pub(super) input: &'a str,
    pub(super) offset: usize,
    pub(super) context: Option<&'a CompilationContext<'a>>,
}

impl<'a> Compiler<'a> {
    pub fn compile(formula: &'a str) -> Result<ParsedFormula> {
        Self::compile_with_encoding(
            formula,
            FormulaEncoding::Cell,
            None,
            Slot::root(false, false),
        )
    }

    pub(crate) fn compile_with_context(
        formula: &'a str,
        context: &'a CompilationContext<'a>,
    ) -> Result<ParsedFormula> {
        Self::compile_with_encoding(
            formula,
            FormulaEncoding::Cell,
            Some(context),
            Slot::root(false, false),
        )
    }

    /// Compile a shared formula, encoding relative A1 references as
    /// `PtgRefN`/`PtgAreaN` offsets from the first cell in the shared range.
    pub fn compile_shared(formula: &'a str, base_row: u32, base_col: u32) -> Result<ParsedFormula> {
        Self::compile_shared_with_optional_context(formula, base_row, base_col, None)
    }

    pub(crate) fn compile_shared_with_context(
        formula: &'a str,
        base_row: u32,
        base_col: u32,
        context: &'a CompilationContext<'a>,
    ) -> Result<ParsedFormula> {
        Self::compile_shared_with_optional_context(formula, base_row, base_col, Some(context))
    }

    fn compile_shared_with_optional_context(
        formula: &'a str,
        base_row: u32,
        base_col: u32,
        context: Option<&'a CompilationContext<'a>>,
    ) -> Result<ParsedFormula> {
        if base_row >= 1_048_576 || base_col >= 16_384 {
            return Err(Error::InvalidCellReference("shared formula base (, )"));
        }
        Self::compile_with_encoding(
            formula,
            FormulaEncoding::Offset {
                base_row,
                base_col,
                shared: true,
            },
            context,
            Slot::root(false, false),
        )
    }

    pub(crate) fn compile_array(
        formula: &'a str,
        context: Option<&'a CompilationContext<'a>>,
    ) -> Result<ParsedFormula> {
        Self::compile_with_encoding(
            formula,
            FormulaEncoding::Cell,
            context,
            Slot::root(false, true),
        )
    }

    /// Validation operands use offsets from the first target, but unlike
    /// shared cell formulas they can contain array constants.
    pub(crate) fn compile_rule(
        formula: &'a str,
        base_row: u32,
        base_col: u32,
        context: Option<&'a CompilationContext<'a>>,
        root: Slot,
    ) -> Result<ParsedFormula> {
        Self::compile_with_encoding(
            formula,
            FormulaEncoding::Offset {
                base_row,
                base_col,
                shared: false,
            },
            context,
            root,
        )
    }

    pub(super) fn compile_with_encoding(
        formula: &'a str,
        encoding: FormulaEncoding,
        context: Option<&'a CompilationContext<'a>>,
        root: Slot,
    ) -> Result<ParsedFormula> {
        let input = formula.strip_prefix('=').unwrap_or(formula).trim();
        if input.is_empty() {
            return Err(Error::InvalidFormula("formula expression is empty"));
        }
        let mut compiler = Self {
            input,
            offset: 0,
            context,
        };
        if let Some(formula) = compiler.compile_rpn(encoding, false, root)? {
            return Ok(formula);
        }
        // The reader groups each operation for display. Near the wire limit
        // these extra PtgParen tokens alone can prevent replay.
        if input.contains('(') {
            compiler.offset = 0;
            if let Some(formula) = compiler.compile_rpn(encoding, true, root)? {
                return Ok(formula);
            }
        }
        Err(Error::InvalidFormula(
            "formula exceeds the XLSB token limit",
        ))
    }
}

#[test]
fn powers_associate_left_and_signs_bind_before_percent() {
    for (text, expected) in [
        (
            "2^3^2",
            &[0x1e, 2, 0, 0x1e, 3, 0, 0x07, 0x1e, 2, 0, 0x07][..],
        ),
        (
            "2^(3^2)",
            &[0x1e, 2, 0, 0x1e, 3, 0, 0x1e, 2, 0, 0x07, 0x15, 0x07],
        ),
        (
            "2^-3^2",
            &[0x1e, 2, 0, 0x1e, 3, 0, 0x13, 0x07, 0x1e, 2, 0, 0x07],
        ),
        ("-2%^2", &[0x1e, 2, 0, 0x13, 0x14, 0x1e, 2, 0, 0x07]),
        ("-(2%)", &[0x1e, 2, 0, 0x14, 0x15, 0x13]),
    ] {
        assert_eq!(Compiler::compile(text).unwrap().rgce, expected, "{text}");
        assert_eq!(
            Compiler::compile_shared(text, 0, 0).unwrap().rgce,
            expected,
            "{text}"
        );
    }
}

#[test]
fn deep_formulas_are_limited_by_the_encoded_length() {
    for (prefix, suffix, token_bytes) in [
        ("(", ")", 1),
        ("SUM(", ")", 4),
        ("-", "", 1),
        ("", "%", 1),
        ("1+", "", 4),
    ] {
        let formula = |n| format!("{}1{}", prefix.repeat(n), suffix.repeat(n));
        assert_eq!(
            Compiler::compile(&formula(4000)).unwrap().rgce.len(),
            3 + token_bytes * 4000
        );
        assert!(matches!(
            Compiler::compile(&formula(100_000)),
            Err(Error::InvalidFormula(_))
        ));
    }
}

#[test]
fn displayed_grouping_still_fits_the_original_token_budget() {
    use crate::formula::{Compiler as Display, Parser};

    for text in [
        "1+".repeat(4000) + "1",
        "-".repeat(9000) + "1",
        "1".to_owned() + &"%".repeat(9000),
    ] {
        let original = Compiler::compile(&text).unwrap();
        let tokens = Parser::new(&original.rgce, crate::raw::Limits::DEFAULT)
            .parse()
            .unwrap();
        let rendered = Display::try_tokens_to_string(&tokens).unwrap();
        assert_eq!(Compiler::compile(&rendered).unwrap(), original);
    }
}
