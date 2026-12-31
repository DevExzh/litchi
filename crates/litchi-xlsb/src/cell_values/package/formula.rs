//! Compare the same cell spelling that the workbook reader exposes.

use super::CellFormula;
use crate::formula::{Compiler, Parser, Token};

impl super::Edit {
    /// Clear only arrays and what-if tables covered by the selection, keeping formats.
    /// Call this before assigning values or deleting cells in the same edit.
    ///
    /// # Errors
    /// Refuses the entire selection if a result range is incomplete or inconsistent.
    pub fn clear_result_groups(
        &mut self,
        cells: &mut dyn Iterator<Item = super::Result<super::Reference>>,
    ) -> super::Result<()> {
        self.raw_mut()?.clear_result_groups(cells)
    }

    /// Change the input references of an existing what-if table. Supply
    /// the complete output rectangle in row-major order. Omit the unused
    /// input of a one-variable table. Excel recalculates on opening.
    ///
    /// # Errors
    /// Refuses partial selections, a different table orientation or an
    /// input inside the table or its headings.
    pub fn set_table_inputs(
        &mut self,
        outputs: &mut dyn Iterator<Item = super::Reference>,
        row: Option<super::Reference>,
        column: Option<super::Reference>,
    ) -> super::Result<bool> {
        self.raw_mut()?.set_table_inputs(outputs, row, column)
    }

    /// Replace the expression of an existing array and return its complete result range.
    ///
    /// # Errors
    /// Refuses an invalid expression or a cell outside an existing array.
    pub fn replace_array_formula(
        &mut self,
        at: super::Reference,
        text: &str,
    ) -> super::Result<crate::formula::Range> {
        let parsed = crate::package::formula::text::Compiler::compile_array(text, None)?;
        let compiled = CellFormula::new(2, parsed.rgce, parsed.rgcb, self.base.raw_limits_value())?;
        self.raw_mut()?.replace_array(at, text, compiled)
    }
}

impl CellFormula {
    pub(in crate::cell_values) fn matches(
        &self,
        compiled: &Self,
        text: &str,
        limits: crate::raw::Limits,
    ) -> bool {
        (self.tokens() == compiled.tokens() && self.ancillary() == compiled.ancillary())
            || matches_display(self, compiled, text.trim_start_matches('='), limits)
    }
}

pub(super) fn matches_display(
    stored: &CellFormula,
    compiled: &CellFormula,
    expression: &str,
    limits: crate::raw::Limits,
) -> bool {
    // The renderer adds grouping to binary operations. Preserve the original
    // spelling on disk unless it has incorrect operand classes or jumps.
    let mut parser = Parser::with_extra(stored.tokens(), stored.ancillary(), limits);
    let Ok(tokens) = parser.parse_spanned() else {
        return false;
    };
    if parser.legacy_jumps {
        return false;
    }
    let mut classes = Vec::new();
    let mut display = Vec::with_capacity(tokens.len());
    for (token, span) in tokens {
        if let Some(class) = operand_class(&token, stored.tokens()[span.start]) {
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

#[cfg(test)]
mod tests {
    use super::*;
    use crate::builder::{Builder, Worksheet};
    use crate::cell_values::Reference;
    use crate::package::formula::text::Compiler as Encode;
    use crate::raw::Limits;

    // Change just the jump offsets so class differences cannot mask a
    // missed repair. IF already used Excel's convention.
    fn legacy(bytes: &mut [u8]) {
        for (token, span) in Parser::new(bytes, Limits::DEFAULT).parse_spanned().unwrap() {
            let Token::Attribute(attribute) = token else {
                continue;
            };
            match attribute {
                4 => {
                    let table = &mut bytes[span.start + 4..span.end];
                    let size = u16::try_from(table.len()).unwrap();
                    for entry in table[2..].as_chunks_mut::<2>().0 {
                        *entry = (u16::from_le_bytes(*entry) - size).to_le_bytes();
                    }
                },
                0x80 => bytes[span.start + 2] += 4,
                _ => {},
            }
        }
    }

    #[test]
    fn nested_branch_offsets_are_read_and_repaired_per_call() {
        let formulas = [
            "CHOOSE(1,1,2,CHOOSE(1,3,4,5))",
            "CHOOSE(1,1,2,CHOOSE(1,3,4,CHOOSE(1,5,6,7)))",
            "CHOOSE(1,CHOOSE(1,3,4,5),2,CHOOSE(1,3,4,5))",
            "IF(1,2,IF(1,3,IF(1,4,5)))",
            "IFERROR(1,IFERROR(2,IFERROR(3,4)))",
            "IFERROR(1,CHOOSE(2,3,IF(1,4,5)))",
        ];
        for old in [false, true] {
            let mut sheet = Worksheet::new("Sheet1");
            for (row, text) in (0..).zip(formulas) {
                let mut formula = Encode::compile(text).unwrap();
                if old {
                    legacy(&mut formula.rgce);
                }
                let tokens = Parser::new(&formula.rgce, Limits::DEFAULT).parse().unwrap();
                assert_eq!(Compiler::try_tokens_to_string(&tokens).unwrap(), text);
                sheet.set_cell_formula_binary(row, 0, 1.0.into(), formula, false, 0);
            }
            let mut builder = Builder::new();
            builder.add_worksheet(sheet);
            let package = builder.build().unwrap();
            let mut edit = package
                .edit_cell_values(0)
                .unwrap()
                .resolve()
                .unwrap()
                .unwrap();
            for (row, text) in (0..).zip(formulas) {
                let cell = Reference::new(row, 0).unwrap();
                let repair = old && !text.starts_with("IF(");
                assert_eq!(edit.set_formula_text(cell, text).unwrap(), repair, "{text}");
                assert!(!edit.set_formula_text(cell, text).unwrap());
            }
            assert_eq!(edit.commit().unwrap().patch().is_noop(), !old);
        }
    }

    #[test]
    fn choose_must_target_its_own_branches() {
        let mut bytes = Encode::compile("CHOOSE(1,1,2,3)").unwrap().rgce;
        // The next choice starts immediately after the GoTo.
        bytes[9] = 11;
        assert!(Parser::new(&bytes, Limits::DEFAULT).parse().is_err());
        bytes[9] = 15;
        bytes[11] -= 8; // only this entry uses the old origin
        assert!(Parser::new(&bytes, Limits::DEFAULT).parse().is_err());
        bytes[11] += 8;
        let index = bytes.len() - 2;
        bytes[index] = 4; // SUM with the same argument count
        assert!(Parser::new(&bytes, Limits::DEFAULT).parse().is_err());
    }
}
