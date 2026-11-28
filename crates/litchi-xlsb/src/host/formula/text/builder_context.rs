//! Compiling formula text against the link tables `builder::Builder`
//! writes, so callers can check a formula before staging it and compile
//! defined-name formulas the builder takes as tokens.

use std::cell::RefCell;

use super::super::{ParsedFormula, Result};
use super::compiler::Compiler;
use super::model::{CompilationContext, DefinedName};

/// The worksheet names and defined names a builder workbook will hold.
///
/// Worksheet `i` resolves to external-sheet entry `i + 2`, as the builder
/// lays out its EXTERNSHEET table, so tokens compiled here stay valid in
/// the built package.
#[derive(Debug, Clone, Default, PartialEq, Eq)]
pub struct BuilderContext {
    worksheet_names: Vec<String>,
    defined_names: Vec<DefinedName>,
}

impl BuilderContext {
    /// A context of the given worksheets, in workbook order.
    #[must_use]
    pub fn new(worksheet_names: Vec<String>) -> Self {
        Self {
            worksheet_names,
            defined_names: Vec::new(),
        }
    }

    /// Declares a defined name in the order the builder receives it;
    /// `sheet` is the zero-based sheet of a sheet-scoped name.
    pub fn add_defined_name(&mut self, name: impl Into<String>, sheet: Option<u32>) {
        self.defined_names.push(DefinedName {
            name: name.into(),
            sheet_id: sheet,
        });
    }

    /// Compiles a cell formula as the builder compiles it on sheet
    /// `current_sheet`.
    ///
    /// # Errors
    ///
    /// The compiler's error for text it cannot encode, and
    /// [`Error::UnsupportedFeature`](crate::package::error::Error) for a
    /// sheet-span reference whose external-sheet entry the builder assigns
    /// only while building.
    pub fn compile(&self, formula: &str, current_sheet: u32) -> Result<ParsedFormula> {
        let ranges = RefCell::new(Vec::new());
        let context = CompilationContext {
            worksheet_names: &self.worksheet_names,
            defined_names: &self.defined_names,
            tables: &[],
            supporting_links: &[],
            external_sheets: &[],
            external_books: &[],
            sheet_ranges: &ranges,
            current_sheet,
        };
        let parsed = Compiler::compile_with_context(formula, &context)?;
        if !ranges.borrow().is_empty() {
            return Err(crate::package::error::Error::UnsupportedFeature(
                "sheet-span references in builder-context formulas",
            ));
        }
        Ok(parsed)
    }
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn sheet_references_use_builder_external_sheet_entries() {
        let mut context = BuilderContext::new(vec!["Data".to_owned(), "Calc".to_owned()]);
        context.add_defined_name("Total", None);
        let parsed = context.compile("Calc!A1+Total", 0).unwrap();
        // PtgRef3d with ixti 3 (sheet 1 + 2).
        assert_eq!(parsed.rgce[0] & 0x1F, 0x1A);
        assert_eq!(u16::from_le_bytes([parsed.rgce[1], parsed.rgce[2]]), 3);
        for text in ["Data!$J$1:$J$1048576", "(Data!$A$1:$A$1048576,Data!$A$1:$XFD$1)", "Data!$A$1:$A$1048576,Data!$A$1:$XFD$1"] {
            eprintln!("{text}: {:?}", context.compile(text, 0).map(|p| p.rgce));
        }
        assert!(context.compile("Missing!A1", 0).is_err());
        assert!(context.compile("SUM(Data:Calc!A1)", 0).is_err());
    }
}
