//! Compiling formula text against the link tables `builder::Builder`
//! writes, so callers can check a formula before staging it and compile
//! defined-name formulas the builder takes as tokens.

use std::cell::RefCell;

use super::super::{ParsedFormula, Result};
use super::compiler::Compiler;
use super::model::{CompilationContext, FormulaEncoding};
use litchi_sheet::formula::classes::Slot;

/// The worksheet names and defined names a builder workbook will hold.
///
/// Worksheet `i` resolves to external-sheet entry `i + 2`, as the builder
/// lays out its EXTERNSHEET table, so tokens compiled here stay valid in
/// the built package.
#[derive(Debug, Clone, Default, PartialEq, Eq)]
pub struct BuilderContext {
    worksheet_names: Vec<String>,
    defined_names: litchi_sheet::names::NameTable,
}

impl BuilderContext {
    /// A context of the given worksheets, in workbook order.
    #[must_use]
    pub fn new(worksheet_names: Vec<String>) -> Self {
        Self {
            worksheet_names,
            defined_names: Default::default(),
        }
    }

    /// Declares a defined name in the order the builder receives it;
    /// `sheet` is the zero-based sheet of a sheet-scoped name.
    pub fn add_defined_name(&mut self, name: impl Into<String>, sheet: Option<u32>) {
        let binding = litchi_sheet::names::NameBinding::from_xml(
            self.defined_names.entries().len(),
            litchi_sheet::names::NameScope::from_sheet(sheet.map(|i| i as usize)),
            &name.into(),
        );
        self.add_name_binding(binding);
    }

    /// Add the next declaration with its native built-in identity.
    pub fn add_name_binding(&mut self, binding: litchi_sheet::names::NameBinding) {
        self.defined_names.push_binding(binding);
    }

    /// Give an indexed declaration a compiler-only spelling. This lets an
    /// indexed source formula select a shadowed workbook name on any sheet.
    pub fn bind_indexed_operand(&mut self, spelling: &str, ordinal: usize) -> bool {
        self.defined_names.bind_indexed_operand(spelling, ordinal)
    }

    /// Indexed declarations used by both dependency analysis and token compilation.
    pub fn name_bindings(&self) -> &litchi_sheet::names::NameTable {
        &self.defined_names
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
        self.compile_at(formula, current_sheet, None)
    }

    /// Compile an expression using the same name table for cell formulas
    /// and rule operands anchored at the first validation or CF range.
    pub fn compile_at(
        &self,
        formula: &str,
        current_sheet: u32,
        origin: Option<(u32, u32)>,
    ) -> Result<ParsedFormula> {
        self.compile_in(formula, current_sheet, origin, Slot::root(false, false))
    }

    /// Compile using the operand class expected by a cell, name or rule.
    /// An origin encodes references relative to the first target.
    ///
    /// # Errors
    /// Returns the same resolution and formula errors as [`Self::compile`].
    pub fn compile_in(
        &self,
        formula: &str,
        current_sheet: u32,
        origin: Option<(u32, u32)>,
        root: Slot,
    ) -> Result<ParsedFormula> {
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
        let parsed = match origin {
            Some((row, col)) => Compiler::compile_rule(formula, row, col, Some(&context), root)?,
            None => Compiler::compile_with_encoding(
                formula,
                FormulaEncoding::Cell,
                Some(&context),
                root,
            )?,
        };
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
        // Whole-column areas and grouped unions keep their sheet qualifiers.
        assert!(context.compile("Data!$J$1:$J$1048576", 0).is_ok());
        assert!(context.compile("(Data!$A$1:$A$2,Data!$B$1)", 0).is_ok());
        assert_eq!(
            context
                .compile("Data!A1:Data!B2 'Data'!B2:'Data'!C2", 0)
                .unwrap(),
            context.compile("Data!A1:B2 Data!B2:C2", 0).unwrap()
        );
        assert!(context.compile("Data!A1:Calc!B2", 0).is_err());
        assert!(context.compile("Missing!A1", 0).is_err());
        assert!(context.compile("SUM(Data:Calc!A1)", 0).is_err());
    }
}

#[test]
fn spaced_calls_preserve_names_and_intersections() {
    let mut context = BuilderContext::new(vec!["Data".to_string()]);
    context.add_defined_name("Revenue", None);
    assert!(context.compile("Revenue (A1)", 0).is_ok());
    assert!(context.compile("B1 (A1)", 0).is_ok());
    for name in ["XLOOKUP", "_xlfn.XLOOKUP"] {
        let text = format!("{name} (1,A1:A2,B1:B2)");
        let error = context.compile(&text, 0).unwrap_err();
        assert!(
            matches!(error,crate::package::PackageError::UnsupportedFunction(ref spelling) if spelling==name),
            "{error}"
        );
    }
}
