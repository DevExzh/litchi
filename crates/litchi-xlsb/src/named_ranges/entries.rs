//! Defined names as a workbook stores them, with rendered formulas.

use crate::formula::{Compiler, Parser};
use crate::package::error::{Error, Result};
use crate::package::formula::Context;
use crate::raw::{Limits, Records, kind};

// In [MS-XLSB] BrtName, Excel's two formula binding records share
// fFutureFunction, fProc and fHidden.
const HIDDEN_FUTURE_PROC: u32 = (1 << 17) | (1 << 3) | 1;
const FUNCTION_BINDING: u32 = HIDDEN_FUTURE_PROC | (1 << 1); // fFunc
const PARAMETER_BINDING: u32 = HIDDEN_FUTURE_PROC | (1 << 4); // fCalcExp

/// One defined name of a workbook: its scope and its formula as text.
///
/// ```
/// use litchi_xlsb::builder::{self, Builder};
/// use litchi_xlsb::named_ranges::{Definition, area3d_formula};
///
/// let mut builder = Builder::new();
/// builder.add_worksheet(builder::Worksheet::new("Data"));
/// builder.add_named_range(
///     Definition::new("Totals".to_owned(), None)
///         .with_formula(area3d_formula(0, 0, 4, 1, 1)?),
/// );
/// let package = builder.build()?;
/// let names = package.workbook()?.defined_name_entries()?;
/// assert_eq!(names[0].name, "Totals");
/// assert_eq!(names[0].formula.as_deref(), Some("Data!$B$1:$B$5"));
/// # Ok::<(), Box<dyn std::error::Error>>(())
/// ```
#[derive(Debug, Clone, PartialEq, Eq)]
#[non_exhaustive]
pub struct Entry {
    /// The defined name.
    pub name: String,
    /// The complete-catalog position of the scope sheet; `None` for
    /// workbook scope.
    pub scope: Option<usize>,
    /// The comment stored with the definition.
    pub comment: Option<String>,
    /// Whether this is an Excel built-in name.
    pub built_in: bool,
    /// Whether this record supplies a BIFF12 name index for a future function
    /// or LET/LAMBDA parameter that SpreadsheetML spells inline in a formula.
    pub formula_binding: bool,
    /// Whether the name is hidden.
    pub hidden: bool,
    /// The formula as text without a leading `=`, when the name has one that
    /// renders against the workbook's sheet and name tables.
    pub formula: Option<String>,
    pub(crate) dependencies: Vec<usize>,
}

/// Read every `BrtName` record of a workbook stream in record order.
pub(crate) fn read(stream: &[u8], context: &Context, limits: Limits) -> Result<Vec<Entry>> {
    let mut entries = Vec::new();
    // The catalog already retained these repairs. Re-reading a name must not
    // promote the same producer deviation to a hard error or count it twice.
    let mut report = crate::ToleranceReport::default();
    for record in Records::new(stream, limits) {
        let record = record?;
        if record.kind() != kind::NAME {
            continue;
        }
        let (definition, comment, flags) = super::codec::details(
            record.payload(),
            u32::try_from(entries.len()).unwrap_or(u32::MAX),
            crate::leniency::Tolerance::recording(&mut report),
            limits,
        )?;
        let scope = definition
            .sheet_id
            .map(|id| {
                usize::try_from(id)
                    .map_err(|_error| Error::InvalidFormat("name scope exceeds this platform"))
            })
            .transpose()?;
        // [MS-XLSB] BrtName and Ftab. Excel writes the parameter form with
        // fCalcExp in place of fFunc. Explicit declarations can use the same
        // prefixes, so identify the binding by its record and formula too.
        let name_error = [
            crate::formula::ptg_types::PTG_ERR,
            litchi_sheet::formula::ErrorValue::Name.code(),
        ];
        let formula_binding = scope.is_none()
            && comment.is_none()
            && definition.formula.as_deref() == Some(name_error.as_slice())
            && match flags {
                FUNCTION_BINDING => definition.name.starts_with("_xlfn."),
                PARAMETER_BINDING => {
                    definition.name.starts_with("_xlpm.") || definition.name.starts_with("_xlop.")
                },
                _ => false,
            };
        let mut dependencies = Vec::new();
        let formula = definition.formula.as_deref().and_then(|rgce| {
            let tokens = Parser::new(rgce, limits).parse().ok()?;
            dependencies.extend(
                tokens
                    .iter()
                    .filter_map(crate::formula::Token::name_ordinal),
            );
            let context = match scope {
                Some(sheet) => context.for_sheet(sheet),
                None => context.clone(),
            };
            Compiler::try_tokens_to_string_with_resolution(&tokens, &context).ok()
        });
        entries.try_reserve(1).map_err(|source| Error::Allocation {
            resource: "XLSB defined-name entries",
            source,
        })?;
        entries.push(Entry {
            dependencies,
            comment,
            built_in: flags & 0x20 != 0,
            formula_binding,
            name: definition.name,
            scope,
            hidden: definition.hidden,
            formula,
        });
    }
    Ok(entries)
}
