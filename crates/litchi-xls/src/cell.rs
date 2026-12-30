//! Cell representation for XLS files

use crate::formula::{
    FormulaContext, Rendered, SharedRendering, ptg_exp_anchor, render_cell_result,
};
use crate::formula_metadata::Metadata;
use crate::formula_metadata::array::Owner as ArrayFormula;
use crate::number_format::Formatting;
use crate::records::{BoolErrValue, CellRecord, FormulaValue, MeasuredCell, ScalarValue};
use crate::utils;
use litchi_core::sheet::{Cell as CellTrait, CellValue};
use std::sync::{Arc, OnceLock};

pub(crate) fn error_text(code: u8) -> String {
    match code {
        0x00 => "#NULL!".into(),
        0x07 => "#DIV/0!".into(),
        0x0f => "#VALUE!".into(),
        0x17 => "#REF!".into(),
        0x1d => "#NAME?".into(),
        0x24 => "#NUM!".into(),
        0x2a => "#N/A".into(),
        _ => format!("Error {code}"),
    }
}

/// The infallibly decoded, fixed-width cells in a worksheet. Strings keep
/// their original SST index, even when the index is outside the table.
/// Formula and inline string records stay in the ordinary cell store.
#[derive(Clone, Copy)]
pub(crate) enum Scalar {
    Blank(u16, u16, u16),
    Number(u16, u16, u16, f64, bool),
    Shared(u16, u16, u16, u32),
}

impl Scalar {
    pub(crate) fn from_value(
        MeasuredCell { row, col, xf_index }: MeasuredCell,
        value: ScalarValue,
        formatting: &Formatting,
    ) -> Self {
        match value {
            ScalarValue::Blank => Self::Blank(row, col, xf_index),
            ScalarValue::Rk(value) | ScalarValue::Number(value) => Self::Number(
                row,
                col,
                xf_index,
                value,
                is_date(value, xf_index, Some(formatting)),
            ),
            ScalarValue::Shared(index) => Self::Shared(row, col, xf_index, index),
        }
    }

    pub(crate) fn position(&self) -> (u32, u32) {
        let (row, col) = match *self {
            Self::Blank(row, col, ..) | Self::Number(row, col, ..) | Self::Shared(row, col, ..) => {
                (row, col)
            },
        };
        (row.into(), col.into())
    }

    // At the scalar record site the variant is known. Inlining avoids
    // materializing a temporary Cell for each number or blank.
    #[inline(always)]
    pub(crate) fn decode(self, strings: &[String]) -> Cell {
        let (row, col) = self.position();
        let (xf_index, value, shared_string_index) = match self {
            Self::Blank(_, _, xf) => (xf, CellValue::Empty, None),
            Self::Number(_, _, xf, value, date) => (
                xf,
                if date {
                    CellValue::DateTime(value)
                } else {
                    CellValue::Float(value)
                },
                None,
            ),
            Self::Shared(_, _, xf, index) => (xf, shared_value(strings, index), Some(index)),
        };
        Cell {
            row,
            col,
            value,
            xf_index,
            shared_string_index,
            formula: None,
        }
    }
}

fn shared_value(strings: &[String], index: u32) -> CellValue {
    strings
        .get(index as usize)
        .map(|value| CellValue::String(value.clone()))
        .unwrap_or_else(|| {
            CellValue::Error(format!(
                "Invalid SST index: {} (max: {})",
                index,
                strings.len()
            ))
        })
}

fn is_date(serial: f64, xf: u16, formatting: Option<&Formatting>) -> bool {
    serial.is_finite() && serial >= 0.0 && formatting.is_some_and(|table| table.is_date_time_xf(xf))
}

/// XLS cell implementation
#[derive(Clone)]
pub struct Cell {
    row: u32,
    col: u32,
    value: CellValue,
    /// Formula text, tokens and flags; most cells have none, so they share
    /// one allocation that a plain cell does not pay for.
    formula: Option<Box<FormulaParts>>,
    shared_string_index: Option<u32>,
    xf_index: u16,
}

/// The formula parts of a cell.
#[derive(Clone, Default)]
struct FormulaParts {
    text: OnceLock<Option<Rendered>>,
    bytes: Option<FormulaBytes>,
    metadata: Option<Metadata>,
}

/// Keep the five bytes of a PtgExp inline. Shared cells retain their
/// template independently of the workbook that supplied it.
#[derive(Clone)]
enum FormulaBytes {
    Tokens(Box<[u8]>, Option<Arc<FormulaContext>>),
    Short {
        bytes: [u8; 14],
        length: u8,
        context: Option<Arc<FormulaContext>>,
    },
    Link {
        bytes: [u8; 5],
        template: Option<Arc<SharedRendering>>,
    },
}

impl std::fmt::Debug for Cell {
    fn fmt(&self, formatter: &mut std::fmt::Formatter<'_>) -> std::fmt::Result {
        formatter
            .debug_struct("Cell")
            .field("row", &self.row)
            .field("col", &self.col)
            .field("value", &self.value)
            .field("formula", &self.formula_text())
            .field("formula_bytes", &self.formula_bytes())
            .field(
                "formula_metadata",
                &self
                    .formula
                    .as_ref()
                    .and_then(|parts| parts.metadata.as_ref()),
            )
            .field("shared_string_index", &self.shared_string_index)
            .field("xf_index", &self.xf_index)
            .finish()
    }
}

impl Cell {
    /// Zero-based row in the native BIFF grid.
    /// Generic [`litchi_core::sheet::Cell`] reads use one-based positions.
    #[must_use]
    pub fn row(&self) -> u32 {
        self.row
    }

    /// Zero-based column in the native BIFF grid.
    /// Generic [`litchi_core::sheet::Cell`] reads use one-based positions.
    #[must_use]
    pub fn column(&self) -> u32 {
        self.col
    }

    /// Create a new XLS cell
    #[must_use]
    pub fn new(row: u32, col: u32, value: CellValue) -> Self {
        Cell {
            row,
            col,
            value,
            formula: None,
            shared_string_index: None,
            xf_index: 0,
        }
    }

    /// A blank record with its stored format.
    pub(crate) fn blank(row: u16, col: u16, xf_index: u16) -> Self {
        let mut cell = Self::new(u32::from(row), u32::from(col), CellValue::Empty);
        cell.xf_index = xf_index;
        cell
    }

    /// Create a cell with formula
    #[must_use]
    pub fn with_formula(row: u32, col: u32, value: CellValue, formula: String) -> Self {
        Cell {
            row,
            col,
            value,
            formula: Some(Box::new(FormulaParts {
                text: OnceLock::from(Some(Rendered::literal(Arc::from(formula)))),
                ..FormulaParts::default()
            })),
            shared_string_index: None,
            xf_index: 0,
        }
    }

    /// Create cell from BIFF record
    #[must_use]
    pub fn from_record(record: &CellRecord, sst: Option<&[String]>) -> Option<Self> {
        Some(Self::from_record_with_formula_context(
            record, sst, None, None,
        ))
    }

    /// Decodes the cell the workbook reader keeps for one validated record.
    ///
    /// Every cell record kind decodes to exactly one cell: the conversion has
    /// no refusal and no side effect. The worksheet parser's validation-only
    /// mode relies on this to count a record it does not decode as the same
    /// one occupied position the decoding mode would have stored.
    pub(crate) fn from_record_with_formula_context(
        record: &CellRecord,
        sst: Option<&[String]>,
        formula_context: Option<&Arc<FormulaContext>>,
        formatting: Option<&Formatting>,
    ) -> Self {
        Self::from_owned_record(record.clone(), sst, formula_context, formatting)
    }

    /// The worksheet transfers ownership of its decoded record. Retain
    /// the original formula bytes and shared workbook context until a
    /// caller actually requests rendered text.
    pub(crate) fn from_owned_record(
        mut record: CellRecord,
        sst: Option<&[String]>,
        formula_context: Option<&Arc<FormulaContext>>,
        formatting: Option<&Formatting>,
    ) -> Self {
        let xf_index = record_xf_index(&record);
        let shared_string_index = match &record {
            CellRecord::LabelSst { sst_index, .. } => Some(*sst_index),
            _ => None,
        };
        let row = u32::from(record.row());
        let col = u32::from(record.col());
        let value = if let CellRecord::Label { value, .. }
        | CellRecord::Formula {
            value: FormulaValue::String(value),
            ..
        } = &mut record
        {
            CellValue::String(std::mem::take(value))
        } else if let CellRecord::LabelSst { sst_index, .. } = &record {
            if let Some(sst) = sst {
                shared_value(sst, *sst_index)
            } else {
                CellValue::Error("SST not available".to_owned())
            }
        } else {
            value_from_record(&record, formatting).expect("non-SST cell has a value")
        };

        let formula = match record {
            CellRecord::Formula {
                formula, metadata, ..
            } => {
                let bytes = match formula.as_slice().try_into() {
                    Ok(bytes) if ptg_exp_anchor(&formula).is_some() => FormulaBytes::Link {
                        bytes,
                        template: None,
                    },
                    _ if formula.len() <= 14 => {
                        let mut bytes = [0; 14];
                        bytes[..formula.len()].copy_from_slice(&formula);
                        FormulaBytes::Short {
                            bytes,
                            length: formula.len() as u8,
                            context: formula_context.cloned(),
                        }
                    },
                    _ => FormulaBytes::Tokens(formula.into_boxed_slice(), formula_context.cloned()),
                };
                Some(Box::new(FormulaParts {
                    text: OnceLock::new(),
                    bytes: Some(bytes),
                    metadata: Some(metadata),
                }))
            },
            _ => None,
        };

        Cell {
            row,
            col,
            value,
            formula,
            shared_string_index,
            xf_index,
        }
    }

    #[must_use]
    pub fn xf_index(&self) -> u16 {
        self.xf_index
    }

    /// Original SST index for a BIFF `LabelSst` cell.
    #[must_use]
    pub fn shared_string_index(&self) -> Option<u32> {
        self.shared_string_index
    }

    /// Formula text rendered from BIFF tokens, or supplied when constructed.
    ///
    /// Workbook-dependent formulas that require name or external-sheet tables
    /// return `None`; their original token stream remains available through
    /// [`Self::formula_bytes`].
    #[must_use]
    pub fn formula(&self) -> Option<&str> {
        self.formula_text().map(|text| &**text)
    }

    /// Original BIFF formula token stream for cells read from a workbook.
    #[must_use]
    pub fn formula_bytes(&self) -> Option<&[u8]> {
        Some(match self.formula.as_ref()?.bytes.as_ref()? {
            FormulaBytes::Tokens(bytes, _) => bytes,
            FormulaBytes::Short { bytes, length, .. } => &bytes[..usize::from(*length)],
            FormulaBytes::Link { bytes, .. } => bytes,
        })
    }

    /// A shared cell stores a link instead of its expression.
    pub(crate) fn expression_tokens(&self) -> Option<&[u8]> {
        match self.formula.as_ref()?.bytes.as_ref()? {
            FormulaBytes::Link {
                template: Some(shared),
                ..
            } => Some(&shared.tokens),
            _ => self.formula_bytes(),
        }
    }

    /// Typed BIFF8 calculation flags and application cache for a formula read
    /// from a workbook.
    #[must_use]
    pub fn formula_metadata(&self) -> Option<&Metadata> {
        self.formula.as_ref()?.metadata.as_ref()
    }

    /// BIFF8 Array owner covering this Formula cell, when present.
    ///
    /// Array formulas are represented as inert metadata. Litchi never executes
    /// the token stream or external content referenced by it.
    #[must_use]
    pub fn array_formula(&self) -> Option<&ArrayFormula> {
        self.formula_metadata()?.array_owner()
    }

    /// Whether the stored tokens describe a standalone worksheet formula
    /// that can be replayed without consulting the workbook tables.
    #[must_use]
    pub fn is_standalone_formula(&self) -> bool {
        !self.is_array_formula() && self.rendered_formula().is_some_and(|r| r.local)
    }

    /// Formula with native literal spelling and written grouping, without the leading equals sign.
    #[must_use]
    pub fn display_formula(&self) -> Option<&str> {
        self.rendered_formula().map(Rendered::display)
    }

    /// [`display_formula`](Self::display_formula) as shared text.
    #[must_use]
    pub fn display_formula_arc(&self) -> Option<Arc<str>> {
        self.rendered_formula().map(Rendered::display_arc)
    }

    /// Whether an earlier version of this library wrote the formula with
    /// operand classes that make Excel calculate `#VALUE!`. Writing the same
    /// formula again repairs the cell.
    #[must_use]
    pub fn formula_needs_repair(&self) -> bool {
        self.formula_bytes()
            .zip(self.display_formula())
            .is_some_and(|(tokens, text)| crate::writer::formula::needs_repair(text, tokens))
    }

    fn formula_text(&self) -> Option<&Arc<str>> {
        self.rendered_formula().map(Rendered::native)
    }

    pub(crate) fn rendered_formula(&self) -> Option<&Rendered> {
        let parts = self.formula.as_ref()?;
        parts
            .text
            .get_or_init(|| match parts.bytes.as_ref()? {
                FormulaBytes::Link { template, .. } => template
                    .as_ref()?
                    .render(u16::try_from(self.row).ok()?, u16::try_from(self.col).ok()?),
                FormulaBytes::Tokens(_, context) | FormulaBytes::Short { context, .. } => {
                    let pending = matches!(self.value, CellValue::Empty)
                        && parts
                            .metadata
                            .as_ref()
                            .is_some_and(Metadata::always_calculate);
                    render_cell_result(self.formula_bytes()?, context.as_deref(), pending)
                },
            })
            .as_ref()
    }

    /// Whether this cell participates in a structurally valid BIFF8 Array.
    #[must_use]
    pub fn is_array_formula(&self) -> bool {
        self.array_formula().is_some()
    }

    #[cfg(test)]
    fn formula_arc(&self) -> Option<Arc<str>> {
        self.formula_text().cloned()
    }

    pub(crate) fn set_shared_formula(&mut self, rendering: &Arc<SharedRendering>) {
        if let Some(parts) = self.formula.as_mut()
            && let Some(FormulaBytes::Link { template, .. }) = &mut parts.bytes
        {
            *template = Some(Arc::clone(rendering));
            parts.text = OnceLock::new();
        }
    }

    pub(crate) fn set_rendered_formula_arc(&mut self, formula: Option<Rendered>) {
        match (self.formula.as_mut(), formula) {
            (Some(parts), text) => parts.text = OnceLock::from(text),
            (None, None) => {},
            (None, Some(text)) => {
                self.formula = Some(Box::new(FormulaParts {
                    text: OnceLock::from(Some(text)),
                    ..FormulaParts::default()
                }));
            },
        }
    }

    /// Whether this cell was decoded from a BIFF `Formula` record, which is
    /// the only kind an Array owner can attach to.
    pub(crate) fn is_formula_record(&self) -> bool {
        self.formula_metadata().is_some()
    }

    pub(crate) fn set_array_formula(&mut self, owner: Arc<ArrayFormula>) -> bool {
        let Some(metadata) = self
            .formula
            .as_mut()
            .and_then(|parts| parts.metadata.as_mut())
        else {
            return false;
        };
        metadata.attach_array(owner);
        true
    }
}

fn record_xf_index(record: &CellRecord) -> u16 {
    match record {
        CellRecord::Blank { xf_index, .. }
        | CellRecord::Number { xf_index, .. }
        | CellRecord::Label { xf_index, .. }
        | CellRecord::BoolErr { xf_index, .. }
        | CellRecord::Rk { xf_index, .. }
        | CellRecord::LabelSst { xf_index, .. }
        | CellRecord::Formula { xf_index, .. } => *xf_index,
    }
}

/// Decodes a record's scalar value without allocating the full semantic cell.
/// LabelSst records are excluded because their shared-string payload is owned
/// by the caller's resolver.
pub(crate) fn value_from_record(
    record: &CellRecord,
    formatting: Option<&Formatting>,
) -> Option<CellValue> {
    let value = match record {
        CellRecord::Blank { .. } => CellValue::Empty,
        CellRecord::Number { value, .. } | CellRecord::Rk { value, .. } => CellValue::Float(*value),
        CellRecord::Label { value, .. } => CellValue::String(value.clone()),
        CellRecord::BoolErr { value, .. } => match value {
            BoolErrValue::Bool(value) => CellValue::Bool(*value),
            BoolErrValue::Error(value) => CellValue::Error(error_text(*value)),
        },
        CellRecord::LabelSst { .. } => return None,
        CellRecord::Formula {
            value, metadata, ..
        } => match value {
            FormulaValue::Number(value) => CellValue::Float(*value),
            FormulaValue::StringPending => CellValue::Empty,
            FormulaValue::String(value) => CellValue::String(value.clone()),
            FormulaValue::Bool(value) => CellValue::Bool(*value),
            FormulaValue::Error(value) => CellValue::Error(error_text(*value)),
            // The BIFF8 recalculation marker has no String companion.
            // An ordinary saved result of ="" is still text.
            FormulaValue::Empty if metadata.always_calculate() => CellValue::Empty,
            FormulaValue::Empty => CellValue::String(String::new()),
        },
    };
    Some(match value {
        CellValue::Float(serial) if is_date(serial, record_xf_index(record), formatting) => {
            CellValue::DateTime(serial)
        },
        value => value,
    })
}

impl CellTrait for Cell {
    fn row(&self) -> u32 {
        self.row + 1
    }

    fn column(&self) -> u32 {
        self.col + 1
    }

    fn coordinate(&self) -> String {
        utils::cell_reference(self.row, self.col)
    }

    fn value(&self) -> &CellValue {
        &self.value
    }

    fn is_formula(&self) -> bool {
        self.formula.as_ref().is_some_and(|parts| {
            parts.bytes.is_some() || parts.text.get().is_some_and(Option::is_some)
        })
    }
}

#[cfg(test)]
mod tests {
    use super::*;
    use crate::formula::FormulaContext;
    use crate::records::{BoolErrValue, CellRecord, FormulaValue};

    #[test]
    fn shared_text_is_lazy_and_uses_the_retained_origin_and_context() {
        let mut context = FormulaContext::default();
        context.add_sup_book(&[1, 0, 1, 4]);
        context.add_extern_sheet(&[1, 0, 0, 0, 0, 0, 0, 0]).unwrap();
        context.set_sheet_names(vec!["Data".to_owned()]);
        let tokens = vec![
            0x4c, 0xff, 0xff, 0xff, 0xc0, // previous row and column
            0x3a, 0, 0, 0, 0, 0, 0, // Data!$A$1
            0x03,
        ];
        let template = Arc::new(SharedRendering::new(tokens, Some(&Arc::new(context))));
        let link = [1, 5, 0, 3, 0];
        let mut cell = Cell::from_record(
            &CellRecord::Formula {
                row: 5,
                col: 3,
                xf_index: 0,
                value: FormulaValue::Number(42.0),
                formula: link.to_vec(),
                metadata: Metadata::default(),
            },
            None,
        )
        .unwrap();
        cell.set_shared_formula(&template);
        drop(template);
        assert!(cell.is_formula());
        assert_eq!(cell.formula_bytes(), Some(link.as_slice()));
        assert_eq!(cell.value(), &CellValue::Float(42.0));
        assert!(cell.formula.as_ref().unwrap().text.get().is_none());
        let clone = cell.clone();
        assert_eq!(cell.formula(), Some("=(C5+'Data'!$A$1)"));
        assert_eq!(clone.formula(), cell.formula());
        assert!(Arc::ptr_eq(
            &cell.formula_arc().unwrap(),
            &cell.formula_arc().unwrap()
        ));
    }

    #[test]
    fn error_records_and_formula_caches_use_excel_spellings() {
        for (code, expected) in [
            (0, "#NULL!"),
            (7, "#DIV/0!"),
            (15, "#VALUE!"),
            (23, "#REF!"),
            (29, "#NAME?"),
            (36, "#NUM!"),
            (42, "#N/A"),
            (255, "Error 255"),
        ] {
            for record in [
                CellRecord::BoolErr {
                    row: 1,
                    col: 1,
                    xf_index: 0,
                    value: BoolErrValue::Error(code),
                },
                CellRecord::Formula {
                    row: 1,
                    col: 1,
                    xf_index: 0,
                    value: FormulaValue::Error(code),
                    metadata: Metadata::default(),
                    formula: vec![0x1c, code],
                },
            ] {
                assert_eq!(
                    Cell::from_record(&record, None).unwrap().value(),
                    &CellValue::Error(expected.into())
                );
            }
        }
    }

    #[test]
    fn test_new_cell() {
        let cell = Cell::new(0, 0, CellValue::String("Test".to_string()));
        assert_eq!(cell.row(), 0);
        assert_eq!(cell.column(), 0);
        assert_eq!(cell.coordinate(), "A1");
        assert!(!cell.is_formula());
    }

    #[test]
    fn test_cell_with_formula() {
        let cell = Cell::with_formula(1, 2, CellValue::Float(42.0), "=A1+B1".to_string());
        assert_eq!(cell.row(), 1);
        assert_eq!(cell.column(), 2);
        assert_eq!(cell.coordinate(), "C2");
        assert!(cell.is_formula());
        assert_eq!(cell.formula(), Some("=A1+B1"));
        assert_eq!(cell.formula_bytes(), None);
    }

    #[test]
    fn test_cell_coordinate_various_positions() {
        let cell1 = Cell::new(0, 0, CellValue::Empty);
        assert_eq!(cell1.coordinate(), "A1");

        let cell2 = Cell::new(9, 25, CellValue::Empty);
        assert_eq!(cell2.coordinate(), "Z10");

        let cell3 = Cell::new(99, 26, CellValue::Empty);
        assert_eq!(cell3.coordinate(), "AA100");
    }

    #[test]
    fn test_from_record_blank() {
        let record = CellRecord::Blank {
            row: 5,
            col: 3,
            xf_index: 0,
        };
        let cell = Cell::from_record(&record, None).unwrap();
        assert_eq!(cell.row(), 5);
        assert_eq!(cell.column(), 3);
        assert_eq!(cell.coordinate(), "D6");
        assert!(matches!(cell.value(), CellValue::Empty));
    }

    #[test]
    fn test_from_record_number() {
        let record = CellRecord::Number {
            row: 0,
            col: 0,
            xf_index: 0,
            value: 123.456,
        };
        let cell = Cell::from_record(&record, None).unwrap();
        assert_eq!(cell.row(), 0);
        assert_eq!(cell.column(), 0);
        if let CellValue::Float(v) = cell.value() {
            assert!((v - 123.456).abs() < 0.001);
        } else {
            panic!("Expected Float value");
        }
    }

    #[test]
    fn test_from_record_label() {
        let record = CellRecord::Label {
            row: 2,
            col: 1,
            xf_index: 0,
            value: "Hello World".to_string(),
        };
        let cell = Cell::from_record(&record, None).unwrap();
        assert_eq!(cell.row(), 2);
        assert_eq!(cell.column(), 1);
        assert!(matches!(cell.value(), CellValue::String(s) if s == "Hello World"));
    }

    #[test]
    fn test_from_record_bool_err_bool() {
        let record = CellRecord::BoolErr {
            row: 0,
            col: 0,
            xf_index: 0,
            value: BoolErrValue::Bool(true),
        };
        let cell = Cell::from_record(&record, None).unwrap();
        assert!(matches!(cell.value(), CellValue::Bool(true)));
    }

    #[test]
    fn test_from_record_bool_err_error() {
        let record = CellRecord::BoolErr {
            row: 0,
            col: 0,
            xf_index: 0,
            value: BoolErrValue::Error(7),
        };
        let cell = Cell::from_record(&record, None).unwrap();
        assert!(matches!(cell.value(), CellValue::Error(_)));
    }

    #[test]
    fn test_from_record_rk() {
        let record = CellRecord::Rk {
            row: 10,
            col: 5,
            xf_index: 0,
            value: 100.5,
        };
        let cell = Cell::from_record(&record, None).unwrap();
        assert_eq!(cell.row(), 10);
        assert_eq!(cell.column(), 5);
        if let CellValue::Float(v) = cell.value() {
            assert!((v - 100.5).abs() < 0.001);
        } else {
            panic!("Expected Float value");
        }
    }

    #[test]
    fn test_from_record_label_sst_with_valid_sst() {
        let sst = vec![
            "First".to_string(),
            "Second".to_string(),
            "Third".to_string(),
        ];
        let record = CellRecord::LabelSst {
            row: 0,
            col: 0,
            xf_index: 0,
            sst_index: 1,
        };
        let cell = Cell::from_record(&record, Some(&sst)).unwrap();
        assert!(matches!(cell.value(), CellValue::String(s) if s == "Second"));
        assert_eq!(cell.shared_string_index(), Some(1));
    }

    #[test]
    fn test_from_record_label_sst_invalid_index() {
        let sst = vec!["First".to_string()];
        let record = CellRecord::LabelSst {
            row: 0,
            col: 0,
            xf_index: 0,
            sst_index: 5,
        };
        let cell = Cell::from_record(&record, Some(&sst)).unwrap();
        assert!(matches!(cell.value(), CellValue::Error(_)));
    }

    #[test]
    fn test_from_record_label_sst_no_sst() {
        let record = CellRecord::LabelSst {
            row: 0,
            col: 0,
            xf_index: 0,
            sst_index: 0,
        };
        let cell = Cell::from_record(&record, None).unwrap();
        assert!(matches!(cell.value(), CellValue::Error(_)));
    }

    #[test]
    fn test_from_record_formula_number() {
        let formula = vec![0x1e, 0x02, 0x00, 0x1e, 0x03, 0x00, 0x03];
        let record = CellRecord::Formula {
            row: 0,
            col: 0,
            xf_index: 0,
            value: FormulaValue::Number(std::f64::consts::PI),
            metadata: Metadata::default(),
            formula: formula.clone(),
        };
        let cell = Cell::from_record(&record, None).unwrap();
        assert!(cell.is_formula());
        assert_eq!(cell.formula(), Some("=(2+3)"));
        assert_eq!(cell.formula_bytes(), Some(formula.as_slice()));
        assert_eq!(cell.formula_metadata(), Some(&Metadata::default()));
        if let CellValue::Float(v) = cell.value() {
            assert!((v - std::f64::consts::PI).abs() < 0.001);
        } else {
            panic!("Expected Float value");
        }
    }

    #[test]
    fn test_from_record_formula_string() {
        let record = CellRecord::Formula {
            row: 0,
            col: 0,
            xf_index: 0,
            value: FormulaValue::String("Result".to_string()),
            metadata: Metadata::default(),
            formula: vec![],
        };
        let cell = Cell::from_record(&record, None).unwrap();
        assert!(matches!(cell.value(), CellValue::String(s) if s == "Result"));
    }

    #[test]
    fn test_from_record_formula_bool() {
        let record = CellRecord::Formula {
            row: 0,
            col: 0,
            xf_index: 0,
            value: FormulaValue::Bool(false),
            metadata: Metadata::default(),
            formula: vec![],
        };
        let cell = Cell::from_record(&record, None).unwrap();
        assert!(matches!(cell.value(), CellValue::Bool(false)));
    }

    #[test]
    fn test_from_record_formula_error() {
        let record = CellRecord::Formula {
            row: 0,
            col: 0,
            xf_index: 0,
            value: FormulaValue::Error(15),
            metadata: Metadata::default(),
            formula: vec![],
        };
        let cell = Cell::from_record(&record, None).unwrap();
        assert!(matches!(cell.value(), CellValue::Error(_)));
    }

    #[test]
    fn test_from_record_formula_blank_string() {
        let record = CellRecord::Formula {
            row: 0,
            col: 0,
            xf_index: 0,
            value: FormulaValue::Empty,
            metadata: Metadata::default(),
            formula: vec![],
        };
        let cell = Cell::from_record(&record, None).unwrap();
        assert_eq!(cell.value(), &CellValue::String(String::new()));
        assert!(cell.is_formula());
        assert_eq!(cell.formula(), None);
        assert_eq!(cell.formula_bytes(), Some([].as_slice()));
    }

    #[test]
    fn pending_formula_string_does_not_invent_a_blank_string_cache() {
        let record = CellRecord::Formula {
            row: 0,
            col: 0,
            xf_index: 0,
            value: FormulaValue::StringPending,
            metadata: Metadata::default(),
            formula: vec![],
        };
        assert_eq!(
            Cell::from_record(&record, None).unwrap().value(),
            &CellValue::Empty
        );
    }

    #[test]
    fn test_unsupported_formula_retains_original_tokens() {
        let formula = vec![0x3a, 0, 0, 0, 0, 0, 0];
        let record = CellRecord::Formula {
            row: 0,
            col: 0,
            xf_index: 0,
            value: FormulaValue::Number(1.0),
            metadata: Metadata::default(),
            formula: formula.clone(),
        };
        let cell = Cell::from_record(&record, None).unwrap();
        assert!(cell.is_formula());
        assert_eq!(cell.formula(), None);
        assert_eq!(cell.formula_bytes(), Some(formula.as_slice()));
    }

    #[test]
    fn test_formula_uses_internal_sheet_context() {
        let mut context = FormulaContext::default();
        context.add_sup_book(&[1, 0, 0x01, 0x04]);
        context.add_extern_sheet(&[1, 0, 0, 0, 0, 0, 0, 0]).unwrap();
        context.set_sheet_names(vec!["Data 2026".to_string()]);
        let formula = vec![0x5a, 0, 0, 4, 0, 2, 0xc0];
        let record = CellRecord::Formula {
            row: 0,
            col: 0,
            xf_index: 0,
            value: FormulaValue::Number(42.0),
            metadata: Metadata::default(),
            formula,
        };

        let context = Arc::new(context);
        let cell = Cell::from_record_with_formula_context(&record, None, Some(&context), None);
        drop(context);
        assert!(cell.is_formula());
        assert!(cell.formula.as_ref().unwrap().text.get().is_none());
        assert_eq!(cell.formula(), Some("='Data 2026'!C5"));
    }

    #[test]
    fn test_cell_trait_methods_via_reference() {
        let cell = Cell::new(5, 10, CellValue::Float(100.0));
        let cell_ref: &Cell = &cell;

        // Test that &Cell implements Cell trait correctly
        assert_eq!(Cell::row(cell_ref), 5);
        assert_eq!(Cell::column(cell_ref), 10);
        assert_eq!(Cell::coordinate(cell_ref), "K6");
        assert!(!Cell::is_formula(cell_ref));
    }

    #[test]
    fn test_cell_clone() {
        let cell = Cell::with_formula(0, 0, CellValue::Float(10.0), "=SUM(A1:A10)".to_string());
        let cloned = cell.clone();
        assert_eq!(cell.row(), cloned.row());
        assert_eq!(cell.column(), cloned.column());
        assert_eq!(cell.is_formula(), cloned.is_formula());
    }

    #[test]
    fn test_cell_debug() {
        let cell = Cell::new(0, 0, CellValue::String("Test".to_string()));
        let debug_str = format!("{:?}", cell);
        assert!(debug_str.contains("Cell"));
    }

    #[test]
    fn test_cell_empty_value() {
        let cell = Cell::new(0, 0, CellValue::Empty);
        assert!(matches!(cell.value(), CellValue::Empty));
    }

    #[test]
    fn test_cell_int_value() {
        let cell = Cell::new(0, 0, CellValue::Int(42));
        assert!(matches!(cell.value(), CellValue::Int(42)));
    }
}
