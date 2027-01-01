//! Formula values and stored calculation caches.

/// Shared-formula expansion and reference translation.
pub mod shared;
mod validation;

pub use validation::{has_unqualified_reference, validate_references};

use litchi_core::xml::is_xml_char;
use std::fmt;

use crate::cell::{Text, Value};
use crate::error::{Result, invalid};
use crate::{Address, Rect};

const MAX_FORMULA_CHARACTERS: usize = 8_192;

/// Formula expression together with its semantic storage kind and cached value.
#[derive(Debug, Clone, PartialEq, Eq)]
pub struct Formula {
    text: Box<str>,
    kind: Kind,
    cached: Option<Cache>,
}

impl Formula {
    /// Create an ordinary formula with no cached result.
    ///
    /// The expression never includes a leading `=`.
    pub fn new(text: impl Into<Box<str>>) -> Result<Self> {
        let text = text.into();
        if text.trim().is_empty() || text.trim_start().starts_with('=') {
            return Err(invalid(
                "formula expression must be non-empty and omit the leading '='",
            ));
        }
        if let Some(character) = text.chars().find(|&character| !is_xml_char(character)) {
            return Err(invalid(format!(
                "formula contains XML 1.0-forbidden character U+{:04X}",
                character as u32
            )));
        }
        if text.chars().count() > MAX_FORMULA_CHARACTERS {
            return Err(invalid(format!(
                "formula exceeds {MAX_FORMULA_CHARACTERS} characters"
            )));
        }
        Ok(Self {
            text,
            kind: Kind::Scalar,
            cached: None,
        })
    }

    /// Copy an expression to another cell, translating relative references.
    ///
    /// The result is an ordinary scalar formula without a cached value.
    ///
    /// # Errors
    ///
    /// Returns an error if the translated expression exceeds Excel's formula limits.
    pub fn translated(&self, from: Address, to: Address) -> Result<Self> {
        if from == to {
            return Self::new(self.text());
        }
        Self::new(shared::translate_formula(
            self.text(),
            from.row().get(),
            from.column().get(),
            to.row().get(),
            to.column().get(),
        ))
    }

    pub(crate) fn parsed(text: String, kind: Kind, cached: Option<Cache>) -> Self {
        Self {
            text: text.into_boxed_str(),
            kind,
            cached,
        }
    }

    /// This formula with `value` as its stored result cache, as a package
    /// that holds it reads back.
    #[must_use]
    pub(crate) fn with_cache(&self, value: Option<Value>) -> Self {
        Self {
            text: self.text.clone(),
            kind: self.kind.clone(),
            cached: value.map(Cache::stored),
        }
    }

    /// Formula expression without the leading `=`.
    #[must_use]
    pub fn text(&self) -> &str {
        &self.text
    }

    /// Semantic formula kind.
    #[must_use]
    pub fn kind(&self) -> &Kind {
        &self.kind
    }

    /// Stored or calculated result, when one is available.
    #[must_use]
    pub fn cached(&self) -> Option<&Cache> {
        self.cached.as_ref()
    }
}

/// Semantic formula form.
///
/// Shared-formula records are expanded during parsing and therefore never
/// appear here.
#[derive(Debug, Clone, PartialEq, Eq)]
#[non_exhaustive]
pub enum Kind {
    /// An ordinary scalar formula.
    Scalar,
    /// An array formula anchored at this cell.
    Array {
        /// Inclusive A1 range exactly as stored, when supplied.
        range: Option<Text>,
    },
    /// A what-if analysis data-table formula.
    DataTable {
        /// Inclusive A1 range exactly as stored, when supplied.
        range: Option<Text>,
    },
    /// A producer extension not yet modeled semantically.
    Unknown(Text),
}

impl Kind {
    /// The declared result rectangle of an array or what-if table, when valid.
    #[must_use]
    pub fn result_range(&self) -> Option<Rect> {
        match self {
            Self::Array { range: Some(range) } | Self::DataTable { range: Some(range) } => {
                Rect::from_a1(range.as_str()).ok()
            },
            _ => None,
        }
    }

    /// A cache-only edit cannot update a spill range or a what-if table.
    /// Numbers also writes scalar formulas as arrays with a one-cell ref.
    pub(crate) fn has_single_result_at(&self, address: Address) -> bool {
        match self {
            Self::Scalar => true,
            Self::Array { .. } => self.result_range() == Some(Rect::single(address)),
            Self::DataTable { .. } | Self::Unknown(_) => false,
        }
    }
}

/// Indexed output rectangles for one sheet's arrays and what-if tables.
/// Their cells can contain cached results even when only the anchor has a formula.
#[derive(Debug)]
pub struct ResultRanges(crate::merge::Index);

impl ResultRanges {
    /// Index disjoint output ranges without expanding them into cells.
    ///
    /// # Errors
    ///
    /// Returns an error if ranges overlap or the index cannot be allocated.
    pub fn new(ranges: Vec<Rect>) -> Result<Self> {
        crate::merge::Index::new(ranges)
            .map(Self)
            .map_err(|error| match error {
                crate::Error::Invalid(_) => invalid("invalid or overlapping formula result ranges"),
                other => other,
            })
    }

    /// The result rectangle covering this address, including the anchor.
    #[must_use]
    pub fn containing(&self, address: Address) -> Option<Rect> {
        self.0.containing(address)
    }
}

/// One formula result cache with explicit provenance and freshness.
#[derive(Debug, Clone, PartialEq, Eq)]
pub struct Cache {
    value: Value,
    origin: Origin,
    freshness: Freshness,
}

impl Cache {
    pub(crate) fn stored(value: Value) -> Self {
        Self {
            value,
            origin: Origin::Stored,
            freshness: Freshness::Unknown,
        }
    }

    /// Cached result value.
    #[must_use]
    pub fn value(&self) -> &Value {
        &self.value
    }

    /// How the result entered this snapshot.
    #[must_use]
    pub fn origin(&self) -> Origin {
        self.origin
    }

    /// Whether the cache is known to match current dependencies.
    #[must_use]
    pub fn freshness(&self) -> Freshness {
        self.freshness
    }
}

/// Provenance of a formula result.
#[derive(Debug, Clone, Copy, PartialEq, Eq, Hash)]
#[non_exhaustive]
pub enum Origin {
    /// Read from the document package.
    Stored,
    /// Produced by an explicitly selected calculation engine.
    Calculated,
}

/// Knowledge about whether a formula result is current.
#[derive(Debug, Clone, Copy, PartialEq, Eq, Hash)]
#[non_exhaustive]
pub enum Freshness {
    /// No dependency proof is available.
    Unknown,
    /// The result is proven current for this snapshot.
    Current,
    /// A dependency changed after the result was produced.
    Stale,
}

impl fmt::Display for Formula {
    fn fmt(&self, formatter: &mut fmt::Formatter<'_>) -> fmt::Result {
        formatter.write_str(&self.text)
    }
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn single_cell_cache_edits_require_an_exact_owner() {
        let at = Address::from_a1("D2").unwrap();
        let array = |range: &str| Kind::Array {
            range: Some(range.into()),
        };
        for range in ["D2", "D2:D2"] {
            assert!(array(range).has_single_result_at(at));
        }
        for range in ["", "D3", "D2:D3", "B2:D2", "D2:E2", "D2:", "D2:D2:D2"] {
            assert!(!array(range).has_single_result_at(at));
        }
        assert!(!Kind::Array { range: None }.has_single_result_at(at));
        assert!(
            !Kind::DataTable {
                range: Some("D2".into())
            }
            .has_single_result_at(at)
        );
    }

    #[test]
    fn result_ranges_cover_implicit_cells_and_reject_overlaps() {
        let array = Kind::Array {
            range: Some("G6:XFD1048576".into()),
        };
        let table = Kind::DataTable {
            range: Some("B5:C10".into()),
        };
        let wide = array.result_range().unwrap();
        let small = table.result_range().unwrap();
        let ranges = ResultRanges::new(vec![wide, small]).unwrap();
        let at = |cell| ranges.containing(Address::from_a1(cell).unwrap());
        assert_eq!(at("C10"), Some(small));
        assert_eq!(at("F6"), None);
        assert_eq!(at("G6"), Some(wide));
        assert_eq!(at("XFD1048576"), Some(wide));
        assert!(ResultRanges::new(vec![wide, Rect::from_a1("D4:G6").unwrap()]).is_err());
    }

    #[test]
    fn explicit_formula_construction_is_checked() {
        let formula = Formula::new("SUM(A1:A3)").expect("valid formula");
        assert_eq!(formula.text(), "SUM(A1:A3)");
        assert!(Formula::new("").is_err());
        assert!(Formula::new("  \t").is_err());
        assert!(Formula::new("=SUM(A1:A3)").is_err());
        assert!(Formula::new("x".repeat(MAX_FORMULA_CHARACTERS + 1)).is_err());
    }

    #[test]
    fn explicit_formula_construction_rejects_xml_forbidden_characters() {
        assert!(Formula::new("SUM(A1,\u{1})").is_err());
        assert!(Formula::new("IF(A1=\"\t\",1,0)").is_ok());
        assert!(Formula::new("SUM(😀,A1)").is_ok());
    }
}
