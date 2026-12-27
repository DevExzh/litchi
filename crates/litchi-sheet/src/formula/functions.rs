//! Built-in worksheet functions: names, Ftab indices, argument counts and
//! operand classes.
//!
//! Provenance: the BIFF8 table is generated from Apache POI,
//! `poi/src/main/resources/org/apache/poi/ss/formula/function/functionMetadata.txt`
//! (Apache License 2.0; POI derived it from the OpenOffice.org
//! `excelfileformat.odt` description of the Excel function table), keeping
//! the last definition of each index. The Excel 2007 additions follow
//! [MS-XLSB] 2.5.98.10 (Ftab), as tabulated in this workspace's
//! `litchi-xlsb` function table. Nothing is read from either source at
//! build or run time.

/// The operand class a function returns or expects.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub enum Class {
    /// A reference operand (`R`).
    Reference,
    /// A single value (`V`).
    Value,
    /// An array (`A`).
    Array,
}

use Class as C;

/// A function of the BIFF8 function table.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub struct Biff8Function {
    /// The Ftab index.
    pub index: u16,
    /// The upper-case name.
    pub name: &'static str,
    /// The fewest arguments.
    pub min: u8,
    /// The most arguments.
    pub max: u8,
    /// The class of the result.
    pub returns: Class,
    /// Expected classes; the last repeats for further arguments.
    pub params: &'static [Class],
    /// Whether the function recalculates on every change (`RAND`, `NOW`).
    pub volatile: bool,
}

impl Biff8Function {
    /// The class argument `index` expects.
    #[must_use]
    pub fn param(&self, index: usize) -> Class {
        // COUNTIFS, SUMIFS and AVERAGEIFS repeat range/criterion pairs.
        let index = match self.index {
            481 => index % 2,
            482 | 484 if index > 0 => 1 + (index - 1) % 2,
            _ => index,
        };
        self.params
            .get(index)
            .or(self.params.last())
            .copied()
            .unwrap_or(Class::Value)
    }

    /// Whether only a macro sheet can call the function. Excel shows an
    /// error for it in a cell, and some of these run code.
    #[must_use]
    pub const fn macro_only(&self) -> bool {
        matches!(
            self.index,
            53 | 55 | 79..=81 | 84 | 85 | 110 | 150 | 185..=188 | 225 | 238 | 257 | 262..=268
        )
    }

    /// Whether the function takes a fixed number of arguments.
    #[must_use]
    pub const fn fixed(&self) -> bool {
        self.min == self.max
    }
}

/// A function BIFF12 holds in its Ftab but BIFF8 does not: BIFF8 calls it
/// through an add-in or future-function name.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub struct Biff12Function {
    /// The Ftab index.
    pub index: u16,
    /// The upper-case name.
    pub name: &'static str,
    /// The fewest arguments.
    pub min: u8,
    /// The most arguments.
    pub max: u8,
}

use Biff8Function as F;
use Biff12Function as E;

/// The BIFF8 function table, by index.
#[rustfmt::skip]
pub const BIFF8: &[Biff8Function] = &[
    F { index: 0, name: "COUNT", min: 0, max: 30, returns: C::Value, params: &[C::Reference], volatile: false },
    F { index: 1, name: "IF", min: 2, max: 3, returns: C::Reference, params: &[C::Value, C::Reference, C::Reference], volatile: false },
    F { index: 2, name: "ISNA", min: 1, max: 1, returns: C::Value, params: &[C::Value], volatile: false },
    F { index: 3, name: "ISERROR", min: 1, max: 1, returns: C::Value, params: &[C::Value], volatile: false },
    F { index: 4, name: "SUM", min: 0, max: 30, returns: C::Value, params: &[C::Reference], volatile: false },
    F { index: 5, name: "AVERAGE", min: 1, max: 30, returns: C::Value, params: &[C::Reference], volatile: false },
    F { index: 6, name: "MIN", min: 1, max: 30, returns: C::Value, params: &[C::Reference], volatile: false },
    F { index: 7, name: "MAX", min: 1, max: 30, returns: C::Value, params: &[C::Reference], volatile: false },
    F { index: 8, name: "ROW", min: 0, max: 1, returns: C::Value, params: &[C::Reference], volatile: false },
    F { index: 9, name: "COLUMN", min: 0, max: 1, returns: C::Value, params: &[C::Reference], volatile: false },
    F { index: 10, name: "NA", min: 0, max: 0, returns: C::Value, params: &[], volatile: false },
    F { index: 11, name: "NPV", min: 2, max: 30, returns: C::Value, params: &[C::Value, C::Reference], volatile: false },
    F { index: 12, name: "STDEV", min: 1, max: 30, returns: C::Value, params: &[C::Reference], volatile: false },
    F { index: 13, name: "DOLLAR", min: 1, max: 2, returns: C::Value, params: &[C::Value, C::Value], volatile: false },
    F { index: 14, name: "FIXED", min: 1, max: 3, returns: C::Value, params: &[C::Value, C::Value, C::Value], volatile: false },
    F { index: 15, name: "SIN", min: 1, max: 1, returns: C::Value, params: &[C::Value], volatile: false },
    F { index: 16, name: "COS", min: 1, max: 1, returns: C::Value, params: &[C::Value], volatile: false },
    F { index: 17, name: "TAN", min: 1, max: 1, returns: C::Value, params: &[C::Value], volatile: false },
    F { index: 18, name: "ATAN", min: 1, max: 1, returns: C::Value, params: &[C::Value], volatile: false },
    F { index: 19, name: "PI", min: 0, max: 0, returns: C::Value, params: &[], volatile: false },
    F { index: 20, name: "SQRT", min: 1, max: 1, returns: C::Value, params: &[C::Value], volatile: false },
    F { index: 21, name: "EXP", min: 1, max: 1, returns: C::Value, params: &[C::Value], volatile: false },
    F { index: 22, name: "LN", min: 1, max: 1, returns: C::Value, params: &[C::Value], volatile: false },
    F { index: 23, name: "LOG10", min: 1, max: 1, returns: C::Value, params: &[C::Value], volatile: false },
    F { index: 24, name: "ABS", min: 1, max: 1, returns: C::Value, params: &[C::Value], volatile: false },
    F { index: 25, name: "INT", min: 1, max: 1, returns: C::Value, params: &[C::Value], volatile: false },
    F { index: 26, name: "SIGN", min: 1, max: 1, returns: C::Value, params: &[C::Value], volatile: false },
    F { index: 27, name: "ROUND", min: 2, max: 2, returns: C::Value, params: &[C::Value, C::Value], volatile: false },
    F { index: 28, name: "LOOKUP", min: 2, max: 3, returns: C::Value, params: &[C::Value, C::Reference, C::Reference], volatile: false },
    F { index: 29, name: "INDEX", min: 2, max: 4, returns: C::Reference, params: &[C::Reference, C::Value, C::Value, C::Value], volatile: false },
    F { index: 30, name: "REPT", min: 2, max: 2, returns: C::Value, params: &[C::Value, C::Value], volatile: false },
    F { index: 31, name: "MID", min: 3, max: 3, returns: C::Value, params: &[C::Value, C::Value, C::Value], volatile: false },
    F { index: 32, name: "LEN", min: 1, max: 1, returns: C::Value, params: &[C::Value], volatile: false },
    F { index: 33, name: "VALUE", min: 1, max: 1, returns: C::Value, params: &[C::Value], volatile: false },
    F { index: 34, name: "TRUE", min: 0, max: 0, returns: C::Value, params: &[], volatile: false },
    F { index: 35, name: "FALSE", min: 0, max: 0, returns: C::Value, params: &[], volatile: false },
    F { index: 36, name: "AND", min: 1, max: 30, returns: C::Value, params: &[C::Reference], volatile: false },
    F { index: 37, name: "OR", min: 1, max: 30, returns: C::Value, params: &[C::Reference], volatile: false },
    F { index: 38, name: "NOT", min: 1, max: 1, returns: C::Value, params: &[C::Value], volatile: false },
    F { index: 39, name: "MOD", min: 2, max: 2, returns: C::Value, params: &[C::Value, C::Value], volatile: false },
    F { index: 40, name: "DCOUNT", min: 3, max: 3, returns: C::Value, params: &[C::Reference, C::Reference, C::Reference], volatile: false },
    F { index: 41, name: "DSUM", min: 3, max: 3, returns: C::Value, params: &[C::Reference, C::Reference, C::Reference], volatile: false },
    F { index: 42, name: "DAVERAGE", min: 3, max: 3, returns: C::Value, params: &[C::Reference, C::Reference, C::Reference], volatile: false },
    F { index: 43, name: "DMIN", min: 3, max: 3, returns: C::Value, params: &[C::Reference, C::Reference, C::Reference], volatile: false },
    F { index: 44, name: "DMAX", min: 3, max: 3, returns: C::Value, params: &[C::Reference, C::Reference, C::Reference], volatile: false },
    F { index: 45, name: "DSTDEV", min: 3, max: 3, returns: C::Value, params: &[C::Reference, C::Reference, C::Reference], volatile: false },
    F { index: 46, name: "VAR", min: 1, max: 30, returns: C::Value, params: &[C::Reference], volatile: false },
    F { index: 47, name: "DVAR", min: 3, max: 3, returns: C::Value, params: &[C::Reference, C::Reference, C::Reference], volatile: false },
    F { index: 48, name: "TEXT", min: 2, max: 2, returns: C::Value, params: &[C::Value, C::Value], volatile: false },
    F { index: 49, name: "LINEST", min: 1, max: 4, returns: C::Array, params: &[C::Reference, C::Reference, C::Value, C::Value], volatile: false },
    F { index: 50, name: "TREND", min: 1, max: 4, returns: C::Array, params: &[C::Reference, C::Reference, C::Reference, C::Value], volatile: false },
    F { index: 51, name: "LOGEST", min: 1, max: 4, returns: C::Array, params: &[C::Reference, C::Reference, C::Value, C::Value], volatile: false },
    F { index: 52, name: "GROWTH", min: 1, max: 4, returns: C::Array, params: &[C::Reference, C::Reference, C::Reference, C::Value], volatile: false },
    F { index: 53, name: "GOTO", min: 1, max: 1, returns: C::Reference, params: &[C::Reference], volatile: false },
    F { index: 55, name: "RETURN", min: 1, max: 1, returns: C::Value, params: &[C::Value], volatile: false },
    F { index: 56, name: "PV", min: 3, max: 5, returns: C::Value, params: &[C::Value, C::Value, C::Value, C::Value, C::Value], volatile: false },
    F { index: 57, name: "FV", min: 3, max: 5, returns: C::Value, params: &[C::Value, C::Value, C::Value, C::Value, C::Value], volatile: false },
    F { index: 58, name: "NPER", min: 3, max: 5, returns: C::Value, params: &[C::Value, C::Value, C::Value, C::Value, C::Value], volatile: false },
    F { index: 59, name: "PMT", min: 3, max: 5, returns: C::Value, params: &[C::Value, C::Value, C::Value, C::Value, C::Value], volatile: false },
    F { index: 60, name: "RATE", min: 3, max: 6, returns: C::Value, params: &[C::Value, C::Value, C::Value, C::Value, C::Value, C::Value], volatile: false },
    F { index: 61, name: "MIRR", min: 3, max: 3, returns: C::Value, params: &[C::Array, C::Value, C::Value], volatile: false },
    F { index: 62, name: "IRR", min: 1, max: 2, returns: C::Value, params: &[C::Array, C::Value], volatile: false },
    F { index: 63, name: "RAND", min: 0, max: 0, returns: C::Value, params: &[], volatile: true },
    F { index: 64, name: "MATCH", min: 2, max: 3, returns: C::Value, params: &[C::Value, C::Reference, C::Reference], volatile: false },
    F { index: 65, name: "DATE", min: 3, max: 3, returns: C::Value, params: &[C::Value, C::Value, C::Value], volatile: false },
    F { index: 66, name: "TIME", min: 3, max: 3, returns: C::Value, params: &[C::Value, C::Value, C::Value], volatile: false },
    F { index: 67, name: "DAY", min: 1, max: 1, returns: C::Value, params: &[C::Value], volatile: false },
    F { index: 68, name: "MONTH", min: 1, max: 1, returns: C::Value, params: &[C::Value], volatile: false },
    F { index: 69, name: "YEAR", min: 1, max: 1, returns: C::Value, params: &[C::Value], volatile: false },
    F { index: 70, name: "WEEKDAY", min: 1, max: 2, returns: C::Value, params: &[C::Value, C::Value], volatile: false },
    F { index: 71, name: "HOUR", min: 1, max: 1, returns: C::Value, params: &[C::Value], volatile: false },
    F { index: 72, name: "MINUTE", min: 1, max: 1, returns: C::Value, params: &[C::Value], volatile: false },
    F { index: 73, name: "SECOND", min: 1, max: 1, returns: C::Value, params: &[C::Value], volatile: false },
    F { index: 74, name: "NOW", min: 0, max: 0, returns: C::Value, params: &[], volatile: true },
    F { index: 75, name: "AREAS", min: 1, max: 1, returns: C::Value, params: &[C::Reference], volatile: false },
    F { index: 76, name: "ROWS", min: 1, max: 1, returns: C::Value, params: &[C::Array], volatile: false },
    F { index: 77, name: "COLUMNS", min: 1, max: 1, returns: C::Value, params: &[C::Array], volatile: false },
    F { index: 78, name: "OFFSET", min: 3, max: 5, returns: C::Reference, params: &[C::Reference, C::Value, C::Value, C::Value, C::Value], volatile: true },
    F { index: 79, name: "ABSREF", min: 2, max: 2, returns: C::Reference, params: &[C::Value, C::Reference], volatile: false },
    F { index: 80, name: "RELREF", min: 2, max: 2, returns: C::Reference, params: &[C::Value, C::Value], volatile: false },
    F { index: 81, name: "ARGUMENT", min: 0, max: 3, returns: C::Value, params: &[C::Value, C::Value, C::Reference], volatile: false },
    F { index: 82, name: "SEARCH", min: 2, max: 3, returns: C::Value, params: &[C::Value, C::Value, C::Value], volatile: false },
    F { index: 83, name: "TRANSPOSE", min: 1, max: 1, returns: C::Array, params: &[C::Array], volatile: false },
    F { index: 84, name: "ERROR", min: 0, max: 2, returns: C::Value, params: &[C::Value, C::Reference], volatile: false },
    F { index: 85, name: "STEP", min: 0, max: 0, returns: C::Value, params: &[], volatile: false },
    F { index: 86, name: "TYPE", min: 1, max: 1, returns: C::Value, params: &[C::Value], volatile: false },
    F { index: 97, name: "ATAN2", min: 2, max: 2, returns: C::Value, params: &[C::Value, C::Value], volatile: false },
    F { index: 98, name: "ASIN", min: 1, max: 1, returns: C::Value, params: &[C::Value], volatile: false },
    F { index: 99, name: "ACOS", min: 1, max: 1, returns: C::Value, params: &[C::Value], volatile: false },
    F { index: 100, name: "CHOOSE", min: 2, max: 30, returns: C::Reference, params: &[C::Value, C::Reference], volatile: false },
    F { index: 101, name: "HLOOKUP", min: 3, max: 4, returns: C::Value, params: &[C::Value, C::Reference, C::Reference, C::Value], volatile: false },
    F { index: 102, name: "VLOOKUP", min: 3, max: 4, returns: C::Value, params: &[C::Value, C::Reference, C::Reference, C::Value], volatile: false },
    F { index: 105, name: "ISREF", min: 1, max: 1, returns: C::Value, params: &[C::Reference], volatile: false },
    F { index: 109, name: "LOG", min: 1, max: 2, returns: C::Value, params: &[C::Value, C::Value], volatile: false },
    F { index: 110, name: "EXEC", min: 1, max: 4, returns: C::Value, params: &[C::Value, C::Value, C::Value, C::Value], volatile: false },
    F { index: 111, name: "CHAR", min: 1, max: 1, returns: C::Value, params: &[C::Value], volatile: false },
    F { index: 112, name: "LOWER", min: 1, max: 1, returns: C::Value, params: &[C::Value], volatile: false },
    F { index: 113, name: "UPPER", min: 1, max: 1, returns: C::Value, params: &[C::Value], volatile: false },
    F { index: 114, name: "PROPER", min: 1, max: 1, returns: C::Value, params: &[C::Value], volatile: false },
    F { index: 115, name: "LEFT", min: 1, max: 2, returns: C::Value, params: &[C::Value, C::Value], volatile: false },
    F { index: 116, name: "RIGHT", min: 1, max: 2, returns: C::Value, params: &[C::Value, C::Value], volatile: false },
    F { index: 117, name: "EXACT", min: 2, max: 2, returns: C::Value, params: &[C::Value, C::Value], volatile: false },
    F { index: 118, name: "TRIM", min: 1, max: 1, returns: C::Value, params: &[C::Value], volatile: false },
    F { index: 119, name: "REPLACE", min: 4, max: 4, returns: C::Value, params: &[C::Value, C::Value, C::Value, C::Value], volatile: false },
    F { index: 120, name: "SUBSTITUTE", min: 3, max: 4, returns: C::Value, params: &[C::Value, C::Value, C::Value, C::Value], volatile: false },
    F { index: 121, name: "CODE", min: 1, max: 1, returns: C::Value, params: &[C::Value], volatile: false },
    F { index: 124, name: "FIND", min: 2, max: 3, returns: C::Value, params: &[C::Value, C::Value, C::Value], volatile: false },
    F { index: 125, name: "CELL", min: 1, max: 2, returns: C::Value, params: &[C::Value, C::Reference], volatile: true },
    F { index: 126, name: "ISERR", min: 1, max: 1, returns: C::Value, params: &[C::Value], volatile: false },
    F { index: 127, name: "ISTEXT", min: 1, max: 1, returns: C::Value, params: &[C::Value], volatile: false },
    F { index: 128, name: "ISNUMBER", min: 1, max: 1, returns: C::Value, params: &[C::Value], volatile: false },
    F { index: 129, name: "ISBLANK", min: 1, max: 1, returns: C::Value, params: &[C::Value], volatile: false },
    F { index: 130, name: "T", min: 1, max: 1, returns: C::Value, params: &[C::Reference], volatile: false },
    F { index: 131, name: "N", min: 1, max: 1, returns: C::Value, params: &[C::Reference], volatile: false },
    F { index: 140, name: "DATEVALUE", min: 1, max: 1, returns: C::Value, params: &[C::Value], volatile: false },
    F { index: 141, name: "TIMEVALUE", min: 1, max: 1, returns: C::Value, params: &[C::Value], volatile: false },
    F { index: 142, name: "SLN", min: 3, max: 3, returns: C::Value, params: &[C::Value, C::Value, C::Value], volatile: false },
    F { index: 143, name: "SYD", min: 4, max: 4, returns: C::Value, params: &[C::Value, C::Value, C::Value, C::Value], volatile: false },
    F { index: 144, name: "DDB", min: 4, max: 5, returns: C::Value, params: &[C::Value, C::Value, C::Value, C::Value, C::Value], volatile: false },
    F { index: 148, name: "INDIRECT", min: 1, max: 2, returns: C::Reference, params: &[C::Value, C::Value], volatile: true },
    F { index: 150, name: "CALL", min: 1, max: 3, returns: C::Value, params: &[C::Value, C::Reference, C::Reference], volatile: false },
    F { index: 162, name: "CLEAN", min: 1, max: 1, returns: C::Value, params: &[C::Value], volatile: false },
    F { index: 163, name: "MDETERM", min: 1, max: 1, returns: C::Value, params: &[C::Array], volatile: false },
    F { index: 164, name: "MINVERSE", min: 1, max: 1, returns: C::Array, params: &[C::Array], volatile: false },
    F { index: 165, name: "MMULT", min: 2, max: 2, returns: C::Array, params: &[C::Array, C::Array], volatile: false },
    F { index: 167, name: "IPMT", min: 4, max: 6, returns: C::Value, params: &[C::Value, C::Value, C::Value, C::Value, C::Value, C::Value], volatile: false },
    F { index: 168, name: "PPMT", min: 4, max: 6, returns: C::Value, params: &[C::Value, C::Value, C::Value, C::Value, C::Value, C::Value], volatile: false },
    F { index: 169, name: "COUNTA", min: 0, max: 30, returns: C::Value, params: &[C::Reference], volatile: false },
    F { index: 183, name: "PRODUCT", min: 0, max: 30, returns: C::Value, params: &[C::Reference], volatile: false },
    F { index: 184, name: "FACT", min: 1, max: 1, returns: C::Value, params: &[C::Value], volatile: false },
    F { index: 185, name: "GET.CELL", min: 1, max: 2, returns: C::Value, params: &[C::Value, C::Reference], volatile: false },
    F { index: 186, name: "GET.WORKSPACE", min: 1, max: 1, returns: C::Value, params: &[C::Value], volatile: false },
    F { index: 187, name: "GET.WINDOW", min: 1, max: 2, returns: C::Value, params: &[C::Value, C::Value], volatile: false },
    F { index: 188, name: "GET.DOCUMENT", min: 1, max: 2, returns: C::Value, params: &[C::Value, C::Value], volatile: false },
    F { index: 189, name: "DPRODUCT", min: 3, max: 3, returns: C::Value, params: &[C::Reference, C::Reference, C::Reference], volatile: false },
    F { index: 190, name: "ISNONTEXT", min: 1, max: 1, returns: C::Value, params: &[C::Value], volatile: false },
    F { index: 193, name: "STDEVP", min: 1, max: 30, returns: C::Value, params: &[C::Reference], volatile: false },
    F { index: 194, name: "VARP", min: 1, max: 30, returns: C::Value, params: &[C::Reference], volatile: false },
    F { index: 195, name: "DSTDEVP", min: 3, max: 3, returns: C::Value, params: &[C::Reference, C::Reference, C::Reference], volatile: false },
    F { index: 196, name: "DVARP", min: 3, max: 3, returns: C::Value, params: &[C::Reference, C::Reference, C::Reference], volatile: false },
    F { index: 197, name: "TRUNC", min: 1, max: 2, returns: C::Value, params: &[C::Value, C::Value], volatile: false },
    F { index: 198, name: "ISLOGICAL", min: 1, max: 1, returns: C::Value, params: &[C::Value], volatile: false },
    F { index: 199, name: "DCOUNTA", min: 3, max: 3, returns: C::Value, params: &[C::Reference, C::Reference, C::Reference], volatile: false },
    F { index: 204, name: "USDOLLAR", min: 1, max: 2, returns: C::Value, params: &[C::Value, C::Value], volatile: false },
    F { index: 205, name: "FINDB", min: 2, max: 3, returns: C::Value, params: &[C::Value, C::Value, C::Value], volatile: false },
    F { index: 206, name: "SEARCHB", min: 2, max: 3, returns: C::Value, params: &[C::Value, C::Value, C::Value], volatile: false },
    F { index: 207, name: "REPLACEB", min: 4, max: 4, returns: C::Value, params: &[C::Value, C::Value, C::Value, C::Value], volatile: false },
    F { index: 208, name: "LEFTB", min: 1, max: 2, returns: C::Value, params: &[C::Value, C::Value], volatile: false },
    F { index: 209, name: "RIGHTB", min: 1, max: 2, returns: C::Value, params: &[C::Value, C::Value], volatile: false },
    F { index: 210, name: "MIDB", min: 3, max: 3, returns: C::Value, params: &[C::Value, C::Value, C::Value], volatile: false },
    F { index: 211, name: "LENB", min: 1, max: 1, returns: C::Value, params: &[C::Value], volatile: false },
    F { index: 212, name: "ROUNDUP", min: 2, max: 2, returns: C::Value, params: &[C::Value, C::Value], volatile: false },
    F { index: 213, name: "ROUNDDOWN", min: 2, max: 2, returns: C::Value, params: &[C::Value, C::Value], volatile: false },
    F { index: 214, name: "ASC", min: 1, max: 1, returns: C::Value, params: &[C::Value], volatile: false },
    F { index: 215, name: "DBCS", min: 1, max: 1, returns: C::Value, params: &[C::Value], volatile: false },
    F { index: 216, name: "RANK", min: 2, max: 3, returns: C::Value, params: &[C::Value, C::Reference, C::Value], volatile: false },
    F { index: 219, name: "ADDRESS", min: 2, max: 5, returns: C::Value, params: &[C::Value, C::Value, C::Value, C::Value, C::Value], volatile: false },
    F { index: 220, name: "DAYS360", min: 2, max: 3, returns: C::Value, params: &[C::Value, C::Value, C::Value], volatile: false },
    F { index: 221, name: "TODAY", min: 0, max: 0, returns: C::Value, params: &[], volatile: true },
    F { index: 222, name: "VDB", min: 5, max: 7, returns: C::Value, params: &[C::Value, C::Value, C::Value, C::Value, C::Value, C::Value, C::Value], volatile: false },
    F { index: 225, name: "END.IF", min: 0, max: 0, returns: C::Value, params: &[], volatile: false },
    F { index: 227, name: "MEDIAN", min: 1, max: 30, returns: C::Value, params: &[C::Reference], volatile: false },
    F { index: 228, name: "SUMPRODUCT", min: 1, max: 30, returns: C::Value, params: &[C::Array], volatile: false },
    F { index: 229, name: "SINH", min: 1, max: 1, returns: C::Value, params: &[C::Value], volatile: false },
    F { index: 230, name: "COSH", min: 1, max: 1, returns: C::Value, params: &[C::Value], volatile: false },
    F { index: 231, name: "TANH", min: 1, max: 1, returns: C::Value, params: &[C::Value], volatile: false },
    F { index: 232, name: "ASINH", min: 1, max: 1, returns: C::Value, params: &[C::Value], volatile: false },
    F { index: 233, name: "ACOSH", min: 1, max: 1, returns: C::Value, params: &[C::Value], volatile: false },
    F { index: 234, name: "ATANH", min: 1, max: 1, returns: C::Value, params: &[C::Value], volatile: false },
    F { index: 235, name: "DGET", min: 3, max: 3, returns: C::Value, params: &[C::Reference, C::Reference, C::Reference], volatile: false },
    F { index: 238, name: "LAST.ERROR", min: 0, max: 0, returns: C::Value, params: &[], volatile: false },
    F { index: 244, name: "INFO", min: 1, max: 1, returns: C::Value, params: &[C::Value], volatile: false },
    F { index: 247, name: "DB", min: 4, max: 5, returns: C::Value, params: &[C::Value, C::Value, C::Value, C::Value, C::Value], volatile: false },
    F { index: 252, name: "FREQUENCY", min: 2, max: 2, returns: C::Array, params: &[C::Reference, C::Reference], volatile: false },
    F { index: 257, name: "EVALUATE", min: 1, max: 1, returns: C::Value, params: &[C::Value], volatile: false },
    F { index: 261, name: "ERROR.TYPE", min: 1, max: 1, returns: C::Value, params: &[C::Value], volatile: false },
    F { index: 262, name: "APP.TITLE", min: 0, max: 1, returns: C::Value, params: &[C::Value], volatile: false },
    F { index: 263, name: "WINDOW.TITLE", min: 0, max: 1, returns: C::Value, params: &[C::Value], volatile: false },
    F { index: 264, name: "SAVE.TOOLBAR", min: 0, max: 2, returns: C::Value, params: &[C::Value, C::Value], volatile: false },
    F { index: 265, name: "ENABLE.TOOL", min: 3, max: 3, returns: C::Value, params: &[C::Value, C::Value, C::Value], volatile: false },
    F { index: 266, name: "PRESS.TOOL", min: 3, max: 3, returns: C::Value, params: &[C::Value, C::Value, C::Value], volatile: false },
    F { index: 267, name: "REGISTER.ID", min: 2, max: 3, returns: C::Value, params: &[C::Value, C::Value, C::Value], volatile: false },
    F { index: 268, name: "GET.WORKBOOK", min: 1, max: 2, returns: C::Value, params: &[C::Value, C::Value], volatile: false },
    F { index: 269, name: "AVEDEV", min: 1, max: 30, returns: C::Value, params: &[C::Reference], volatile: false },
    F { index: 270, name: "BETADIST", min: 3, max: 5, returns: C::Value, params: &[C::Value, C::Value, C::Value, C::Value, C::Value], volatile: false },
    F { index: 271, name: "GAMMALN", min: 1, max: 1, returns: C::Value, params: &[C::Value], volatile: false },
    F { index: 272, name: "BETAINV", min: 3, max: 5, returns: C::Value, params: &[C::Value, C::Value, C::Value, C::Value, C::Value], volatile: false },
    F { index: 273, name: "BINOMDIST", min: 4, max: 4, returns: C::Value, params: &[C::Value, C::Value, C::Value, C::Value], volatile: false },
    F { index: 274, name: "CHIDIST", min: 2, max: 2, returns: C::Value, params: &[C::Value, C::Value], volatile: false },
    F { index: 275, name: "CHIINV", min: 2, max: 2, returns: C::Value, params: &[C::Value, C::Value], volatile: false },
    F { index: 276, name: "COMBIN", min: 2, max: 2, returns: C::Value, params: &[C::Value, C::Value], volatile: false },
    F { index: 277, name: "CONFIDENCE", min: 3, max: 3, returns: C::Value, params: &[C::Value, C::Value, C::Value], volatile: false },
    F { index: 278, name: "CRITBINOM", min: 3, max: 3, returns: C::Value, params: &[C::Value, C::Value, C::Value], volatile: false },
    F { index: 279, name: "EVEN", min: 1, max: 1, returns: C::Value, params: &[C::Value], volatile: false },
    F { index: 280, name: "EXPONDIST", min: 3, max: 3, returns: C::Value, params: &[C::Value, C::Value, C::Value], volatile: false },
    F { index: 281, name: "FDIST", min: 3, max: 3, returns: C::Value, params: &[C::Value, C::Value, C::Value], volatile: false },
    F { index: 282, name: "FINV", min: 3, max: 3, returns: C::Value, params: &[C::Value, C::Value, C::Value], volatile: false },
    F { index: 283, name: "FISHER", min: 1, max: 1, returns: C::Value, params: &[C::Value], volatile: false },
    F { index: 284, name: "FISHERINV", min: 1, max: 1, returns: C::Value, params: &[C::Value], volatile: false },
    F { index: 285, name: "FLOOR", min: 2, max: 2, returns: C::Value, params: &[C::Value, C::Value], volatile: false },
    F { index: 286, name: "GAMMADIST", min: 4, max: 4, returns: C::Value, params: &[C::Value, C::Value, C::Value, C::Value], volatile: false },
    F { index: 287, name: "GAMMAINV", min: 3, max: 3, returns: C::Value, params: &[C::Value, C::Value, C::Value], volatile: false },
    F { index: 288, name: "CEILING", min: 2, max: 2, returns: C::Value, params: &[C::Value, C::Value], volatile: false },
    F { index: 289, name: "HYPGEOMDIST", min: 4, max: 4, returns: C::Value, params: &[C::Value, C::Value, C::Value, C::Value], volatile: false },
    F { index: 290, name: "LOGNORMDIST", min: 3, max: 3, returns: C::Value, params: &[C::Value, C::Value, C::Value], volatile: false },
    F { index: 291, name: "LOGINV", min: 3, max: 3, returns: C::Value, params: &[C::Value, C::Value, C::Value], volatile: false },
    F { index: 292, name: "NEGBINOMDIST", min: 3, max: 3, returns: C::Value, params: &[C::Value, C::Value, C::Value], volatile: false },
    F { index: 293, name: "NORMDIST", min: 4, max: 4, returns: C::Value, params: &[C::Value, C::Value, C::Value, C::Value], volatile: false },
    F { index: 294, name: "NORMSDIST", min: 1, max: 1, returns: C::Value, params: &[C::Value], volatile: false },
    F { index: 295, name: "NORMINV", min: 3, max: 3, returns: C::Value, params: &[C::Value, C::Value, C::Value], volatile: false },
    F { index: 296, name: "NORMSINV", min: 1, max: 1, returns: C::Value, params: &[C::Value], volatile: false },
    F { index: 297, name: "STANDARDIZE", min: 3, max: 3, returns: C::Value, params: &[C::Value, C::Value, C::Value], volatile: false },
    F { index: 298, name: "ODD", min: 1, max: 1, returns: C::Value, params: &[C::Value], volatile: false },
    F { index: 299, name: "PERMUT", min: 2, max: 2, returns: C::Value, params: &[C::Value, C::Value], volatile: false },
    F { index: 300, name: "POISSON", min: 3, max: 3, returns: C::Value, params: &[C::Value, C::Value, C::Value], volatile: false },
    F { index: 301, name: "TDIST", min: 3, max: 3, returns: C::Value, params: &[C::Value, C::Value, C::Value], volatile: false },
    F { index: 302, name: "WEIBULL", min: 4, max: 4, returns: C::Value, params: &[C::Value, C::Value, C::Value, C::Value], volatile: false },
    F { index: 303, name: "SUMXMY2", min: 2, max: 2, returns: C::Value, params: &[C::Array, C::Array], volatile: false },
    F { index: 304, name: "SUMX2MY2", min: 2, max: 2, returns: C::Value, params: &[C::Array, C::Array], volatile: false },
    F { index: 305, name: "SUMX2PY2", min: 2, max: 2, returns: C::Value, params: &[C::Array, C::Array], volatile: false },
    F { index: 306, name: "CHITEST", min: 2, max: 2, returns: C::Value, params: &[C::Array, C::Array], volatile: false },
    F { index: 307, name: "CORREL", min: 2, max: 2, returns: C::Value, params: &[C::Array, C::Array], volatile: false },
    F { index: 308, name: "COVAR", min: 2, max: 2, returns: C::Value, params: &[C::Array, C::Array], volatile: false },
    F { index: 309, name: "FORECAST", min: 3, max: 3, returns: C::Value, params: &[C::Value, C::Array, C::Array], volatile: false },
    F { index: 310, name: "FTEST", min: 2, max: 2, returns: C::Value, params: &[C::Array, C::Array], volatile: false },
    F { index: 311, name: "INTERCEPT", min: 2, max: 2, returns: C::Value, params: &[C::Array, C::Array], volatile: false },
    F { index: 312, name: "PEARSON", min: 2, max: 2, returns: C::Value, params: &[C::Array, C::Array], volatile: false },
    F { index: 313, name: "RSQ", min: 2, max: 2, returns: C::Value, params: &[C::Array, C::Array], volatile: false },
    F { index: 314, name: "STEYX", min: 2, max: 2, returns: C::Value, params: &[C::Array, C::Array], volatile: false },
    F { index: 315, name: "SLOPE", min: 2, max: 2, returns: C::Value, params: &[C::Array, C::Array], volatile: false },
    F { index: 316, name: "TTEST", min: 4, max: 4, returns: C::Value, params: &[C::Array, C::Array, C::Value, C::Value], volatile: false },
    F { index: 317, name: "PROB", min: 3, max: 4, returns: C::Value, params: &[C::Array, C::Array, C::Value, C::Value], volatile: false },
    F { index: 318, name: "DEVSQ", min: 1, max: 30, returns: C::Value, params: &[C::Reference], volatile: false },
    F { index: 319, name: "GEOMEAN", min: 1, max: 30, returns: C::Value, params: &[C::Reference], volatile: false },
    F { index: 320, name: "HARMEAN", min: 1, max: 30, returns: C::Value, params: &[C::Reference], volatile: false },
    F { index: 321, name: "SUMSQ", min: 0, max: 30, returns: C::Value, params: &[C::Reference], volatile: false },
    F { index: 322, name: "KURT", min: 1, max: 30, returns: C::Value, params: &[C::Reference], volatile: false },
    F { index: 323, name: "SKEW", min: 1, max: 30, returns: C::Value, params: &[C::Reference], volatile: false },
    F { index: 324, name: "ZTEST", min: 2, max: 3, returns: C::Value, params: &[C::Reference, C::Value, C::Value], volatile: false },
    F { index: 325, name: "LARGE", min: 2, max: 2, returns: C::Value, params: &[C::Reference, C::Value], volatile: false },
    F { index: 326, name: "SMALL", min: 2, max: 2, returns: C::Value, params: &[C::Reference, C::Value], volatile: false },
    F { index: 327, name: "QUARTILE", min: 2, max: 2, returns: C::Value, params: &[C::Reference, C::Value], volatile: false },
    F { index: 328, name: "PERCENTILE", min: 2, max: 2, returns: C::Value, params: &[C::Reference, C::Value], volatile: false },
    F { index: 329, name: "PERCENTRANK", min: 2, max: 3, returns: C::Value, params: &[C::Reference, C::Value, C::Value], volatile: false },
    F { index: 330, name: "MODE", min: 1, max: 30, returns: C::Value, params: &[C::Array], volatile: false },
    F { index: 331, name: "TRIMMEAN", min: 2, max: 2, returns: C::Value, params: &[C::Reference, C::Value], volatile: false },
    F { index: 332, name: "TINV", min: 2, max: 2, returns: C::Value, params: &[C::Value, C::Value], volatile: false },
    F { index: 336, name: "CONCATENATE", min: 0, max: 30, returns: C::Value, params: &[C::Value], volatile: false },
    F { index: 337, name: "POWER", min: 2, max: 2, returns: C::Value, params: &[C::Value, C::Value], volatile: false },
    F { index: 342, name: "RADIANS", min: 1, max: 1, returns: C::Value, params: &[C::Value], volatile: false },
    F { index: 343, name: "DEGREES", min: 1, max: 1, returns: C::Value, params: &[C::Value], volatile: false },
    F { index: 344, name: "SUBTOTAL", min: 2, max: 30, returns: C::Value, params: &[C::Value, C::Reference], volatile: false },
    F { index: 345, name: "SUMIF", min: 2, max: 3, returns: C::Value, params: &[C::Reference, C::Value, C::Reference], volatile: false },
    F { index: 346, name: "COUNTIF", min: 2, max: 2, returns: C::Value, params: &[C::Reference, C::Value], volatile: false },
    F { index: 347, name: "COUNTBLANK", min: 1, max: 1, returns: C::Value, params: &[C::Reference], volatile: false },
    F { index: 350, name: "ISPMT", min: 4, max: 4, returns: C::Value, params: &[C::Value, C::Value, C::Value, C::Value], volatile: false },
    F { index: 351, name: "DATEDIF", min: 3, max: 3, returns: C::Value, params: &[C::Value, C::Value, C::Value], volatile: false },
    F { index: 352, name: "DATESTRING", min: 1, max: 1, returns: C::Value, params: &[C::Value], volatile: false },
    F { index: 353, name: "NUMBERSTRING", min: 2, max: 2, returns: C::Value, params: &[C::Value, C::Value], volatile: false },
    F { index: 354, name: "ROMAN", min: 1, max: 2, returns: C::Value, params: &[C::Value, C::Value], volatile: false },
    F { index: 358, name: "GETPIVOTDATA", min: 2, max: 30, returns: C::Value, params: &[C::Value, C::Reference], volatile: false },
    F { index: 359, name: "HYPERLINK", min: 1, max: 2, returns: C::Value, params: &[C::Value, C::Value], volatile: false },
    F { index: 360, name: "PHONETIC", min: 1, max: 1, returns: C::Value, params: &[C::Reference], volatile: false },
    F { index: 361, name: "AVERAGEA", min: 1, max: 30, returns: C::Value, params: &[C::Reference], volatile: false },
    F { index: 362, name: "MAXA", min: 1, max: 30, returns: C::Value, params: &[C::Reference], volatile: false },
    F { index: 363, name: "MINA", min: 1, max: 30, returns: C::Value, params: &[C::Reference], volatile: false },
    F { index: 364, name: "STDEVPA", min: 1, max: 30, returns: C::Value, params: &[C::Reference], volatile: false },
    F { index: 365, name: "VARPA", min: 1, max: 30, returns: C::Value, params: &[C::Reference], volatile: false },
    F { index: 366, name: "STDEVA", min: 1, max: 30, returns: C::Value, params: &[C::Reference], volatile: false },
    F { index: 367, name: "VARA", min: 1, max: 30, returns: C::Value, params: &[C::Reference], volatile: false },
];

/// The Ftab entries BIFF12 adds over BIFF8.
#[rustfmt::skip]
pub const BIFF12_ONLY: &[Biff12Function] = &[
    E { index: 368, name: "BAHTTEXT", min: 1, max: 1 },
    E { index: 369, name: "THAIDAYOFWEEK", min: 1, max: 1 },
    E { index: 370, name: "THAIDIGIT", min: 1, max: 1 },
    E { index: 371, name: "THAIMONTHOFYEAR", min: 1, max: 1 },
    E { index: 372, name: "THAINUMSOUND", min: 1, max: 1 },
    E { index: 373, name: "THAINUMSTRING", min: 1, max: 1 },
    E { index: 374, name: "THAISTRINGLENGTH", min: 1, max: 1 },
    E { index: 375, name: "ISTHAIDIGIT", min: 1, max: 1 },
    E { index: 376, name: "ROUNDBAHTDOWN", min: 1, max: 1 },
    E { index: 377, name: "ROUNDBAHTUP", min: 1, max: 1 },
    E { index: 378, name: "THAIYEAR", min: 1, max: 1 },
    E { index: 379, name: "RTD", min: 3, max: 255 },
    E { index: 380, name: "CUBEVALUE", min: 1, max: 255 },
    E { index: 381, name: "CUBEMEMBER", min: 2, max: 3 },
    E { index: 382, name: "CUBEMEMBERPROPERTY", min: 3, max: 3 },
    E { index: 383, name: "CUBERANKEDMEMBER", min: 3, max: 4 },
    E { index: 384, name: "HEX2BIN", min: 1, max: 2 },
    E { index: 385, name: "HEX2DEC", min: 1, max: 1 },
    E { index: 386, name: "HEX2OCT", min: 1, max: 2 },
    E { index: 387, name: "DEC2BIN", min: 1, max: 2 },
    E { index: 388, name: "DEC2HEX", min: 1, max: 2 },
    E { index: 389, name: "DEC2OCT", min: 1, max: 2 },
    E { index: 390, name: "OCT2BIN", min: 1, max: 2 },
    E { index: 391, name: "OCT2HEX", min: 1, max: 2 },
    E { index: 392, name: "OCT2DEC", min: 1, max: 1 },
    E { index: 393, name: "BIN2DEC", min: 1, max: 1 },
    E { index: 394, name: "BIN2OCT", min: 1, max: 2 },
    E { index: 395, name: "BIN2HEX", min: 1, max: 2 },
    E { index: 396, name: "IMSUB", min: 2, max: 2 },
    E { index: 397, name: "IMDIV", min: 2, max: 2 },
    E { index: 398, name: "IMPOWER", min: 2, max: 2 },
    E { index: 399, name: "IMABS", min: 1, max: 1 },
    E { index: 400, name: "IMSQRT", min: 1, max: 1 },
    E { index: 401, name: "IMLN", min: 1, max: 1 },
    E { index: 402, name: "IMLOG2", min: 1, max: 1 },
    E { index: 403, name: "IMLOG10", min: 1, max: 1 },
    E { index: 404, name: "IMSIN", min: 1, max: 1 },
    E { index: 405, name: "IMCOS", min: 1, max: 1 },
    E { index: 406, name: "IMEXP", min: 1, max: 1 },
    E { index: 407, name: "IMARGUMENT", min: 1, max: 1 },
    E { index: 408, name: "IMCONJUGATE", min: 1, max: 1 },
    E { index: 409, name: "IMAGINARY", min: 1, max: 1 },
    E { index: 410, name: "IMREAL", min: 1, max: 1 },
    E { index: 411, name: "COMPLEX", min: 2, max: 3 },
    E { index: 412, name: "IMSUM", min: 1, max: 255 },
    E { index: 413, name: "IMPRODUCT", min: 1, max: 255 },
    E { index: 414, name: "SERIESSUM", min: 4, max: 4 },
    E { index: 415, name: "FACTDOUBLE", min: 1, max: 1 },
    E { index: 416, name: "SQRTPI", min: 1, max: 1 },
    E { index: 417, name: "QUOTIENT", min: 2, max: 2 },
    E { index: 418, name: "DELTA", min: 1, max: 2 },
    E { index: 419, name: "GESTEP", min: 1, max: 2 },
    E { index: 420, name: "ISEVEN", min: 1, max: 1 },
    E { index: 421, name: "ISODD", min: 1, max: 1 },
    E { index: 422, name: "MROUND", min: 2, max: 2 },
    E { index: 423, name: "ERF", min: 1, max: 2 },
    E { index: 424, name: "ERFC", min: 1, max: 1 },
    E { index: 425, name: "BESSELJ", min: 2, max: 2 },
    E { index: 426, name: "BESSELK", min: 2, max: 2 },
    E { index: 427, name: "BESSELY", min: 2, max: 2 },
    E { index: 428, name: "BESSELI", min: 2, max: 2 },
    E { index: 429, name: "XIRR", min: 2, max: 3 },
    E { index: 430, name: "XNPV", min: 3, max: 3 },
    E { index: 431, name: "PRICEMAT", min: 5, max: 6 },
    E { index: 432, name: "YIELDMAT", min: 5, max: 6 },
    E { index: 433, name: "INTRATE", min: 4, max: 5 },
    E { index: 434, name: "RECEIVED", min: 4, max: 5 },
    E { index: 435, name: "DISC", min: 4, max: 5 },
    E { index: 436, name: "PRICEDISC", min: 4, max: 5 },
    E { index: 437, name: "YIELDDISC", min: 4, max: 5 },
    E { index: 438, name: "TBILLEQ", min: 3, max: 3 },
    E { index: 439, name: "TBILLPRICE", min: 3, max: 3 },
    E { index: 440, name: "TBILLYIELD", min: 3, max: 3 },
    E { index: 441, name: "PRICE", min: 6, max: 7 },
    E { index: 442, name: "YIELD", min: 6, max: 7 },
    E { index: 443, name: "DOLLARDE", min: 2, max: 2 },
    E { index: 444, name: "DOLLARFR", min: 2, max: 2 },
    E { index: 445, name: "NOMINAL", min: 2, max: 2 },
    E { index: 446, name: "EFFECT", min: 2, max: 2 },
    E { index: 447, name: "CUMPRINC", min: 6, max: 6 },
    E { index: 448, name: "CUMIPMT", min: 6, max: 6 },
    E { index: 449, name: "EDATE", min: 2, max: 2 },
    E { index: 450, name: "EOMONTH", min: 2, max: 2 },
    E { index: 451, name: "YEARFRAC", min: 2, max: 3 },
    E { index: 452, name: "COUPDAYBS", min: 3, max: 4 },
    E { index: 453, name: "COUPDAYS", min: 3, max: 4 },
    E { index: 454, name: "COUPDAYSNC", min: 3, max: 4 },
    E { index: 455, name: "COUPNCD", min: 3, max: 4 },
    E { index: 456, name: "COUPNUM", min: 3, max: 4 },
    E { index: 457, name: "COUPPCD", min: 3, max: 4 },
    E { index: 458, name: "DURATION", min: 5, max: 6 },
    E { index: 459, name: "MDURATION", min: 5, max: 6 },
    E { index: 460, name: "ODDLPRICE", min: 7, max: 8 },
    E { index: 461, name: "ODDLYIELD", min: 8, max: 9 },
    E { index: 462, name: "ODDFPRICE", min: 8, max: 9 },
    E { index: 463, name: "ODDFYIELD", min: 8, max: 9 },
    E { index: 464, name: "RANDBETWEEN", min: 2, max: 2 },
    E { index: 465, name: "WEEKNUM", min: 1, max: 2 },
    E { index: 466, name: "AMORDEGRC", min: 6, max: 7 },
    E { index: 467, name: "AMORLINC", min: 6, max: 7 },
    E { index: 469, name: "ACCRINT", min: 6, max: 8 },
    E { index: 470, name: "ACCRINTM", min: 4, max: 5 },
    E { index: 471, name: "WORKDAY", min: 2, max: 3 },
    E { index: 472, name: "NETWORKDAYS", min: 2, max: 3 },
    E { index: 473, name: "GCD", min: 1, max: 255 },
    E { index: 474, name: "MULTINOMIAL", min: 1, max: 255 },
    E { index: 475, name: "LCM", min: 1, max: 255 },
    E { index: 476, name: "FVSCHEDULE", min: 2, max: 2 },
    E { index: 477, name: "CUBEKPIMEMBER", min: 3, max: 4 },
    E { index: 478, name: "CUBESET", min: 2, max: 5 },
    E { index: 479, name: "CUBESETCOUNT", min: 1, max: 1 },
    E { index: 480, name: "IFERROR", min: 2, max: 2 },
    E { index: 481, name: "COUNTIFS", min: 2, max: 254 },
    E { index: 482, name: "SUMIFS", min: 3, max: 255 },
    E { index: 483, name: "AVERAGEIF", min: 2, max: 3 },
    E { index: 484, name: "AVERAGEIFS", min: 3, max: 255 },
];

/// The BIFF8 function `name` (upper case).
#[must_use]
pub fn biff8_by_name(name: &str) -> Option<&'static Biff8Function> {
    BIFF8.iter().find(|function| function.name == name)
}

/// The BIFF8 function at Ftab `index`.
#[must_use]
pub fn biff8_by_index(index: u16) -> Option<&'static Biff8Function> {
    BIFF8
        .binary_search_by_key(&index, |function| function.index)
        .ok()
        .and_then(|position| BIFF8.get(position))
}

/// Parameter and return classes for a BIFF12 worksheet function. The
/// earlier Ftab entries retain their BIFF8 signatures. BIFF12 arity
/// limits are checked separately by the XLSB parser and writer.
#[must_use]
pub fn biff12_signature(index: u16) -> Option<Biff8Function> {
    if let Some(function) = biff8_by_index(index) {
        let mut result = *function;
        match index {
            244 => result.volatile = true,                                  // INFO
            358 => result.params = &[C::Reference, C::Reference, C::Value], // GETPIVOTDATA
            _ => {},
        }
        return Some(result);
    }
    let position = BIFF12_ONLY.binary_search_by_key(&index, |f| f.index).ok()?;
    let f = BIFF12_ONLY[position];
    Some(F {
        index,
        name: f.name,
        min: f.min,
        max: f.max,
        returns: C::Value,
        params: match index {
            380 | 480 => &[C::Value, C::Reference], // CUBEVALUE, IFERROR
            381 | 478 => &[C::Value, C::Reference, C::Value],
            384..=476 => &[C::Reference], // Analysis ToolPak
            481 => &[C::Reference, C::Value],
            483 => &[C::Reference, C::Value, C::Reference],
            482 | 484 => &[C::Reference, C::Reference, C::Value],
            _ => &[C::Value],
        },
        volatile: index == 464, // RANDBETWEEN
    })
}

/// The BIFF12 Ftab index and arity of `name` (upper case).
#[must_use]
pub fn biff12_by_name(name: &str) -> Option<(u16, u8, u8)> {
    biff8_by_name(name)
        .map(|function| (function.index, function.min, function.max))
        .or_else(|| {
            BIFF12_ONLY
                .iter()
                .find(|function| function.name == name)
                .map(|function| (function.index, function.min, function.max))
        })
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn tables_are_consistent() {
        for (position, function) in BIFF8.iter().enumerate() {
            assert!(function.min <= function.max, "{}", function.name);
            assert_eq!(biff8_by_index(function.index), Some(function));
            assert!(
                BIFF8[..position]
                    .iter()
                    .all(|other| other.name != function.name),
                "{} twice",
                function.name
            );
        }
        assert_eq!(biff8_by_name("SUM").map(|f| f.index), Some(4));
        assert_eq!(biff12_by_name("IFERROR"), Some((480, 2, 2)));
        assert!(biff8_by_name("IFERROR").is_none());
        assert_eq!(
            biff8_by_name("VLOOKUP").map(|f| f.param(0)),
            Some(Class::Value)
        );
    }
}
