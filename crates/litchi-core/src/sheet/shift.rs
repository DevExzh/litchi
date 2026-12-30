//! How an inserted, removed or moved line affects direct formula arguments.

#[doc(hidden)]
pub mod readers;

/// The sensitivity of a function to a change along one axis of the grid.
#[derive(Clone, Copy, Debug, Eq, PartialEq)]
pub enum Sensitivity {
    /// A direct range ignores newly inserted blanks.
    Aggregate,
    /// Reads a coordinate on the edited axis, defaulting to the caller's.
    Position,
    /// Reads the length of a range on the edited axis.
    Length,
    /// Reads a coordinate or length on the other axis.
    OtherAxis,
    /// Reads cell metadata, optionally at a supplied reference.
    Cell,
    /// Reads a range displaced from a base reference.
    Offset,
    /// Reads a reference resolved from text.
    Indirect,
    /// May depend on the shape or ordering of an argument.
    General,
}

/// Classify a worksheet function by its uppercase name for a row or column edit.
#[must_use]
pub fn sensitivity(name: &str, rows: bool) -> Sensitivity {
    use Sensitivity::*;
    match name {
        "ROW" if rows => Position,
        "COLUMN" if !rows => Position,
        "ROWS" if rows => Length,
        "COLUMNS" if !rows => Length,
        "ROW" | "COLUMN" | "ROWS" | "COLUMNS" => OtherAxis,
        "CELL" | "GET.CELL" => Cell,
        "OFFSET" => Offset,
        "INDIRECT" => Indirect,
        "COUNT" | "SUM" | "AVERAGE" | "MIN" | "MAX" | "STDEV" | "AND" | "OR" | "VAR" | "COUNTA"
        | "PRODUCT" | "STDEVP" | "VARP" | "MEDIAN" | "AVEDEV" | "DEVSQ" | "GEOMEAN" | "HARMEAN"
        | "SUMSQ" | "KURT" | "SKEW" | "AVERAGEA" | "MAXA" | "MINA" | "STDEVPA" | "VARPA"
        | "STDEVA" | "VARA" => Aggregate,
        _ => General,
    }
}

/// Index of the range that determines the shape of the third argument.
#[doc(hidden)]
pub fn search_range(name: &str) -> Option<usize> {
    match name {
        "LOOKUP" => Some(1),
        "SUMIF" | "AVERAGEIF" => Some(0),
        _ => None,
    }
}

/// Inclusive result bounds for a projected range.
#[doc(hidden)]
pub fn result_end(start: [u32; 2], span: [u32; 2]) -> [u32; 2] {
    [0, 1].map(|d| start[d].saturating_add(span[d]))
}
