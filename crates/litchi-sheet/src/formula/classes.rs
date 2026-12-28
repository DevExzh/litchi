//! The operand class of every token, as Excel chooses it. A wrong class
//! still opens, but Excel then calculates with one cell of a range where the
//! formula needs all of them, or the other way round.
//!
//! The class of a token depends on what its place takes, and that depends on
//! the functions around it. Excel documents only part of this; the rules follow
//! the classes Excel writes when it saves formulas as XLS.

use super::functions::{Biff8Function, Class};

/// Ftab indices of functions with rules of their own.
mod ftab {
    pub(super) const IF: u16 = 1;
    pub(super) const LOOKUP: u16 = 28;
    pub(super) const INDEX: u16 = 29;
    pub(super) const LINEST: u16 = 49;
    pub(super) const TREND: u16 = 50;
    pub(super) const LOGEST: u16 = 51;
    pub(super) const GROWTH: u16 = 52;
    pub(super) const MIRR: u16 = 61;
    pub(super) const IRR: u16 = 62;
    pub(super) const MATCH: u16 = 64;
    pub(super) const ROWS: u16 = 76;
    pub(super) const COLUMNS: u16 = 77;
    pub(super) const OFFSET: u16 = 78;
    pub(super) const TRANSPOSE: u16 = 83;
    pub(super) const TYPE: u16 = 86;
    pub(super) const CHOOSE: u16 = 100;
    pub(super) const HLOOKUP: u16 = 101;
    pub(super) const VLOOKUP: u16 = 102;
    pub(super) const CELL: u16 = 125;
    pub(super) const T: u16 = 130;
    pub(super) const N: u16 = 131;
    pub(super) const INDIRECT: u16 = 148;
    pub(super) const FREQUENCY: u16 = 252;
    pub(super) const MODE: u16 = 330;
    pub(super) const HYPERLINK: u16 = 359;
    pub(super) const IFERROR: u16 = 480;
}

/// What a place in a formula takes.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
enum Takes {
    /// One value.
    Value,
    /// References. Anything calculated is one value, or an array in an array
    /// formula.
    Reference,
    /// A reference or one calculated value, also in an array formula.
    Single,
    /// References, or an array of calculated values.
    Vector,
    /// As [`Self::Vector`], but functions below calculate one value. This is
    /// what `MAX` takes in `SUMPRODUCT(MAX(…))`.
    Inner,
    /// The operands of an operator in [`Self::Inner`].
    Operand,
    /// An array, whatever gives it.
    Array,
}

/// A place in a formula.
#[derive(Debug, Clone, Copy)]
#[must_use]
pub struct Slot {
    takes: Takes,
    /// Whether a function around the place goes through many values. It
    /// keeps array constants whole where one value is taken.
    many: bool,
    /// Whether the formula is calculated as an array formula.
    arrays: bool,
}

impl Slot {
    /// The place of a whole formula: a reference for a name or the source of
    /// a list, one value otherwise.
    pub const fn root(reference: bool, arrays: bool) -> Self {
        let takes = if reference {
            Takes::Reference
        } else {
            Takes::Value
        };
        Self {
            takes,
            many: false,
            arrays,
        }
    }

    /// The class of a reference or a name here.
    #[must_use]
    pub const fn reference_class(self) -> Class {
        match self.takes {
            Takes::Value => Class::Value,
            Takes::Reference | Takes::Single | Takes::Vector | Takes::Inner => Class::Reference,
            Takes::Operand | Takes::Array => Class::Array,
        }
    }

    /// The class of an array constant or of a function that gives an array.
    #[must_use]
    pub const fn array_class(self) -> Class {
        match self.takes {
            Takes::Value | Takes::Single if !self.many => Class::Value,
            _ => Class::Array,
        }
    }

    /// The class of a function that gives `returns`.
    #[must_use]
    pub const fn function_class(self, returns: Class) -> Class {
        match (returns, self.takes) {
            (Class::Array, _) => self.array_class(),
            (Class::Reference, _) => self.reference_class(),
            (Class::Value, Takes::Value | Takes::Single) => Class::Value,
            (Class::Value, Takes::Reference) if !self.arrays => Class::Value,
            (Class::Value, _) => Class::Array,
        }
    }

    /// The operands of a reference operator, or the arguments of a function
    /// that a name calls.
    pub const fn references(self) -> Self {
        self.with(Takes::Reference)
    }

    /// The operands of an operator that calculates.
    pub const fn operand(self) -> Self {
        self.with(match self.takes {
            Takes::Value | Takes::Single => Takes::Value,
            Takes::Reference if !self.arrays => Takes::Value,
            Takes::Inner | Takes::Operand => Takes::Operand,
            Takes::Reference | Takes::Vector | Takes::Array => Takes::Array,
        })
    }

    const fn with(self, takes: Takes) -> Self {
        Self { takes, ..self }
    }

    /// Argument `index` of `function`, whose token here has `class`.
    pub fn argument(self, function: &Biff8Function, class: Class, index: usize) -> Self {
        let id = function.index;
        let keeps_arrays = (index == 0
            && matches!(
                id,
                ftab::IF | ftab::CHOOSE | ftab::TRANSPOSE | ftab::TYPE | ftab::IFERROR
            ))
            || (index == 1 && id == ftab::HYPERLINK);
        let mut takes = takes(function, index);
        if self.passes_arrays(function, class) {
            takes = match takes {
                Takes::Value => Takes::Array,
                Takes::Single if database(function) => Takes::Vector,
                Takes::Reference | Takes::Single => Takes::Inner,
                other => other,
            };
        }
        if keeps_arrays && self.arrays {
            takes = Takes::Array;
        }
        let one_at_a_time = match id {
            ftab::VLOOKUP | ftab::HLOOKUP => index == 0 || class != Class::Value,
            ftab::INDEX
            | ftab::LINEST
            | ftab::TREND
            | ftab::LOGEST
            | ftab::GROWTH
            | ftab::OFFSET
            | ftab::INDIRECT => class != Class::Value,
            _ => false,
        };
        Self {
            takes,
            many: self.many && !one_at_a_time
                || keeps_arrays
                || !matches!(takes, Takes::Value | Takes::Single),
            arrays: self.arrays,
        }
    }

    /// A direct range stays a reference. Operators and nested functions
    /// compute one value per element of the range.
    pub const fn vector_argument(self) -> Self {
        Self {
            takes: Takes::Vector,
            many: true,
            arrays: self.arrays,
        }
    }

    /// Argument of a function that the workbook calls by name.
    pub fn named_argument(self, class: Class) -> Self {
        let takes = if class == Class::Array && self.calculates_arrays() {
            Takes::Inner
        } else {
            Takes::Reference
        };
        Self {
            takes,
            many: true,
            arrays: self.arrays,
        }
    }

    /// Whether `function` calculates once for each value of an array.
    fn passes_arrays(self, function: &Biff8Function, class: Class) -> bool {
        match function.index {
            ftab::VLOOKUP | ftab::HLOOKUP | ftab::CELL | ftab::HYPERLINK | ftab::IFERROR => false,
            ftab::OFFSET | ftab::INDIRECT => {
                matches!(self.takes, Takes::Array | Takes::Inner | Takes::Operand)
            },
            _ => {
                function.returns == Class::Value
                    && class == Class::Array
                    && self.calculates_arrays()
            },
        }
    }

    const fn calculates_arrays(self) -> bool {
        self.arrays || !matches!(self.takes, Takes::Inner | Takes::Operand)
    }
}

/// `DSUM` and its relatives, which take a field between two ranges.
fn database(function: &Biff8Function) -> bool {
    matches!(function.index, 40..=45 | 47 | 189 | 195 | 196 | 199 | 235)
}

/// What an argument takes when nothing around the function matters.
fn takes(function: &Biff8Function, index: usize) -> Takes {
    match (function.index, index) {
        (ftab::LOOKUP, 1 | 2)
        | (ftab::TREND | ftab::GROWTH, 0..=2)
        | (ftab::LINEST | ftab::LOGEST | ftab::FREQUENCY, 0 | 1)
        | (ftab::INDEX | ftab::IRR | ftab::MIRR | ftab::ROWS | ftab::COLUMNS, 0) => Takes::Vector,
        (ftab::T | ftab::N, _)
        | (ftab::MATCH, 2)
        | (ftab::LINEST | ftab::LOGEST, _)
        | (ftab::TREND | ftab::GROWTH, _) => Takes::Single,
        (_, 1 | 2) if database(function) => Takes::Single,
        (358, 0 | 1) => Takes::Single, // GETPIVOTDATA
        // Analysis ToolPak functions take individual values except for
        // series, schedules, collections and holiday calendars.
        (412 | 413 | 473..=475, _)
        | (414, 3)
        | (429, 0 | 1)
        | (430, 1 | 2)
        | (471 | 472, 2)
        | (476, 1) => Takes::Reference,
        (384..=476, _) => Takes::Single,
        (ftab::MODE, _) => Takes::Array,
        (ftab::TRANSPOSE, _) => Takes::Value,
        _ => match function.param(index) {
            Class::Reference => Takes::Reference,
            Class::Value => Takes::Value,
            Class::Array => Takes::Array,
        },
    }
}
