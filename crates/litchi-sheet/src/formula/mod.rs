//! A format-neutral formula expression tree.
//!
//! Format crates decode their stored formulas (SpreadsheetML text, BIFF8
//! `Ptg` tokens, BIFF12 `rgce` tokens) into an [`Expr`] and encode an
//! [`Expr`] back into their own token or text form, so a formula can move
//! between formats without passing through text. References hold resolved,
//! zero-based coordinates; relative references of shared formulas are
//! resolved against their cell before they enter the tree.

pub mod functions;
pub mod text;

/// The largest zero-based row of an Excel 2007+ worksheet.
pub const MAX_ROW: u32 = crate::ROWS - 1;
/// The largest zero-based column of an Excel 2007+ worksheet.
pub const MAX_COLUMN: u32 = crate::COLUMNS - 1;

/// A formula error constant.
#[derive(Debug, Clone, Copy, PartialEq, Eq, Hash)]
pub enum ErrorValue {
    /// `#NULL!`: an empty intersection.
    Null,
    /// `#DIV/0!`: division by zero.
    Div0,
    /// `#VALUE!`: an operand of the wrong type.
    Value,
    /// `#REF!`: an invalid reference.
    Ref,
    /// `#NAME?`: an unknown name or function.
    Name,
    /// `#NUM!`: an invalid number.
    Num,
    /// `#N/A`: a value is not available.
    NA,
    /// `#GETTING_DATA`: a value is still being calculated.
    GettingData,
    /// `#SPILL!`: a dynamic array cannot spill.
    Spill,
    /// `#CALC!`: a calculation error.
    Calc,
}

impl ErrorValue {
    /// The error's text, such as `#DIV/0!`.
    #[must_use]
    pub const fn text(self) -> &'static str {
        match self {
            Self::Null => "#NULL!",
            Self::Div0 => "#DIV/0!",
            Self::Value => "#VALUE!",
            Self::Ref => "#REF!",
            Self::Name => "#NAME?",
            Self::Num => "#NUM!",
            Self::NA => "#N/A",
            Self::GettingData => "#GETTING_DATA",
            Self::Spill => "#SPILL!",
            Self::Calc => "#CALC!",
        }
    }

    /// The error a text names, compared case-insensitively.
    #[must_use]
    pub fn from_text(text: &str) -> Option<Self> {
        const ALL: [ErrorValue; 10] = [
            ErrorValue::Null,
            ErrorValue::Div0,
            ErrorValue::Value,
            ErrorValue::Ref,
            ErrorValue::Name,
            ErrorValue::Num,
            ErrorValue::NA,
            ErrorValue::GettingData,
            ErrorValue::Spill,
            ErrorValue::Calc,
        ];
        ALL.into_iter()
            .find(|error| error.text().eq_ignore_ascii_case(text))
    }

    /// The BIFF error code (`BErr`), shared by BIFF8 and BIFF12.
    #[must_use]
    pub const fn code(self) -> u8 {
        match self {
            Self::Null => 0x00,
            Self::Div0 => 0x07,
            Self::Value => 0x0F,
            Self::Ref => 0x17,
            Self::Name => 0x1D,
            Self::Num => 0x24,
            Self::NA => 0x2A,
            Self::GettingData => 0x2B,
            Self::Spill => 0x2C,
            Self::Calc => 0x2D,
        }
    }

    /// The error of a BIFF error code.
    #[must_use]
    pub const fn from_code(code: u8) -> Option<Self> {
        Some(match code {
            0x00 => Self::Null,
            0x07 => Self::Div0,
            0x0F => Self::Value,
            0x17 => Self::Ref,
            0x1D => Self::Name,
            0x24 => Self::Num,
            0x2A => Self::NA,
            0x2B => Self::GettingData,
            0x2C => Self::Spill,
            0x2D => Self::Calc,
            _ => return None,
        })
    }

    /// Whether BIFF8 has this error code.
    #[must_use]
    pub const fn in_biff8(self) -> bool {
        self.code() <= 0x2A
    }
}

/// One value of an array constant.
#[derive(Debug, Clone, PartialEq)]
pub enum Constant {
    /// A number.
    Number(f64),
    /// A string.
    Text(String),
    /// A logical value.
    Bool(bool),
    /// An error value.
    Error(ErrorValue),
    /// An empty element.
    Empty,
}

/// One end of a reference.
#[derive(Debug, Clone, Copy, PartialEq, Eq, Hash)]
pub struct CellRef {
    /// Zero-based row.
    pub row: u32,
    /// Zero-based column.
    pub column: u32,
    /// Whether the row is absolute (`$1`).
    pub row_absolute: bool,
    /// Whether the column is absolute (`$A`).
    pub column_absolute: bool,
}

impl CellRef {
    /// A reference end at `row`, `column` with the given absolute flags.
    #[must_use]
    pub const fn new(
        row: u32,
        column: u32,
        row_absolute: bool,
        column_absolute: bool,
    ) -> Self {
        Self {
            row,
            column,
            row_absolute,
            column_absolute,
        }
    }
}

/// What a reference points at.
#[derive(Debug, Clone, Copy, PartialEq, Eq, Hash)]
pub enum Target {
    /// One cell.
    Cell(CellRef),
    /// A rectangular area between two corners.
    Area(CellRef, CellRef),
    /// Whole columns; only the column parts of the ends count.
    Columns(CellRef, CellRef),
    /// Whole rows; only the row parts of the ends count.
    Rows(CellRef, CellRef),
    /// A deleted reference (`#REF!`).
    Error,
}

/// The sheet part of a reference or name.
#[derive(Debug, Clone, PartialEq, Eq, Hash)]
pub enum SheetScope {
    /// The sheet the formula is on.
    Local,
    /// A sheet of this workbook.
    Sheet(String),
    /// A span of sheets of this workbook.
    Span(String, String),
    /// A deleted sheet (`#REF!` as sheet).
    Deleted,
    /// An external workbook, by one-based index into the workbook's
    /// external book list, with optional sheet names.
    External {
        /// One-based index into the workbook's external book list.
        book: u32,
        /// The first (or only) sheet, if any.
        first: Option<String>,
        /// The last sheet of a span.
        last: Option<String>,
    },
}

/// A cell or range reference.
#[derive(Debug, Clone, PartialEq, Eq, Hash)]
pub struct Reference {
    /// The sheet the reference points into.
    pub scope: SheetScope,
    /// The cells it points at.
    pub target: Target,
}

/// A defined-name operand.
#[derive(Debug, Clone, PartialEq, Eq, Hash)]
pub struct NameRef {
    /// `Local` for a workbook or own-sheet name, `Sheet` for a qualified
    /// sheet-scoped name, `External` for a name of another workbook.
    pub scope: SheetScope,
    /// The name as written.
    pub name: String,
}

/// The function a call invokes.
#[derive(Debug, Clone, PartialEq, Eq, Hash)]
pub enum Function {
    /// A function known by name, spelled as SpreadsheetML stores it: upper
    /// case, with the `_xlfn.` prefix for functions newer than Excel 2007.
    Named(String),
    /// A user-defined or add-in function called through a name.
    Custom(NameRef),
}

/// A unary prefix operator.
#[derive(Debug, Clone, Copy, PartialEq, Eq, Hash)]
pub enum UnaryOp {
    /// `+x`.
    Plus,
    /// `-x`.
    Minus,
}

/// A binary operator.
#[derive(Debug, Clone, Copy, PartialEq, Eq, Hash)]
pub enum BinaryOp {
    /// `+`.
    Add,
    /// `-`.
    Sub,
    /// `*`.
    Mul,
    /// `/`.
    Div,
    /// `^`.
    Power,
    /// `&`.
    Concat,
    /// `<`.
    Lt,
    /// `<=`.
    Le,
    /// `=`.
    Eq,
    /// `>=`.
    Ge,
    /// `>`.
    Gt,
    /// `<>`.
    Ne,
    /// `:`, the range operator.
    Range,
    /// A space, the intersection operator.
    Intersect,
    /// `,`, the union operator.
    Union,
}

impl BinaryOp {
    /// The operator as SpreadsheetML formula text writes it.
    #[must_use]
    pub const fn text(self) -> &'static str {
        match self {
            Self::Add => "+",
            Self::Sub => "-",
            Self::Mul => "*",
            Self::Div => "/",
            Self::Power => "^",
            Self::Concat => "&",
            Self::Lt => "<",
            Self::Le => "<=",
            Self::Eq => "=",
            Self::Ge => ">=",
            Self::Gt => ">",
            Self::Ne => "<>",
            Self::Range => ":",
            Self::Intersect => " ",
            Self::Union => ",",
        }
    }

    /// Binding strength; higher binds tighter.
    #[must_use]
    pub const fn precedence(self) -> u8 {
        match self {
            Self::Range => 10,
            Self::Intersect => 9,
            Self::Union => 8,
            Self::Power => 5,
            Self::Mul | Self::Div => 4,
            Self::Add | Self::Sub => 3,
            Self::Concat => 2,
            Self::Lt | Self::Le | Self::Eq | Self::Ge | Self::Gt | Self::Ne => 1,
        }
    }
}

/// A formula expression.
#[derive(Debug, Clone, PartialEq)]
pub enum Expr {
    /// A number constant.
    Number(f64),
    /// A string constant.
    Text(String),
    /// A logical constant.
    Bool(bool),
    /// An error constant.
    Error(ErrorValue),
    /// An array constant, row by row.
    Array(Vec<Vec<Constant>>),
    /// An omitted function argument.
    Missing,
    /// A cell or range reference.
    Reference(Reference),
    /// A defined name.
    Name(NameRef),
    /// A structured table reference, kept as written (`Table1[Column]`).
    Structured(String),
    /// A function call with its arguments.
    Call(Function, Vec<Expr>),
    /// A unary prefix operation.
    Unary(UnaryOp, Box<Expr>),
    /// A binary operation.
    Binary(BinaryOp, Box<Expr>, Box<Expr>),
    /// A postfix percent (`x%`).
    Percent(Box<Expr>),
    /// Parentheses kept as written.
    Paren(Box<Expr>),
}

impl Expr {
    /// Calls `visit` on this node and every node below it.
    pub fn walk(&self, visit: &mut impl FnMut(&Self)) {
        visit(self);
        match self {
            Self::Call(_, arguments) => {
                for argument in arguments {
                    argument.walk(visit);
                }
            },
            Self::Unary(_, operand) | Self::Percent(operand) | Self::Paren(operand) => {
                operand.walk(visit);
            },
            Self::Binary(_, left, right) => {
                left.walk(visit);
                right.walk(visit);
            },
            _ => {},
        }
    }

    /// Calls `visit` mutably on every node, children first.
    pub fn walk_mut(&mut self, visit: &mut impl FnMut(&mut Self)) {
        match self {
            Self::Call(_, arguments) => {
                for argument in arguments {
                    argument.walk_mut(visit);
                }
            },
            Self::Unary(_, operand) | Self::Percent(operand) | Self::Paren(operand) => {
                operand.walk_mut(visit);
            },
            Self::Binary(_, left, right) => {
                left.walk_mut(visit);
                right.walk_mut(visit);
            },
            _ => {},
        }
        visit(self);
    }

    /// Rewrites areas spanning every row (or column) of the Excel 2007+
    /// grid as whole-column (or whole-row) references.
    #[must_use]
    pub fn whole_lines(mut self) -> Self {
        self.walk_mut(&mut |node| {
            if let Self::Reference(reference) = node
                && let Target::Area(first, last) = reference.target
            {
                if first.row == 0 && last.row == MAX_ROW {
                    reference.target = Target::Columns(first, last);
                } else if first.column == 0 && last.column == MAX_COLUMN {
                    reference.target = Target::Rows(first, last);
                }
            }
        });
        self
    }

    /// The largest nesting depth of function calls.
    #[must_use]
    pub fn call_depth(&self) -> usize {
        match self {
            Self::Call(_, arguments) => {
                1 + arguments.iter().map(Self::call_depth).max().unwrap_or(0)
            },
            Self::Unary(_, operand) | Self::Percent(operand) | Self::Paren(operand) => {
                operand.call_depth()
            },
            Self::Binary(_, left, right) => left.call_depth().max(right.call_depth()),
            _ => 0,
        }
    }
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn error_codes_round_trip() {
        for code in [0x00, 0x07, 0x0F, 0x17, 0x1D, 0x24, 0x2A, 0x2B] {
            let error = ErrorValue::from_code(code).unwrap();
            assert_eq!(error.code(), code);
            assert_eq!(ErrorValue::from_text(error.text()), Some(error));
        }
    }
}
