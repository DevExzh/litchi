//! The neutral formula expression tree.
//!
//! Every reader turns its source formula (SpreadsheetML text, BIFF8 `Ptg`
//! tokens or BIFF12 `rgce` tokens) into an [`Expr`], and every writer
//! serializes the tree into its own encoding. References hold resolved,
//! zero-based coordinates; relative references of shared formulas are
//! resolved against their cell before they enter the tree.

pub(crate) mod biff8;
pub(crate) mod functions;
pub(crate) mod text;

/// The largest zero-based row of an Excel 2007+ worksheet.
pub(crate) const MAX_ROW: u32 = 1_048_575;
/// The largest zero-based column of an Excel 2007+ worksheet.
pub(crate) const MAX_COLUMN: u32 = 16_383;

/// A formula error constant.
#[derive(Debug, Clone, Copy, PartialEq, Eq, Hash)]
pub(crate) enum ErrorValue {
    Null,
    Div0,
    Value,
    Ref,
    Name,
    Num,
    NA,
    GettingData,
    Spill,
    Calc,
}

impl ErrorValue {
    /// The error's text, such as `#DIV/0!`.
    pub(crate) const fn text(self) -> &'static str {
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
    pub(crate) fn from_text(text: &str) -> Option<Self> {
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
    pub(crate) const fn code(self) -> u8 {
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
    pub(crate) const fn from_code(code: u8) -> Option<Self> {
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
    pub(crate) const fn in_biff8(self) -> bool {
        self.code() <= 0x2A
    }
}

/// One value of an array constant.
#[derive(Debug, Clone, PartialEq)]
pub(crate) enum Constant {
    Number(f64),
    Text(String),
    Bool(bool),
    Error(ErrorValue),
    Empty,
}

/// One end of a reference.
#[derive(Debug, Clone, Copy, PartialEq, Eq, Hash)]
pub(crate) struct CellRef {
    pub(crate) row: u32,
    pub(crate) column: u32,
    pub(crate) row_absolute: bool,
    pub(crate) column_absolute: bool,
}

impl CellRef {
    pub(crate) const fn new(row: u32, column: u32, row_absolute: bool, column_absolute: bool) -> Self {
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
pub(crate) enum Target {
    Cell(CellRef),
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
pub(crate) enum SheetScope {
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
        book: u32,
        first: Option<String>,
        last: Option<String>,
    },
}

/// A cell or range reference.
#[derive(Debug, Clone, PartialEq, Eq, Hash)]
pub(crate) struct Reference {
    pub(crate) scope: SheetScope,
    pub(crate) target: Target,
}

/// A defined-name operand.
#[derive(Debug, Clone, PartialEq, Eq, Hash)]
pub(crate) struct NameRef {
    /// `Local` for a workbook or own-sheet name, `Sheet` for a qualified
    /// sheet-scoped name, `External` for a name of another workbook.
    pub(crate) scope: SheetScope,
    pub(crate) name: String,
}

/// The function a call invokes.
#[derive(Debug, Clone, PartialEq, Eq, Hash)]
pub(crate) enum Function {
    /// A function known by name, spelled as SpreadsheetML stores it: upper
    /// case, with the `_xlfn.` prefix for functions newer than Excel 2007.
    Named(String),
    /// A user-defined or add-in function called through a name.
    Custom(NameRef),
}

/// A unary prefix operator.
#[derive(Debug, Clone, Copy, PartialEq, Eq, Hash)]
pub(crate) enum UnaryOp {
    Plus,
    Minus,
}

/// A binary operator.
#[derive(Debug, Clone, Copy, PartialEq, Eq, Hash)]
pub(crate) enum BinaryOp {
    Add,
    Sub,
    Mul,
    Div,
    Power,
    Concat,
    Lt,
    Le,
    Eq,
    Ge,
    Gt,
    Ne,
    Range,
    Intersect,
    Union,
}

impl BinaryOp {
    pub(crate) const fn text(self) -> &'static str {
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
    pub(crate) const fn precedence(self) -> u8 {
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
pub(crate) enum Expr {
    Number(f64),
    Text(String),
    Bool(bool),
    Error(ErrorValue),
    /// An array constant, row by row.
    Array(Vec<Vec<Constant>>),
    /// An omitted function argument.
    Missing,
    Reference(Reference),
    Name(NameRef),
    /// A structured table reference, kept as written (`Table1[Column]`).
    Structured(String),
    Call(Function, Vec<Expr>),
    Unary(UnaryOp, Box<Expr>),
    Binary(BinaryOp, Box<Expr>, Box<Expr>),
    Percent(Box<Expr>),
    Paren(Box<Expr>),
}

impl Expr {
    /// Calls `visit` on this node and every node below it.
    pub(crate) fn walk(&self, visit: &mut impl FnMut(&Self)) {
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
    pub(crate) fn walk_mut(&mut self, visit: &mut impl FnMut(&mut Self)) {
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

    /// The formula moved by `rows` and `columns`, as a shared formula is
    /// filled from its anchor: relative parts move, absolute parts stay.
    /// A part moved off the sheet becomes `#REF!`.
    pub(crate) fn shifted(&self, rows: i64, columns: i64) -> Self {
        let mut moved = self.clone();
        if rows == 0 && columns == 0 {
            return moved;
        }
        moved.walk_mut(&mut |node| {
            if let Self::Reference(reference) = node
                && let Some(target) = shift_target(reference.target, rows, columns)
            {
                reference.target = target;
            } else if let Self::Reference(reference) = node {
                reference.target = Target::Error;
            }
        });
        moved
    }

    /// Rewrites areas spanning every row (or column) of the Excel 2007+
    /// grid as whole-column (or whole-row) references.
    pub(crate) fn whole_lines(mut self) -> Self {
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
    pub(crate) fn call_depth(&self) -> usize {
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

fn shift_part(value: u32, absolute: bool, delta: i64, maximum: u32) -> Option<u32> {
    if absolute {
        return Some(value);
    }
    let moved = i64::from(value).checked_add(delta)?;
    u32::try_from(moved).ok().filter(|moved| *moved <= maximum)
}

fn shift_cell(cell: CellRef, rows: i64, columns: i64) -> Option<CellRef> {
    Some(CellRef {
        row: shift_part(cell.row, cell.row_absolute, rows, MAX_ROW)?,
        column: shift_part(cell.column, cell.column_absolute, columns, MAX_COLUMN)?,
        ..cell
    })
}

fn shift_target(target: Target, rows: i64, columns: i64) -> Option<Target> {
    Some(match target {
        Target::Cell(cell) => Target::Cell(shift_cell(cell, rows, columns)?),
        Target::Area(first, last) => Target::Area(
            shift_cell(first, rows, columns)?,
            shift_cell(last, rows, columns)?,
        ),
        Target::Columns(first, last) => Target::Columns(
            shift_cell(first, 0, columns)?,
            shift_cell(last, 0, columns)?,
        ),
        Target::Rows(first, last) => {
            Target::Rows(shift_cell(first, rows, 0)?, shift_cell(last, rows, 0)?)
        },
        Target::Error => Target::Error,
    })
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn shifting_moves_relative_parts_only() {
        let formula = text::parse("A1+$B2+C$3+$D$4").unwrap();
        let moved = formula.shifted(1, 2);
        assert_eq!(text::print(&moved), "C2+$B3+E$3+$D$4");
        let off = text::parse("A1").unwrap().shifted(-1, 0);
        assert_eq!(text::print(&off), "#REF!");
    }

    #[test]
    fn error_codes_round_trip() {
        for code in [0x00, 0x07, 0x0F, 0x17, 0x1D, 0x24, 0x2A, 0x2B] {
            let error = ErrorValue::from_code(code).unwrap();
            assert_eq!(error.code(), code);
            assert_eq!(ErrorValue::from_text(error.text()), Some(error));
        }
    }
}
