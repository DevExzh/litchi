//! Display computations are applied to complete aggregates, never to source values.

use super::calculate::{Datum, Summary};

/// The calculation displayed in a PivotTable data field.
#[derive(Clone, Copy, Debug, Default, PartialEq, Eq)]
pub enum Display {
    #[default]
    Normal,
    PercentOfTotal,
    PercentOfRow,
    PercentOfCol,
    RunningTotal,
    Index,
    Difference,
    PercentDifference,
}

impl Display {
    /// SpreadsheetML spelling of the calculation.
    pub fn xml(self) -> &'static str {
        match self {
            Self::Normal => "normal",
            Self::PercentOfTotal => "percentOfTotal",
            Self::PercentOfRow => "percentOfRow",
            Self::PercentOfCol => "percentOfCol",
            Self::RunningTotal => "runTotal",
            Self::Index => "index",
            Self::Difference => "difference",
            Self::PercentDifference => "percentDiff",
        }
    }

    pub(in crate::pivot) fn parse(value: &str) -> Option<Self> {
        use Display::*;
        [
            Normal,
            PercentOfTotal,
            PercentOfRow,
            PercentOfCol,
            RunningTotal,
            Index,
            Difference,
            PercentDifference,
        ]
        .into_iter()
        .find(|mode| mode.xml() == value)
    }

    pub(in crate::pivot) fn relative(self) -> bool {
        matches!(
            self,
            Self::RunningTotal | Self::Difference | Self::PercentDifference
        )
    }
}

pub(super) struct Values<'a, 'b> {
    pub cells: &'b [Summary<'a>],
    pub stride: usize,
    pub measures: usize,
    pub counts: bool,
    pub base_hidden: bool,
}

fn ratio<'a>(value: f64, base: Datum<'a>) -> Datum<'a> {
    match base {
        Datum::Number(n) if n != 0.0 => Datum::Number(value / n),
        Datum::Error(e) => Datum::Error(e),
        _ => Datum::Error("#DIV/0!"),
    }
}

impl<'a> Values<'a, '_> {
    pub(super) fn display(
        &self,
        at: usize,
        mode: Display,
        function: &str,
        total: bool,
        grand: bool,
        running: &mut Datum<'a>,
    ) -> Datum<'a> {
        use Datum::*;
        let value = self.cells[at].result(function, total);
        if mode == Display::Normal {
            return value;
        }
        let col = at % self.stride;
        if mode.relative() {
            if grand {
                return Missing;
            }
            if mode == Display::RunningTotal {
                *running = match (*running, value) {
                    (Error(e), _) => Error(e),
                    (Missing, Missing) => Number(0.0),
                    (a, Missing) => a,
                    (Number(a), Number(b)) => Number(a + b),
                    _ => value,
                };
                return *running;
            }
            if self.base_hidden {
                return Error("#N/A");
            }
            if at == col {
                return Missing;
            }
            let base = self.cells[col].result(function, total);
            if mode == Display::PercentDifference {
                return match (value, base) {
                    (Missing, _) => Error("#NULL!"),
                    (Number(a), Number(b)) => ratio(a - b, base),
                    (Error(e), _) | (_, Error(e)) => Error(e),
                    _ => Missing,
                };
            }
            let zero = |v| if matches!(v, Missing) { Number(0.0) } else { v };
            return match (zero(value), zero(base)) {
                (Number(a), Number(b)) => Number(a - b),
                (Error(e), _) | (_, Error(e)) => Error(e),
                _ => Missing,
            };
        }
        let n = match value {
            Number(n) => n,
            Missing => 0.0,
            _ => return value,
        };
        let last_row = self.cells.len() - self.stride;
        let last_col = self.stride - self.measures + col % self.measures;
        let get = |i: usize| self.cells[i].result(function, !self.counts);
        match mode {
            Display::PercentOfTotal => ratio(n, get(last_row + last_col)),
            Display::PercentOfRow => ratio(n, get(at - col + last_col)),
            Display::PercentOfCol => ratio(n, get(last_row + col)),
            _ => match (
                get(last_row + last_col),
                get(at - col + last_col),
                get(last_row + col),
            ) {
                (Number(all), Number(row), Number(col)) => ratio(n * all, Number(row * col)),
                (Error(e), _, _) | (_, Error(e), _) | (_, _, Error(e)) => Error(e),
                _ => Error("#DIV/0!"),
            },
        }
    }
}
