//! Decide which readers can keep their cached values. A reference and its
//! formula are compared at their old coordinates, before moving cell records.

use super::{Dependencies, overlaps};
use crate::formula::{BinaryOp, Expr, Function, SheetScope, Target, functions, text};
use crate::{Cell as Address, Rect};

/// What can have changed besides the explicitly edited cell values.
#[derive(Clone, Copy)]
pub enum Event<'a> {
    /// Authored values, refreshed caches, or named inputs.
    Values,
    /// Value edits with resolved table columns.
    Cells(&'a dyn Fn(&str, &str) -> Option<(usize, Rect)>),
    /// A different date epoch.
    DateSystem,
    /// A replacement at fixed addresses.
    Region(usize, &'a [Rect]),
    /// A sort and its mapping from original rows to destination rows.
    Sort(usize, Rect, &'a dyn Fn(u32) -> u32),
    /// A row or column shift, possibly within a band.
    Shift {
        sheet: usize,
        rows: bool,
        // Translation along the shifted axis, or None for changed contents.
        translation: &'a dyn Fn(Rect) -> Option<i64>,
    },
}

impl Event<'_> {
    fn translation(&self, sheet: usize, area: Rect) -> Option<i64> {
        match self {
            Self::Shift {
                sheet: tab,
                translation,
                ..
            } if *tab == sheet => translation(area),
            Self::Sort(tab, sorted, _) if *tab == sheet && overlaps(*sorted, area) => None,
            Self::Region(tab, areas)
                if *tab == sheet && areas.iter().any(|&r| overlaps(r, area)) =>
            {
                None
            },
            _ => Some(0),
        }
    }

    /// Record links even for uncached intermediates. Changed row visibility
    /// is supplied in ascending (sheet, row) order.
    pub fn scan(
        &self,
        graph: &mut Dependencies,
        owner: (usize, Address),
        formula: &str,
        resolve: &dyn Fn(&str) -> Option<usize>,
        hidden: &[(usize, u32)],
    ) {
        let Ok(expr) = text::parse(formula) else {
            // The parser does not support calling an inline LAMBDA. A
            // calculation over its parameters and literals alone is local.
            if !literal_lambda(formula) {
                graph.change(owner);
            }
            return;
        };
        let origin = self.translation(owner.0, Rect::single(owner.1));
        let mut changed = false;
        let mut position = false;
        let mut visibility = false;
        expr.walk(&mut |node| {
            if changed {
                return;
            }
            changed = match node {
                Expr::Reference(r) => {
                    let tab = match &r.scope {
                        SheetScope::Local => Some(owner.0),
                        // A link into another workbook does not read local values.
                        SheetScope::External { .. } => return,
                        SheetScope::Sheet(name) if name.starts_with('[') && name.contains(']') => return,
                        SheetScope::Sheet(name) => resolve(name),
                        _ => None,
                    };
                    let Some((tab, area)) = tab.zip(area(r.target)) else {
                        changed = true;
                        return;
                    };
                    // ROW and COLUMN observe addresses, not cell contents.
                    if !address_only(&expr) {
                        graph.reads(owner, tab, area);
                    }
                    let delta = self.translation(tab, area);
                    delta.is_none()
                        || matches!(self, Self::Sort(..)) && origin.is_none()
                        || position && delta != Some(0)
                        || visibility && visibility_changed(hidden, tab, area)
                        || origin != delta && !matches!(r.target, Target::Cell(_)) && !aggregate(&expr)
                },
                Expr::Structured(reference) => {
                    // Resolve only the direct Table[Column] form. Other
                    // selectors and changes to table layout are uncertain.
                    let input = reference.strip_suffix(']').and_then(|r| r.split_once('['));
                    if let (Self::Cells(lookup), Some((table, column))) = (self, input)
                        && !column.contains(['[', ']', '#', '@', '\''])
                        && let Some((tab, range)) = lookup(table, column) {
                        graph.reads(owner, tab, range);
                        visibility && visibility_changed(hidden, tab, range)
                    } else {
                        true
                    }
                },
                Expr::Name(name) => !name.name.starts_with("_xlpm."),
                Expr::Call(Function::Custom(_), _) | Expr::Binary(BinaryOp::Range, ..) => true,
                Expr::Call(Function::Named(name), args) => {
                    let name = name.strip_prefix("_xlfn.").unwrap_or(name);
                    match name {
                        "SEQUENCE" | "_xlws.FILTER" | "LET" | "ISFORMULA" => false,
                        "ROW" | "COLUMN" => {
                            let along = !matches!(self, Self::Shift { rows, .. } if *rows != (name == "ROW"));
                            position |= along && !args.is_empty();
                            along && args.is_empty() && origin != Some(0)
                        },
                        "SUBTOTAL" | "AGGREGATE" => {
                            visibility = true;
                            false
                        },
                        "SUMIF" | "AVERAGEIF" | "LOOKUP" if args.len() == 3 => {
                            implied_range(&args[0], &args[2])
                        },
                        _ => functions::biff12_by_name(name)
                            .and_then(|(id, _, _)| functions::biff12_signature(id))
                            .is_none_or(|f| f.volatile || f.macro_only()
                                || matches!(self, Self::DateSystem) && date_sensitive(f.index)),
                    }
                },
                _ => false,
            };
        });
        if changed {
            graph.change(owner);
        }
    }
}

fn literal_lambda(text: &str) -> bool {
    text.strip_prefix("_xlfn.LAMBDA(").is_some_and(|body| {
        body.split(['(', ')', ',', '+', '-', '*', '/', '^', ' '])
            .all(|token| {
                token.is_empty()
                    || token.parse::<f64>().is_ok()
                    || token
                        .strip_prefix("_xlpm.")
                        .is_some_and(|s| s.bytes().all(|b| b.is_ascii_alphanumeric() || b == b'_'))
            })
    })
}

fn address_only(expr: &Expr) -> bool {
    matches!(expr, Expr::Call(Function::Named(name), args)
        if matches!(name.as_str(),"ROW"|"COLUMN"|"ROWS"|"COLUMNS")
            && matches!(args.as_slice(),[Expr::Reference(_)]))
}

fn visibility_changed(hidden: &[(usize, u32)], sheet: usize, area: Rect) -> bool {
    let i = hidden.partition_point(|&k| k < (sheet, area.start().row().get()));
    hidden
        .get(i)
        .is_some_and(|&(tab, row)| sheet == tab && row < area.end().0)
}

// A short result range can extend beyond its written end.
fn implied_range(a: &Expr, b: &Expr) -> bool {
    !matches!((a,b), (Expr::Reference(a), Expr::Reference(b))
        if area(a.target).zip(area(b.target)).is_some_and(|(a,b)| a.rows()==b.rows() && a.columns()==b.columns()))
}

// Excel serial dates, date conversion and formatting, and financial
// functions whose day counts depend on the workbook calendar.
fn date_sensitive(index: u16) -> bool {
    matches!(index, 33 | 48 | 65 | 67..=70 | 140 | 220 | 351 | 429..=442 | 449..=472)
}

fn aggregate(expr: &Expr) -> bool {
    matches!(expr, Expr::Call(Function::Named(name), _) if matches!(name.as_str(),
        "SUM" | "COUNT" | "COUNTA" | "AVERAGE" | "MIN" | "MAX" | "PRODUCT" | "SUBTOTAL" | "AGGREGATE"))
}

fn area(target: Target) -> Option<Rect> {
    let (a, b) = match target {
        Target::Cell(a) => (a, a),
        Target::Rows(a, b) | Target::Columns(a, b) | Target::Area(a, b) => (a, b),
        Target::Error => return None,
    };
    let (top, bottom) = if matches!(target, Target::Columns(..)) {
        (0, crate::ROWS)
    } else {
        (a.row.min(b.row), a.row.max(b.row) + 1)
    };
    let (left, right) = if matches!(target, Target::Rows(..)) {
        (0, crate::COLUMNS)
    } else {
        (a.column.min(b.column), a.column.max(b.column) + 1)
    };
    Rect::at(top, left, bottom, right).ok()
}
