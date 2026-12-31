//! Classify a formula at its original coordinates, following scoped names
//! and structured references before walking the reverse dependency graph.

use super::{Dependencies, Key, overlaps};
use crate::Rect;
use crate::formula::{BinaryOp, Expr, Function, SheetScope, Target, UnaryOp, text};
use crate::names::NameScope;
use litchi_core::sheet::shift::{self, Sensitivity, sensitivity};

/// Workbook bindings, borrowed for one transaction.
pub trait Sources {
    fn sheet(&self, name: &str) -> Option<usize>;
    fn definition(&self, scope: NameScope, name: &str, global: bool) -> Option<(NameScope, &str)>;
    fn table(&self, owner: Key, reference: &str) -> Option<(usize, Rect)>;
    fn text_changed(&self, sheet: usize, area: Rect) -> bool;
    /// Whether this span covers a different sequence of original tab identities.
    fn span_changed(&self, _first: usize, _last: usize) -> bool {
        true
    }
}

#[derive(Clone, Copy)]
pub enum Event<'a> {
    Values,
    Sheets {
        rewrites: bool,
    },
    DateSystem,
    Region(usize, &'a [Rect]),
    Sort(usize, Rect, &'a dyn Fn(u32) -> u32),
    Shift {
        sheet: usize,
        rows: bool,
        insert: bool,
        translation: &'a dyn Fn(Rect) -> Option<i64>,
    },
}

#[derive(Clone, Copy, Default)]
enum Usage {
    #[default]
    Value,
    Address,
    Text,
    Visible,
    Aggregate,
}

struct Scan<'a> {
    event: Event<'a>,
    owner: Key,
    graph: &'a mut Dependencies,
    source: &'a dyn Sources,
    hidden: &'a [(usize, u32)],
    names_left: u32,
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

    pub fn trace(
        &self,
        graph: &mut Dependencies,
        owner: Key,
        formula: &str,
        source: &dyn Sources,
        hidden: &[(usize, u32)],
    ) {
        // The common local arithmetic case has one input and no other
        // dependency. Only sorts need its absolute flags.
        if !matches!(self, Self::Sort(..))
            && let Some(at) = arithmetic(formula)
        {
            let input = Rect::single(at);
            if self.translation(owner.0, input).is_none() {
                graph.change(owner);
            }
            graph.reads(owner, owner.0, input);
            return;
        }
        let mut scan = Scan {
            event: *self,
            owner,
            graph,
            source,
            hidden,
            names_left: 128,
        };
        if scan.expression(formula, NameScope::Sheet(owner.0), Usage::Value, 0, false) {
            graph.change(owner);
        }
    }
}

impl Scan<'_> {
    fn expression(
        &mut self,
        formula: &str,
        scope: NameScope,
        usage: Usage,
        depth: u8,
        named: bool,
    ) -> bool {
        if depth > 32 || self.names_left == 0 {
            return true;
        }
        self.names_left -= 1;
        let cache = depth == 0 && formula.contains('[');
        if cache && let Some(parsed) = self.graph.structured.take_if(|e| e.0 == formula) {
            let changed = self.visit(&parsed.1, scope, usage, depth, named);
            self.graph.structured = Some(parsed);
            return changed;
        }
        let Ok(expr) = text::parse(formula) else {
            // For a directly invoked lambda the body and actual arguments
            // are both inputs. Treat the invocation as another argument list
            // to capture omitted arguments and nested calls as well.
            if formula.contains("_xlfn.LAMBDA(") && formula.contains(")(") {
                return self.expression(
                    &formula.replace(")(", ","),
                    scope,
                    usage,
                    depth + 1,
                    named,
                );
            }
            return true;
        };
        let changed = self.visit(&expr, scope, usage, depth, named);
        if cache {
            match &mut self.graph.structured {
                Some(entry) => {
                    formula.clone_into(&mut entry.0);
                    entry.1 = expr;
                },
                slot => *slot = Some(Box::new((formula.to_owned(), expr))),
            }
        }
        changed
    }

    fn visit(
        &mut self,
        expr: &Expr,
        scope: NameScope,
        usage: Usage,
        depth: u8,
        named: bool,
    ) -> bool {
        if depth >= 64 {
            return true;
        }
        let depth = depth + 1;
        // Computed references can select a different position even if
        // the caller and every argument move by exactly the same amount.
        // LET and LAMBDA parameters can themselves hold such references.
        let structural = matches!(
            self.event,
            Event::Shift { .. } | Event::Sort(..) | Event::Region(..)
        );
        if structural
            && matches!(usage, Usage::Address | Usage::Text)
            && match expr {
                Expr::Name(n) => n.name.starts_with("_xlpm.") || n.name.starts_with("_xleta."),
                Expr::Binary(..) | Expr::Call(..) | Expr::Unary(..) | Expr::Percent(..) => true,
                _ => false,
            }
        {
            return true;
        }
        match expr {
            Expr::Reference(r) => {
                if named && relative(r.target) {
                    return true;
                }
                let Some(range) = area(r.target) else {
                    return false;
                };
                let (a, b) = match &r.scope {
                    SheetScope::Local => (self.owner.0, self.owner.0),
                    SheetScope::Sheet(s) => {
                        if s.starts_with('[') && s.contains(']') {
                            return false;
                        }
                        let Some(i) = self.source.sheet(s) else {
                            return true;
                        };
                        (i, i)
                    },
                    SheetScope::Span(first, last) => {
                        let (Some(a), Some(b)) =
                            (self.source.sheet(first), self.source.sheet(last))
                        else {
                            return true;
                        };
                        if matches!(self.event, Event::Sheets { .. })
                            && self.source.span_changed(a, b)
                        {
                            return true;
                        }
                        (a.min(b), a.max(b))
                    },
                    SheetScope::External { .. } | SheetScope::Deleted => return false,
                };
                (a..=b).any(|sheet| {
                    if let Event::Sort(tab, sorted, dest) = self.event {
                        let moved = tab == self.owner.0
                            && sorted.contains(self.owner.1)
                            && dest(self.owner.1.row().get()) != self.owner.1.row().get();
                        // A relative reference can follow its caller out
                        // of bounds even when its original target is outside
                        // the selection. ROW and COLUMN see the new address.
                        if moved
                            && !named
                            && relative_rows(r.target)
                            && matches!(usage, Usage::Address | Usage::Text)
                        {
                            return true;
                        }
                        if !matches!(usage, Usage::Text | Usage::Address) {
                            self.graph.reads(self.owner, sheet, range);
                            if moved && !named {
                                if let Target::Cell(c) = r.target
                                    && !c.row_absolute
                                {
                                    let selected = sheet == tab && sorted.contains(range.start());
                                    let movement = |row| i64::from(dest(row)) - i64::from(row);
                                    return !selected
                                        || movement(c.row) != movement(self.owner.1.row().get());
                                }
                                if relative_rows(r.target) {
                                    return true;
                                }
                            }
                            if sheet != tab || !overlaps(sorted, range) {
                                return false;
                            }
                            if matches!(usage, Usage::Aggregate)
                                && range.start().row() <= sorted.start().row()
                                && range.end().0 >= sorted.end().0
                            {
                                return false;
                            }
                            return range.rows() != 1
                                || dest(range.start().row().get()) != range.start().row().get();
                        }
                    }
                    self.reference(sheet, range, usage)
                })
            },
            Expr::Name(n) => {
                if n.name.starts_with("_xlpm.")
                    || n.name.starts_with("_xlop.")
                    || n.name.starts_with("_xleta.")
                {
                    return false;
                }
                let (where_, global) = match &n.scope {
                    SheetScope::Local => (scope, true),
                    SheetScope::Sheet(s) => {
                        let Some(i) = self.source.sheet(s) else {
                            return true;
                        };
                        (NameScope::Sheet(i), false)
                    },
                    _ => return true,
                };
                if let Some((where_, body)) = self.source.definition(where_, &n.name, global) {
                    return self.expression(body, where_, usage, depth, true);
                }
                self.table(&n.name, usage)
            },
            Expr::Structured(name) => self.table(name, usage),
            Expr::Call(f, args) => {
                let name = match f {
                    Function::Named(name) => name.as_str(),
                    Function::Custom(n) if matches!(n.scope, SheetScope::External { .. }) => {
                        return true;
                    },
                    Function::Custom(n) => n.name.as_str(),
                };
                let name = name.strip_prefix("_xlfn.").unwrap_or(name);
                let name = name.strip_prefix("_xlws.").unwrap_or(name);
                let rows = !matches!(self.event, Event::Shift { rows: false, .. });
                let use_args = match sensitivity(name, rows) {
                    Sensitivity::Position | Sensitivity::Length | Sensitivity::OtherAxis => {
                        if args.is_empty() {
                            return !matches!(self.event,Event::Shift{rows,..} if rows!=(name=="ROW"))
                                && self
                                    .event
                                    .translation(self.owner.0, Rect::single(self.owner.1))
                                    != Some(0);
                        }
                        Usage::Address
                    },
                    Sensitivity::Aggregate => Usage::Aggregate,
                    Sensitivity::Cell => return true,
                    Sensitivity::Indirect => {
                        let Some((tab, area)) = self.indirect(args, named) else {
                            return true;
                        };
                        // An address built as text does not follow a shift.
                        return self.event.translation(tab, area) != Some(0)
                            || self.reference(tab, area, usage);
                    },
                    Sensitivity::Offset => {
                        return self
                            .offset(args, named)
                            .is_none_or(|(s, r)| self.reference(s, r, usage));
                    },
                    Sensitivity::General => match name {
                        "SHEET" | "SHEETS" => return matches!(self.event, Event::Sheets { .. }),
                        "FORMULATEXT" | "ISFORMULA" => Usage::Text,
                        "ADDRESS"
                            if structural
                                && args
                                    .iter()
                                    .any(|v| matches!(v, Expr::Call(..) | Expr::Binary(..))) =>
                        {
                            return true;
                        },
                        "SUBTOTAL" | "AGGREGATE" => Usage::Visible,
                        "NOW" | "TODAY" | "RAND" | "RANDBETWEEN" | "RANDARRAY" | "INFO" => {
                            return true;
                        },
                        _ if args.len() == 3
                            && let Some(search) = shift::search_range(name) =>
                        {
                            if search == 0
                                && matches!(
                                    self.event,
                                    Event::Values | Event::Sheets { rewrites: false }
                                )
                                && let Some(((_, criteria), (tab, result))) =
                                    self.fixed(&args[0], named).zip(self.fixed(&args[2], named))
                            {
                                let start = result.start();
                                let Some(target) = displaced(
                                    [start.row().get(), start.column().get()],
                                    [0, 0],
                                    [criteria.rows(), criteria.columns()],
                                ) else {
                                    return true;
                                };
                                return self.reference(tab, target, Usage::Value)
                                    || args[..2]
                                        .iter()
                                        .any(|a| self.visit(a, scope, Usage::Value, depth, named));
                            }
                            if implied_range(&args[search], &args[2]) {
                                return true;
                            }
                            Usage::Value
                        },
                        _ => {
                            if matches!(self.event, Event::DateSystem)
                                && (crate::formula::functions::biff12_by_name(name)
                                    .is_some_and(|(id, _, _)| date_sensitive(id))
                                    || matches!(
                                        name,
                                        "DAYS" | "ISOWEEKNUM" | "WORKDAY.INTL" | "NETWORKDAYS.INTL"
                                    ))
                            {
                                return true;
                            }
                            if !name.starts_with("_xlpm.")
                                && let Some((where_, body)) =
                                    self.source.definition(scope, name, true)
                                && self.expression(body, where_, usage, depth, true)
                            {
                                return true;
                            }
                            Usage::Value
                        },
                    },
                };
                args.iter()
                    .any(|a| self.visit(a, scope, use_args, depth, named))
            },
            Expr::Binary(BinaryOp::Intersect, a, b)
                if matches!(
                    self.event,
                    Event::Values | Event::Sheets { rewrites: false }
                ) && let Some(((lhs, a), (rhs, b))) =
                    self.fixed(a, named).zip(self.fixed(b, named)) =>
            {
                let overlap = Rect::at(
                    a.start().row().get().max(b.start().row().get()),
                    a.start().column().get().max(b.start().column().get()),
                    a.end().0.min(b.end().0),
                    a.end().1.min(b.end().1),
                );
                lhs == rhs && overlap.is_ok_and(|area| self.reference(lhs, area, usage))
            },
            Expr::Binary(BinaryOp::Range, a, b) => {
                let Some(((first, lo), (last, hi))) =
                    self.fixed(a, named).zip(self.fixed(b, named))
                else {
                    return true;
                };
                first != last || self.reference(first, lo.union(hi), usage)
            },
            Expr::Binary(_, a, b) => {
                self.visit(a, scope, Usage::Value, depth, named)
                    || self.visit(b, scope, Usage::Value, depth, named)
            },
            Expr::Paren(e) | Expr::Unary(_, e) | Expr::Percent(e) => {
                self.visit(e, scope, usage, depth, named)
            },
            _ => false,
        }
    }
    fn table(&mut self, name: &str, usage: Usage) -> bool {
        let Some((sheet, area)) = self.source.table(self.owner, name) else {
            return true;
        };
        self.reference(sheet, area, usage)
    }
    fn reference(&mut self, sheet: usize, area: Rect, usage: Usage) -> bool {
        let delta = self.event.translation(sheet, area);
        if matches!(usage, Usage::Text) {
            return self.source.text_changed(sheet, area)
                || !matches!(
                    self.event,
                    Event::Values | Event::DateSystem | Event::Sheets { rewrites: false }
                );
        }
        if matches!(usage, Usage::Address) {
            return delta != Some(0);
        }
        self.graph.reads(self.owner, sheet, area);
        let origin = self
            .event
            .translation(self.owner.0, Rect::single(self.owner.1));
        if matches!(usage, Usage::Aggregate)
            && matches!(self.event, Event::Shift { insert: true, .. })
        {
            // Whole-line insertions add only blanks. Aggregates can
            // still lose their result through a changed formula inside.
            return false;
        }
        delta.is_none()
            || matches!(self.event, Event::Sort(..)) && origin.is_none()
            || matches!(usage, Usage::Visible) && visibility_changed(self.hidden, sheet, area)
            || origin != delta
                && area != Rect::single(area.start())
                && !matches!(usage, Usage::Aggregate | Usage::Visible)
    }

    fn fixed(&self, e: &Expr, named: bool) -> Option<(usize, Rect)> {
        match e {
            Expr::Reference(r) if !named || !relative(r.target) => {
                let sheet = match &r.scope {
                    SheetScope::Local => self.owner.0,
                    SheetScope::Sheet(s) => self.source.sheet(s)?,
                    _ => return None,
                };
                Some((sheet, area(r.target)?))
            },
            Expr::Structured(name) => self.source.table(self.owner, name),
            Expr::Call(Function::Named(name), args) if name == "OFFSET" => self.offset(args, named),
            _ => None,
        }
    }

    // A literal address, or a column caption joined to a known row
    // number, can be resolved without evaluating any worksheet values.
    fn indirect(&self, args: &[Expr], named: bool) -> Option<(usize, Rect)> {
        if matches!(self.event, Event::Sheets { .. }) {
            return None;
        }
        match args {
            [Expr::Text(address)] => {
                let expr = text::parse(address).ok()?;
                if !matches!(expr, Expr::Reference(_)) {
                    return None;
                }
                self.fixed(&expr, false)
            },
            [Expr::Binary(BinaryOp::Concat, column, r)] if matches!(self.event, Event::Values) => {
                let Expr::Text(column) = column.as_ref() else {
                    return None;
                };
                let col = crate::Column::from_a1(column).ok()?;
                let (call, delta) = match r.as_ref() {
                    Expr::Binary(BinaryOp::Sub, call, n) => {
                        (call.as_ref(), integer(n)?.checked_neg()?)
                    },
                    Expr::Binary(BinaryOp::Add, call, n) => (call.as_ref(), integer(n)?),
                    call => (call, 0),
                };
                let Expr::Call(Function::Named(name), args) = call else {
                    return None;
                };
                if name != "ROW" {
                    return None;
                }
                let row = match args.as_slice() {
                    [] => self.owner.1.row().get(),
                    [input] => {
                        let (_, range) = self.fixed(input, named)?;
                        if range.rows() != 1 {
                            return None;
                        }
                        range.start().row().get()
                    },
                    _ => return None,
                };
                let at = crate::Cell::at(row.checked_add_signed(delta)?, col.get()).ok()?;
                Some((self.owner.0, Rect::single(at)))
            },
            _ => None,
        }
    }

    fn offset(&self, args: &[Expr], named: bool) -> Option<(usize, Rect)> {
        let [base, dr, dc, rest @ ..] = args else {
            return None;
        };
        let (sheet, base) = match base {
            Expr::Name(n) => {
                let mut scope = NameScope::Sheet(self.owner.0);
                let mut name = n;
                let mut definition;
                // A chain of aliases can stand for one absolute reference.
                let mut left = 32;
                loop {
                    if left == 0 {
                        return None;
                    }
                    left -= 1;
                    let global = match &name.scope {
                        SheetScope::Local => true,
                        SheetScope::Sheet(s) => {
                            scope = NameScope::Sheet(self.source.sheet(s)?);
                            false
                        },
                        _ => return None,
                    };
                    let (home, body) = self.source.definition(scope, &name.name, global)?;
                    scope = home;
                    definition = text::parse(body).ok()?;
                    match &definition {
                        Expr::Name(next) => name = next,
                        direct @ Expr::Reference(_) => break self.fixed(direct, true)?,
                        _ => return None,
                    }
                }
            },
            Expr::Reference(_) => self.fixed(base, named)?,
            _ => return None,
        };
        let size = |i, default| match rest.get(i) {
            None | Some(Expr::Missing) => Some(default),
            Some(v) => u32::try_from(integer(v)?).ok(),
        };
        let target = displaced(
            [base.start().row().get(), base.start().column().get()],
            [integer(dr)?, integer(dc)?],
            [size(0, base.rows())?, size(1, base.columns())?],
        )?;
        let translated = self.event.translation(sheet, base)?;
        (self.event.translation(sheet, target) == Some(translated)).then_some((sheet, target))
    }
}

fn integer(e: &Expr) -> Option<i32> {
    match e {
        Expr::Number(n) if n.fract() == 0.0 => Some(*n as i32),
        Expr::Unary(UnaryOp::Minus, x) => integer(x)?.checked_neg(),
        _ => None,
    }
}

fn relative_rows(t: Target) -> bool {
    match t {
        Target::Cell(c) => !c.row_absolute,
        Target::Area(a, b) | Target::Rows(a, b) => !a.row_absolute || !b.row_absolute,
        _ => false,
    }
}

fn relative(t: Target) -> bool {
    let relative = |c: crate::formula::CellRef| !c.row_absolute || !c.column_absolute;
    match t {
        Target::Cell(a) => relative(a),
        Target::Area(a, b) => relative(a) || relative(b),
        Target::Columns(a, b) => !a.column_absolute || !b.column_absolute,
        Target::Rows(a, b) => !a.row_absolute || !b.row_absolute,
        Target::Error => false,
    }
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
pub fn date_sensitive(index: u16) -> bool {
    matches!(index, 33 | 48 | 65 | 67..=70 | 140 | 220 | 351 | 429..=442 | 449..=472)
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

fn arithmetic(formula: &str) -> Option<crate::Cell> {
    let n = formula
        .bytes()
        .position(|b| !b.is_ascii_alphanumeric() && b != b'$')
        .unwrap_or(formula.len());
    let (address, rest) = formula.split_at(n);
    if !(rest.is_empty()
        || rest.len() > 1
            && matches!(rest.as_bytes()[0], b'+' | b'-' | b'*' | b'/' | b'^')
            && rest.as_bytes()[1..].iter().all(u8::is_ascii_digit))
    {
        return None;
    }
    crate::Cell::from_a1(address).ok()
}

/// OFFSET and conditional sums project a rectangle from the top-left cell.
pub fn displaced(origin: [u32; 2], delta: [i32; 2], size: [u32; 2]) -> Option<Rect> {
    let start = [
        origin[0].checked_add_signed(delta[0])?,
        origin[1].checked_add_signed(delta[1])?,
    ];
    let end = shift::result_end(start, [size[0].checked_sub(1)?, size[1].checked_sub(1)?]);
    Rect::at(
        start[0],
        start[1],
        end[0].checked_add(1)?,
        end[1].checked_add(1)?,
    )
    .ok()
}
