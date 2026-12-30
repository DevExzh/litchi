//! A note's caption has absolute coordinates even though its parent cell
//! moves. Change just the affected coordinate, leaving the pointer and size.

use super::super::{Styles, Target};
use super::{Action, Change, Grid, Result, sf};
use sf::invalid_error;

/// Insertions are ordered by the boundary in the original sheet. Store
/// cumulative distances once for all notes, including repeated rows.
#[derive(Default)]
pub(super) struct Offsets {
    inserts: Vec<(u32, Option<String>, Option<f64>)>,
    removed: Option<f64>,
    moved: Option<f64>,
}

impl Offsets {
    pub(super) fn style(&self, at: u32) -> Option<&str> {
        let i = self.inserts.partition_point(|p| p.0 < at);
        self.inserts
            .get(i)
            .filter(|p| p.0 == at)
            .and_then(|p| p.1.as_deref())
    }

    fn read(grid: &Grid<'_>, change: Change<'_>, rows: bool) -> Result<Self> {
        let runs = sf::line_runs(grid.xml, grid.spans, grid.table, rows)?;
        let styles = Styles::read(grid.xml)?;
        let target = if rows {
            Target::Row(0)
        } else {
            Target::Column(0)
        };
        let dimension = |at: u32| -> Result<Option<(String, f64)>> {
            let i = runs.partition_point(|r| r.first.saturating_add(r.repeat) <= at);
            let Some(run) = runs.get(i) else {
                return Ok(None);
            };
            let Some(name) = sf::attribute(grid.xml, &grid.spans[run.span], b"table:style-name")?
            else {
                return Ok(None);
            };
            Ok(styles
                .get(target, &name)
                .and_then(|s| s.size_cm)
                .map(|size| (name, size)))
        };
        let mut plan = Self::default();
        let cuts = match change {
            Change::InsertRows(at) => at,
            Change::Line {
                action: Action::Insert(ref at),
                ..
            } => std::slice::from_ref(at),
            Change::Line { action, .. } => {
                let from = match action {
                    Action::Remove(n) => n,
                    Action::Move { from, to } => {
                        let (lo, hi, sign) = if from < to {
                            (from + 1, to + 1, 1.)
                        } else {
                            (to, from, -1.)
                        };
                        let mut cursor = lo;
                        let mut delta = 0.;
                        for run in &runs {
                            let end = hi.min(run.first.saturating_add(run.repeat));
                            if end <= cursor {
                                continue;
                            }
                            let Some((_, size)) = dimension(cursor)? else {
                                break;
                            };
                            delta += sign * f64::from(end - cursor) * size;
                            cursor = end;
                            if end == hi {
                                break;
                            }
                        }
                        if cursor == hi {
                            plan.moved = Some(delta);
                        }
                        from
                    },
                    _ => return Ok(plan),
                };
                plan.removed = dimension(from)?.map(|(_, v)| v);
                return Ok(plan);
            },
            _ => return Ok(plan),
        };
        let mut sum = Some(0.);
        for group in cuts.chunk_by(|a, b| a == b) {
            let at = group[0];
            // Calc uses the preceding height and the following width.
            let source = if rows { at.saturating_sub(1) } else { at };
            let (name, size) = dimension(source)?.unzip();
            sum = sum.zip(size).map(|(old, n)| old + n * group.len() as f64);
            plan.inserts.push((at, name, sum));
        }
        Ok(plan)
    }
}

pub(super) fn shift(
    plan: &mut Option<Offsets>,
    grid: &Grid<'_>,
    change: Change<'_>,
    rows: bool,
    at: u32,
    value: &str,
) -> Result<String> {
    let Some((to, _)) = change.range(at, at) else {
        return Ok(value.into());
    };
    if at == to {
        return Ok(value.into());
    }
    if plan.is_none() {
        *plan = Some(Offsets::read(grid, change, rows)?);
    }
    let unknown = || {
        invalid_error(
            "cannot determine the ODS note position. Set an explicit row height or column width first",
        )
    };
    let plan = plan.as_ref().ok_or_else(unknown)?;
    let delta = match change {
        Change::Line {
            action: Action::Move { from, .. },
            ..
        } if at == from => plan.moved,
        Change::Line {
            action: Action::Remove(_) | Action::Move { .. },
            ..
        } => plan.removed.map(|v| if to < at { -v } else { v }),
        _ => plan.inserts[..plan.inserts.partition_point(|p| p.0 <= at)]
            .last()
            .and_then(|p| p.2),
    }
    .ok_or_else(unknown)?;
    let new = sf::length_cm(value).ok_or_else(unknown)? + delta;
    if !new.is_finite() {
        return Err(unknown());
    }
    Ok(sf::cm(new.max(0.0)))
}
