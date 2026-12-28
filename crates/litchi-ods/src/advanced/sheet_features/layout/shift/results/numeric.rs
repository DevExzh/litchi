//! Exact numeric results for direct references and constant selectors.
//! Never use another formula's cache as data. Leave text comparisons, names,
//! arrays and larger searches to the spreadsheet application.

use super::{Action, Area, Change, Formula, Grid, Results, body, sf};

impl Results {
    fn read(
        &self,
        grid: &Grid<'_>,
        sheet: usize,
        mut p: [u32; 2],
        change: Change<'_>,
    ) -> Option<Option<f64>> {
        // Matrix followers have values but no formula of their own.
        if self.matrices.binary_search(&sheet).is_ok() {
            return None;
        }
        let d = usize::from(change.rows() == Some(false));
        if sheet == self.target {
            p[d] = match change {
                Change::Line {
                    action: Action::Insert(at),
                    ..
                } if at == p[d] => return Some(None),
                Change::Line { action, .. } => match action {
                    Action::Insert(i) => Action::Remove(i),
                    Action::Remove(i) => Action::Insert(i),
                    Action::Move { from, to } => Action::Move { from: to, to: from },
                }
                .point(p[d])?,
                Change::InsertRows(lines) => {
                    let mut n = p[d];
                    for &line in lines {
                        if n < line {
                            break;
                        }
                        if n == line {
                            return Some(None);
                        }
                        n -= 1;
                    }
                    n
                },
                _ => return None,
            }
        }
        let i = self.cells.partition_point(|(a, _)| {
            a.sheet < sheet
                || a.sheet == sheet && (a.hi[0] < p[0] || a.lo[0] <= p[0] && a.hi[1] < p[1])
        });
        let Some(&(area, span)) = self.cells.get(i).filter(|(a, _)| {
            a.overlaps(Area {
                sheet,
                lo: p,
                hi: p,
            })
        }) else {
            return Some(None);
        };
        let s = &grid.spans[span];
        let tag = &grid.xml[s.start..s.tag_end];
        if tag.contains("table:formula")
            || area.sheet != sheet
            || sf::attribute(grid.xml, s, b"office:value-type").ok()?? != "float"
        {
            return None;
        }
        let v = sf::attribute(grid.xml, s, b"office:value")
            .ok()??
            .parse::<f64>()
            .ok()?;
        v.is_finite().then_some(Some(v))
    }

    pub(super) fn number(&self, grid: &Grid<'_>, f: &Formula, change: Change<'_>) -> Option<f64> {
        let (name, args) = body(&f.text).strip_suffix(')')?.split_once('(')?;
        let d = usize::from(change.rows() == Some(false));
        let name = name.trim().to_ascii_uppercase();
        let name = name.as_str();
        if args.trim().is_empty() && matches!(name, "ROW" | "COLUMN") {
            if f.at.lo[d] != f.at.hi[d] {
                return None;
            }
            return Some(f64::from(change.range(f.at.lo[d], f.at.lo[d])?.0 + 1));
        }
        let mut parts = args.split(';').map(str::trim);
        let first = parts.next()?;
        let seek = matches!(name, "MATCH" | "VLOOKUP" | "HLOOKUP");
        let reference = if seek { parts.next()? } else { first };
        if !reference.starts_with('[') || !reference.ends_with(']') {
            return None;
        }
        if f.at.lo != f.at.hi && super::super::references::relative(reference) {
            return None;
        }
        let (mut a, last) = self.area(f.at.sheet, reference)?;
        if a.sheet != last {
            return None;
        }
        if a.sheet == self.target
            && (a.lo[d], a.hi[d])
                != (
                    0,
                    [super::super::MAX_ROWS, super::super::MAX_COLUMNS][d] - 1,
                )
        {
            (a.lo[d], a.hi[d]) = change.range(a.lo[d], a.hi[d])?;
        }
        let [h, w] = [0, 1].map(|i| a.hi[i] - a.lo[i] + 1);
        let get = |y: u32, x: u32| self.read(grid, a.sheet, [a.lo[0] + y, a.lo[1] + x], change);
        let selector = |s: &str| s.parse::<u32>().ok()?.checked_sub(1);
        match name {
            "ROW" | "COLUMN" if parts.next().is_none() => {
                Some(f64::from(a.lo[usize::from(name == "COLUMN")] + 1))
            },
            "ROWS" | "COLUMNS" if parts.next().is_none() => {
                Some(f64::from([h, w][usize::from(name == "COLUMNS")]))
            },
            "OFFSET" if h == 1 && w == 1 => {
                let y = a.lo[0].checked_add_signed(parts.next()?.parse().ok()?)?;
                let x = a.lo[1].checked_add_signed(parts.next()?.parse().ok()?)?;
                if parts.next().is_some()
                    || y >= super::super::MAX_ROWS
                    || x >= super::super::MAX_COLUMNS
                {
                    return None;
                }
                Some(self.read(grid, a.sheet, [y, x], change)?.unwrap_or(0.0))
            },
            "INDEX" => {
                let y = selector(parts.next()?)?;
                let x = match parts.next() {
                    Some(column) => selector(column)?,
                    None if w == 1 => 0,
                    None => return None,
                };
                if y >= h || x >= w || parts.next().is_some() {
                    return None;
                }
                Some(get(y, x)?.unwrap_or(0.0))
            },
            "COUNTBLANK" if parts.next().is_none() && h.saturating_mul(w) <= 1024 => {
                let mut blanks = 0;
                for y in 0..h {
                    for x in 0..w {
                        blanks += u32::from(get(y, x)?.is_none());
                    }
                }
                Some(f64::from(blanks))
            },
            "MATCH" | "HLOOKUP" | "VLOOKUP" => {
                let key = first.parse::<f64>().ok()?;
                let index = if name == "MATCH" {
                    if h != 1 && w != 1 {
                        return None;
                    }
                    0
                } else {
                    selector(parts.next()?)?
                };
                if parts.next()? != "0" || parts.next().is_some() {
                    return None;
                }
                let horizontal = name == "HLOOKUP" || name == "MATCH" && h == 1;
                let (count, width) = if horizontal { (w, h) } else { (h, w) };
                if index >= width || count > 1024 {
                    return None;
                }
                let at = |i, j| if horizontal { get(j, i) } else { get(i, j) };
                for i in 0..count {
                    match at(i, 0)? {
                        Some(v) if v == key => {
                            return if name == "MATCH" {
                                Some(f64::from(i + 1))
                            } else {
                                Some(at(i, index)?.unwrap_or(0.0))
                            };
                        },
                        None if key == 0.0 => return None,
                        _ => {},
                    }
                }
                None
            },
            _ => None,
        }
    }
}
