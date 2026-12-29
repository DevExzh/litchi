//! Invalidate results against the final grid, after repeated cells have split
//! and after sheet names and positions have been published.

use super::{Area, Change, Grid, Result, Results, TABLE, pieces, sf};
use crate::advanced::{OFFICE, children, one};
use crate::worksheet::Sheet;

#[derive(Clone, Copy, Debug)]
pub(crate) struct Input {
    pub sheet: usize,
    pub at: [u32; 2],
    pub formula: bool,
    pub order: usize,
    pub supplied: bool,
}

impl Input {
    pub(crate) fn changed(
        sheet: usize,
        at: [u32; 2],
        old: Option<&crate::Cell>,
        new: Option<&crate::Cell>,
        order: usize,
    ) -> Option<Self> {
        let formula = old.and_then(|c| c.formula.as_ref()) != new.and_then(|c| c.formula.as_ref());
        let empty = crate::CellValue::Empty;
        (formula || old.map_or(&empty, |c| &c.value) != new.map_or(&empty, |c| &c.value)).then_some(
            Self {
                sheet,
                at,
                formula,
                order,
                supplied: new.is_some_and(|cell| cell.formula.is_some() && cell.value != empty),
            },
        )
    }
}

// With the worksheet already decoded, the usual single-sheet run can
// rule out all readers without opening the XML again. Only the first
// dependency matters here. A name, matrix or repeated formula that needs
// more context falls through to the full splice plan.
pub(crate) fn independent(sheets: &[Sheet], writes: &[Input]) -> bool {
    let Some(first) = writes.first() else {
        return true;
    };
    let mut bounds = Area {
        sheet: first.sheet,
        lo: first.at,
        hi: first.at,
    };
    for w in writes {
        if w.sheet != first.sheet {
            return false;
        }
        for i in 0..2 {
            bounds.lo[i] = bounds.lo[i].min(w.at[i]);
            bounds.hi[i] = bounds.hi[i].max(w.at[i]);
        }
    }
    let mut tracker = Results {
        moved: true,
        ..Results::default()
    };
    for (sheet, data) in sheets.iter().enumerate() {
        tracker.sheets.insert(data.name.to_lowercase(), sheet);
        for row in &data.rows {
            for cell in &row.cells {
                if let Some(text) = &cell.formula {
                    if row.repeat() > 1 || cell.repeat() > 1 {
                        return false;
                    }
                    tracker.formulas.push(super::Formula {
                        span: 0,
                        edit: 0,
                        at: Area {
                            sheet,
                            ..Area::default()
                        },
                        matrix: false,
                        text: text.clone(),
                    });
                }
            }
        }
    }
    let mut inputs = Vec::new();
    let mut pending = Vec::new();
    let mut dynamic = Vec::new();
    tracker.scan(
        None,
        Change::Reorder,
        &mut inputs,
        &mut std::collections::HashMap::new(),
        &mut pending,
        &mut dynamic,
    );
    pending.is_empty()
        && dynamic.is_empty()
        && !inputs.iter().any(|(area, _)| area.overlaps(bounds))
}

pub(crate) fn refresh(
    package: &sf::Archive,
    writes: &[Input],
    previous: Option<&str>,
    limit: usize,
) -> Result<Option<Vec<u8>>> {
    let xml = package.content_xml();
    if !xml.contains(":formula") {
        return Ok(None);
    }
    let spans = sf::scan(xml)?;
    let parent = one(&spans, OFFICE, "spreadsheet")?;
    let tables = children(&spans, parent, TABLE, "table");
    let Some(&table) = tables.first() else {
        return Ok(None);
    };
    let grid = Grid {
        package,
        xml,
        spans: &spans,
        table,
        sheet: "",
    };
    let mut tracker = Results {
        aliases: !sf::map_namespaces(xml, None),
        ..Results::default()
    };
    for (i, s) in spans
        .iter()
        .enumerate()
        .skip(parent + 1)
        .take_while(|(_, s)| s.start < spans[parent].end)
    {
        if s.namespace.as_deref() != Some(TABLE) {
            continue;
        }
        let mut attrs = sf::tag_parts(&xml[s.start..s.tag_end])?.1;
        if tracker.aliases {
            for ((key, _), a) in attrs
                .iter_mut()
                .filter(|(k, _)| !crate::advanced::is_namespace_declaration(k.as_bytes()))
                .zip(crate::advanced::resolved_attributes(xml, &spans, i)?)
            {
                *key = match a.namespace.as_deref() {
                    Some(TABLE) => format!("table:{}", a.local),
                    Some(OFFICE) => format!("office:{}", a.local),
                    _ => String::new(),
                };
            }
        }
        if s.local == "database-range" {
            let attr = |k: &str| {
                attrs
                    .iter()
                    .find(|(key, _)| key == k)
                    .map(|(_, v)| v.as_str())
            };
            if let Some(name) = attr("table:name")
                && let Some((Some(owner), rect)) =
                    attr("table:target-range-address").and_then(sf::parse_address)
            {
                tracker.database(i, usize::MAX, name, &owner, rect);
            }
        }
        tracker.collect(&grid, i, &attrs, Change::Reorder, usize::MAX, false);
    }
    for w in writes {
        if let Some(&sheet) = tables.get(w.sheet) {
            if w.supplied {
                tracker.supplied.insert((sheet, w.at), w.order);
            }
            tracker.writes.push((
                Area {
                    sheet,
                    lo: w.at,
                    hi: w.at,
                },
                w.formula,
                w.order,
            ));
        }
    }
    if !tracker.supplied.is_empty() {
        tracker.writes.sort_unstable_by_key(|w| w.2);
    }
    tracker.moved = !writes.is_empty();
    if let Some(before) = previous {
        tracker.tabs = Some(Tabs::new(before, &tracker, &tables)?);
    }
    let mut edits = Vec::new();
    tracker.finish(&grid, Change::Reorder, &mut edits, &[])?;
    if edits.is_empty() {
        return Ok(None);
    }
    sf::splice_sheet(&package.shared_bytes_owner(), edits, limit).map(Some)
}

// Sheet spans identify the new positions. Only the tabs in the moved
// interval can change SHEET(), and only a change in membership or order
// between endpoints can change a three-dimensional reference.
#[derive(Default)]
pub(super) struct Tabs {
    pub count: bool,
    pub renamed: bool,
    pub changed: Vec<usize>,
    pub added: Option<usize>,
}

impl Tabs {
    fn new(before: &str, tracker: &Results, tables: &[usize]) -> Result<Self> {
        let spans = sf::scan(before)?;
        let old = children(&spans, one(&spans, OFFICE, "spreadsheet")?, TABLE, "table");
        let mut tab = Self {
            count: old.len() != tables.len(),
            ..Self::default()
        };
        let mut known = Vec::new();
        for (at, &i) in old.iter().enumerate() {
            let name = crate::advanced::resolved_attribute(before, &spans, i, TABLE, "name")?
                .unwrap_or_default();
            if let Some(&sheet) = tracker.sheets.get(&name.to_lowercase()) {
                known.push(sheet);
                if tables.get(at) != Some(&sheet) {
                    tab.changed.push(sheet);
                }
            } else if !tab.count {
                tab.renamed = true;
            }
        }
        if old.len() < tables.len() {
            known.sort_unstable();
            tab.added = tables
                .iter()
                .find(|s| known.binary_search(s).is_err())
                .copied();
            tab.changed.extend(tab.added);
        }
        tab.changed.sort_unstable();
        Ok(tab)
    }

    pub(super) fn position(&self, sheet: usize) -> bool {
        self.changed.binary_search(&sheet).is_ok()
    }

    pub(super) fn planes(&self, a: usize, b: usize) -> bool {
        if self.count {
            self.position(a) != self.position(b) || self.added.is_some_and(|s| s == a || s == b)
        } else {
            self.changed
                .get(self.changed.partition_point(|&s| s < a.min(b)))
                .is_some_and(|&s| s <= a.max(b))
        }
    }
}

impl Results {
    pub(super) fn ordinal_changed(
        &self,
        sheet: usize,
        named: bool,
        count: bool,
        rest: &str,
    ) -> bool {
        let Some(tabs) = &self.tabs else { return false };
        let args = rest.trim_start()[1..].trim_start();
        if args.starts_with(')') {
            return if count {
                tabs.count
            } else {
                named || tabs.position(sheet)
            };
        }
        let Some((first, last)) = pieces(args).next().and_then(|p| self.area(sheet, p.text)) else {
            return true;
        };
        if count {
            first.sheet != last && tabs.planes(first.sheet, last)
        } else {
            tabs.position(first.sheet)
        }
    }
}
