//! Invalidate results against the final grid, after repeated cells have split
//! and after sheet names and positions have been published.

use super::{Area, Change, Grid, Result, Results, Scan, TABLE, pieces, sf};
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

// The worksheet pass already decoded the formulas and their name catalogs.
pub(crate) fn independent(book: &crate::Workbook, sheets: &[Sheet], writes: &[Input]) -> bool {
    let Some(first) = writes.first() else {
        return true;
    };
    let mut bounds = Area {
        sheet: first.sheet + 1,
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
    check(book, sheets, Scan::Inputs(bounds))
}

/// Whether changing the sheet list cannot affect any formula in this workbook.
pub(crate) fn stable_tabs(book: &crate::Workbook, removed: Option<&str>) -> bool {
    // Removing a sheet can also delete a name from the workbook.
    if let Some(sheet) = removed
        && (book
            .layout_index()
            .database_inputs()
            .iter()
            .any(|(_, owner, _)| owner == sheet)
            || book
                .definitions()
                .iter()
                .any(|d| d.scope().sheet_name() == Some(sheet)))
    {
        return false;
    }
    check(book, book.sheets(), Scan::Sheets)
}

fn check(book: &crate::Workbook, sheets: &[Sheet], scan: Scan) -> bool {
    use crate::names::Definition;
    let mut tracker = Results {
        moved: true,
        ..Results::default()
    };
    for (sheet, data) in sheets.iter().enumerate() {
        // Zero denotes workbook scope in the splice planner.
        tracker.sheets.insert(data.name.to_lowercase(), sheet + 1);
    }
    for (name, owner, rect) in book.layout_index().database_inputs() {
        tracker.database(0, 0, name, owner, *rect);
    }
    for def in book.definitions() {
        let local = match def.scope().sheet_name() {
            Some(name) => {
                let Some(&sheet) = tracker.sheets.get(&name.to_lowercase()) else {
                    return false;
                };
                sheet
            },
            None => 0,
        };
        let text = match def {
            Definition::Range(r) => format!("[{}]", r.cell_range_address),
            Definition::Expression(e) => e.expression.clone(),
        };
        tracker.definition(def.name(), local, 0, 0, text);
    }
    for (sheet, data) in sheets.iter().enumerate() {
        for row in &data.rows {
            for cell in &row.cells {
                if let Some(text) = &cell.formula {
                    if matches!(scan, Scan::Sheets) && cell.text.ends_with(":522") {
                        return false;
                    }
                    tracker.formulas.push(super::Formula {
                        span: 0,
                        edit: 0,
                        at: Area {
                            sheet: sheet + 1,
                            ..Area::default()
                        },
                        matrix: false,
                        text: text.as_str().into(),
                        named: false,
                        repeated: row.repeat() > 1 || cell.repeat() > 1,
                    });
                }
            }
        }
    }
    let mut pending = Vec::new();
    let mut dynamic = Vec::new();
    tracker.scan(
        scan,
        Change::Reorder,
        &mut Vec::new(),
        &mut std::collections::HashMap::new(),
        &mut pending,
        &mut dynamic,
    );
    pending.is_empty() && dynamic.is_empty()
}

pub(crate) fn refresh(
    package: &sf::Archive,
    writes: &[Input],
    previous: Option<&str>,
    limit: usize,
) -> Result<Option<Vec<u8>>> {
    refresh_with(package, writes, previous, limit, None)
}

pub(super) fn refresh_with(
    package: &sf::Archive,
    writes: &[Input],
    previous: Option<&str>,
    limit: usize,
    binding: Option<super::bindings::Binding<'_>>,
) -> Result<Option<Vec<u8>>> {
    let xml = package.content_xml();
    if !(xml.contains(":formula")
        || binding.is_some()
            && (xml.contains(":expression")
                || binding.as_ref().is_some_and(|b| b.rename().is_some())
                    && (xml.contains("condition")
                        || package
                            .styles_xml()
                            .is_some_and(|x| x.contains(":condition")))))
    {
        return Ok(None);
    }
    #[cfg(test)]
    FULL_SCANS.set(FULL_SCANS.get() + 1);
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
    let mut circular = Vec::new();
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
                    Some(sf::CALCEXT) => format!("calcext:{}", a.local),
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
        // Calc reports circular references with error 522. Changing sheet
        // order can change the evaluation order even without a 3-D range.
        if previous.is_some()
            && s.local == "table-cell"
            && tracker.formulas.last().is_some_and(|f| f.span == i)
            && attrs
                .iter()
                .any(|(key, value)| key == "calcext:value-type" && value == "error")
            && xml[s.tag_end..s.end].contains(":522")
        {
            circular.push(tracker.formulas.len() - 1);
        }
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
        let mut tabs = Tabs::new(before, &tracker, &tables)?;
        if !tabs.count && !tabs.changed.is_empty() {
            tabs.circular = circular;
        }
        tracker.tabs = Some(tabs);
    }
    let mut edits = Vec::new();
    let mut styles = Vec::new();
    if let Some(change) = binding {
        tracker.rebind(&grid, change, &mut edits, &mut styles)?;
    }
    tracker.finish(&grid, Change::Reorder, &mut edits, &[])?;
    if edits.is_empty() && styles.is_empty() {
        return Ok(None);
    }
    let mut parts = Vec::new();
    if !styles.is_empty() {
        parts.push(sf::publication(
            &sf::XmlSourcePart::load(package.package(), "styles.xml")?,
            styles,
        )?);
    }
    grid.splice(&package.shared_bytes_owner(), edits, parts, limit)
        .map(Some)
}

// Sheet spans identify the new positions. Only the tabs in the moved
// interval can change SHEET(), and only a change in membership or order
// between endpoints can change a three-dimensional reference.
#[derive(Default)]
pub(super) struct Tabs {
    pub count: bool,
    pub circular: Vec<usize>,
    pub renamed: bool,
    pub changed: Vec<usize>,
    pub added: Option<usize>,
}

impl Tabs {
    fn new(before: &str, tracker: &Results<'_>, tables: &[usize]) -> Result<Self> {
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

impl Results<'_> {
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

#[cfg(test)]
thread_local! {
    static FULL_SCANS: std::cell::Cell<usize> = const { std::cell::Cell::new(0) };
}

#[cfg(test)]
fn named_book() -> Result<crate::Package> {
    use crate::{
        Builder, Cell, CellValue,
        names::{Range, Scope},
    };
    let mut builder = Builder::new();
    let mut data = Sheet::new("Data")?;
    let mut row = crate::Row::new();
    row.push_cell(Cell::empty())?;
    row.push_cell(Cell::new(CellValue::Number(2.), "2"))?;
    let mut formula = Cell::repeated(CellValue::Number(2.), "2", 2)?;
    formula.set_formula("of:=Rate+SUM(Items)")?;
    row.push_cell(formula)?;
    data.push_row(row)?;
    builder.add_sheet(data)?;
    builder.add_range(Range::new("Rate", "$Data.$B$1", Scope::Global)?)?;
    let mut items = crate::database_range::Range::new("Data.B2:Data.B4");
    items.name = Some("Items".into());
    builder.edit_database_ranges(|ranges| ranges.editor().add(items))?;
    Ok(crate::Package::from_bytes(builder.build()?.as_bytes())?)
}

#[test]
fn unrelated_named_input_skips_the_splice_scan() -> Result<()> {
    let book = named_book()?;
    for (row, column, scans, display) in [(0, 0, 0, "2"), (0, 1, 1, ""), (3, 1, 1, "")] {
        let mut edit = book.edit()?;
        FULL_SCANS.set(0);
        edit.worksheets(|w| {
            w.set_cell(
                "Data",
                row,
                column,
                crate::Cell::new(crate::CellValue::Number(9.), "9"),
            )
            .map(drop)
        })?;
        assert_eq!(FULL_SCANS.get(), scans);
        let saved = edit.commit()?.package().workbook()?;
        assert_eq!(
            saved.sheets()[0].cell(0, 3).map(|cell| cell.text.as_str()),
            Some(display)
        );
    }
    Ok(())
}

#[test]
fn adding_an_unused_sheet_skips_the_splice_scan() -> Result<()> {
    let mut edit = named_book()?.edit()?;
    FULL_SCANS.set(0);
    edit.append_sheet(&Sheet::new("Extra")?)?;
    assert_eq!(FULL_SCANS.get(), 0);
    Ok(())
}
