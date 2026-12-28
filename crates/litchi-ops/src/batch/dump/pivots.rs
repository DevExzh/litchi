//! A pivot replaces its saved grid only if it reproduces that grid and
//! leaves room for every command already accepted by the worksheet dump.
use super::{BatchItem, Code, ElementKind, Error, Node, Out, xlsx};
use crate::{File, Key, Props};
use litchi_xlsx::{Address, Rect};

#[derive(Default)]
pub(super) struct Pivots {
    sheets: Vec<usize>,
    controls: Vec<usize>,
}

struct Plan {
    index: usize,
    prefix: String,
    area: Rect,
    pages: Option<Rect>,
    props: Props<'static>,
    views: Vec<(String, Props<'static>)>,
    growth: usize,
    source_sheet: usize,
    source: Rect,
}

impl Plan {
    fn read(
        file: &File,
        index: usize,
        items: &[BatchItem<'static>],
        controls: bool,
        remaining: usize,
    ) -> Option<Self> {
        let sheet = file.get(&format!("/sheet[{index}]")).ok()?;
        let node = sheet.as_xlsx()?;
        let (area, pages, props, fields) = node.dump_pivot(controls)?;
        let mut views = if controls {
            node.dump_slicers(remaining).unwrap_or_default()
        } else {
            Vec::new()
        };
        let (growth, source_sheet, source) =
            node.pivot_growth(items, area, pages, &props, &fields, &mut views)?;
        Some(Self {
            index,
            prefix: format!("/sheet[{index}]"),
            area,
            pages,
            props,
            views,
            growth,
            source_sheet,
            source,
        })
    }

    fn contains(&self, cell: Address) -> bool {
        self.area.contains(cell) || self.pages.is_some_and(|page| page.contains(cell))
    }
}

fn skipped(out: &mut Out, index: usize, what: &str) {
    out.warnings.push(Error::new(
        Code::UnsupportedElement,
        format!("dump skipped XLSX {what} on /sheet[{index}]"),
    ));
}

impl Pivots {
    pub(super) fn collect(&mut self, sheet: &Node<'_>, index: usize) {
        if let Some(node) = sheet.as_xlsx() {
            if node.has_slicers() {
                self.controls.push(index);
            }
            if node.dump_omits_pivots() {
                self.sheets.push(index);
            }
        }
    }

    pub(super) fn has_controls(&self) -> bool {
        !self.sheets.is_empty() && !self.controls.is_empty()
    }

    pub(super) fn emit(self, out: &mut Out, file: &File, room: Option<xlsx::Room>) {
        if self.sheets.is_empty() && self.controls.is_empty() {
            return;
        }
        let plans = if room.is_some() {
            self.prepare(out, file)
        } else {
            Vec::new()
        };
        let kept = !plans.is_empty() && room.is_some_and(|r| apply(out, &plans, r));
        for index in self.sheets {
            if !kept || !plans.iter().any(|p| p.index == index) {
                skipped(out, index, "pivot tables");
            }
        }
        for index in self.controls {
            if !kept
                || !plans
                    .iter()
                    .any(|p| p.index == index && !p.views.is_empty())
            {
                skipped(out, index, "slicers");
            }
        }
    }

    #[cold]
    fn prepare(&self, out: &Out, file: &File) -> Vec<Plan> {
        // Do not retry a grid already reduced for the item or history limit.
        if self.sheets.is_empty() || self.sheets.len() > 8 || out.items.len() > 8192 {
            return Vec::new();
        }
        let mut plans: Vec<Plan> = Vec::new();
        let mut remaining = 16;
        for &index in &self.sheets {
            if let Some(mut p) = Plan::read(
                file,
                index,
                &out.items,
                self.controls.contains(&index),
                remaining,
            ) {
                // An earlier report can take its values from a later
                // report. Leave those saved cells in the required grid.
                if plans.iter().any(|q| {
                    q.source_sheet == p.index
                        && (super::xlsx_tables::overlaps(p.area, q.source)
                            || p.pages
                                .is_some_and(|r| super::xlsx_tables::overlaps(r, q.source)))
                }) {
                    continue;
                }
                remaining -= p.views.len();
                if p.views
                    .iter()
                    .any(|(_, v)| v.get(Key::wire("pivotTable")) != p.props.get(Key::wire("name")))
                {
                    p.views.clear();
                }
                plans.push(p);
            }
        }
        plans
    }
}

#[cold]
fn apply(out: &mut Out, plans: &[Plan], room: xlsx::Room) -> bool {
    let mut names = std::collections::HashSet::new();
    let mut controls = std::collections::HashSet::new();
    for p in plans {
        for (_, view) in &p.views {
            if let Some(n) = view
                .get(Key::wire("name"))
                .and_then(crate::PropValue::as_text)
                && !controls.insert(litchi_ooxml_common::excel_key(n))
            {
                return false;
            }
        }
        if let Some(name) = p
            .props
            .get(Key::wire("name"))
            .and_then(crate::PropValue::as_text)
            && !names.insert(litchi_ooxml_common::excel_key(name))
        {
            return false;
        }
    }
    let count: usize = plans.iter().map(|p| 1 + p.views.len()).sum();
    let growth = plans.iter().map(|p| p.growth).max().unwrap_or(0);
    // Charts are already admitted, but the worksheet bound predates
    // their addition. Price the combined commands before keeping reports.
    let charts = out
        .items
        .last()
        .is_some_and(|i| i.kind.as_deref() == Some("chart"));
    let trailing = out
        .items
        .iter()
        .rev()
        .take_while(|i| {
            i.kind.as_deref() == Some("chart")
                || i.props.as_ref().is_some_and(|p| {
                    p.get(Key::wire("protect")).is_some()
                        || p.get(Key::wire("workbook.lockStructure")).is_some()
                })
        })
        .count();
    let before = out.items.len() - trailing;

    for p in plans {
        out.add(&p.prefix, ElementKind::PivotTable, p.props.clone());
        for (_, props) in &p.views {
            out.add(&p.prefix, ElementKind::Slicer, props.clone());
        }
    }

    out.items[before..].rotate_right(count);

    // Only keep a backup if the additions could reach the limit.
    let original = (charts || !room.fits(count, growth, trailing)).then(|| {
        let mut saved = out.items.clone();
        saved.drain(before..before + count);
        saved
    });

    // Keep the original commands available for an exact fallback, including
    // the positions of merges, defined names, drawings and protection.
    out.items.retain_mut(|item| {
        // A cell outside the report sheet is never replaced.
        if item.kind.is_none()
            && item
                .path
                .as_deref()
                .is_some_and(|path| !plans.iter().any(|p| path.starts_with(&p.prefix)))
        {
            return true;
        }
        let Some(props) = item.props.as_mut() else {
            return true;
        };
        // The slicer owns a global #N/A name. Do not displace a local
        // name or an unrelated formula with the same spelling.
        if item.kind.as_deref() == Some("namedrange")
            && props.get(Key::wire("scope")).is_none()
            && props
                .get(Key::wire("ref"))
                .and_then(crate::PropValue::as_text)
                == Some("#N/A")
            && let Some(name) = props
                .get(Key::wire("name"))
                .and_then(crate::PropValue::as_text)
        {
            return !plans
                .iter()
                .flat_map(|p| &p.views)
                .any(|(cache, _)| cache == name);
        }
        let Some(path) = item.path.as_deref() else {
            return true;
        };
        let Some(sheet) = xlsx::sheet_number(path) else {
            return true;
        };
        let Some(p) = plans.iter().find(|p| p.index == sheet) else {
            return true;
        };
        if let Some(list) = props
            .get(Key::wire("merge"))
            .and_then(crate::PropValue::as_text)
        {
            let rest = list
                .split(',')
                .filter(|r| !Rect::from_a1(r).is_ok_and(|r| p.area.contains(r.start())))
                .collect::<Vec<_>>()
                .join(",");
            if rest.is_empty() {
                return false;
            }
            *props = Props::new().with(Key::wire("merge"), rest);
        }
        !path
            .rsplit_once('/')
            .is_some_and(|(_, r)| Address::from_a1(r).is_ok_and(|at| p.contains(at)))
    });

    if let Some(original) = original
        && !xlsx::keep_reports(out, count, growth)
    {
        out.items = original;
        return false;
    }
    true
}
