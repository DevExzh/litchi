//! A pivot replaces its saved grid only if it reproduces that grid and
//! leaves room for every command already accepted by the worksheet dump.
use super::{BatchItem, Code, ElementKind, Error, Node, Out, xlsx};
use crate::{BatchMode, File, Key, Props};
use litchi_core::FileFormat;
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

    /// Returns the sheets and areas of the pivots that the commands recreate
    /// together with their merged labels.
    pub(super) fn ordinary(&mut self, out: &mut Out, file: &File) -> Vec<(usize, Rect)> {
        if self.sheets.is_empty() || !self.controls.is_empty() {
            return Vec::new();
        }
        std::mem::take(self).replay(out, file)
    }

    #[cold]
    fn replay(self, out: &mut Out, file: &File) -> Vec<(usize, Rect)> {
        // A report add owns a workbook history entry. Limit the number of
        // entries and their input, including all escaped worksheet text.
        let bounded = self.sheets.len() <= 8
            && out.items.len() <= 8192
            && out
                .items
                .iter()
                .filter_map(|i| i.props.as_ref())
                .flat_map(|p| p.iter())
                .filter_map(|(_, v)| v.as_text())
                .map(str::len)
                .sum::<usize>()
                < 1024 * 1024;
        if !bounded {
            for index in self.sheets {
                skipped(out, index, "pivot tables");
            }
            return Vec::new();
        }
        let mut plans = Vec::new();
        for index in self.sheets {
            if let Ok(sheet) = file.get(&format!("/sheet[{index}]"))
                && let Some((area, pages, props, fields)) =
                    sheet.as_xlsx().and_then(|n| n.dump_pivot(false))
            {
                plans.push((index, area, pages, props, fields));
            } else {
                skipped(out, index, "pivot tables");
            }
        }
        if !plans.is_empty() {
            let original = std::mem::take(&mut out.items);
            // A saved output cell would block the add. Only omit it if the
            // source headings, values and layout actually reproduce a pivot.
            for item in &original {
                if let Some((sheet, cell)) = item
                    .path
                    .as_deref()
                    .and_then(|p| p.strip_prefix("/sheet["))
                    .and_then(|p| p.split_once("]/"))
                    && let Ok(index) = sheet.parse::<usize>()
                    && let Some((_, area, pages, _, _)) =
                        plans.iter().find(|(i, _, _, _, _)| *i == index)
                    && Address::from_a1(cell)
                        .is_ok_and(|at| area.contains(at) || pages.is_some_and(|p| p.contains(at)))
                {
                    continue;
                }
                out.items.push(item.clone());
            }
            for (index, _, _, props, _) in &plans {
                out.add(
                    &format!("/sheet[{index}]"),
                    ElementKind::PivotTable,
                    props.clone(),
                );
            }
            if let Ok(replay) =
                crate::create(FileFormat::Xlsx).and_then(|f| f.batch(&out.items, BatchMode::Atomic))
                && plans
                    .iter()
                    .try_for_each(|(index, area, pages, _, fields)| {
                        let path = format!("/sheet[{index}]");
                        let a = file.get(&path).ok()?;
                        let b = replay.file().get(&path).ok()?;
                        a.as_xlsx()?
                            .same_pivot_output(b.as_xlsx()?, *area, *pages, fields)
                    })
                    .is_some()
            {
                return plans.into_iter().map(|plan| (plan.0, plan.1)).collect();
            }
            out.items = original;
        }
        for (index, _, _, _, _) in plans {
            skipped(out, index, "pivot tables");
        }
        Vec::new()
    }
    pub(super) fn has_controls(&self) -> bool {
        !self.sheets.is_empty() && !self.controls.is_empty()
    }

    pub(super) fn emit(self, out: &mut Out, file: &File, room: Option<xlsx::Room>) -> usize {
        if self.sheets.is_empty() && self.controls.is_empty() {
            return 0;
        }
        let plans = if room.is_some() {
            self.prepare(out, file)
        } else {
            Vec::new()
        };
        let growth = plans.iter().map(|p| p.growth).max().unwrap_or(0);
        let kept = !plans.is_empty() && room.is_some_and(|r| apply(out, &plans, r, growth));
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
        if kept { growth } else { 0 }
    }

    #[cold]
    fn prepare(&self, out: &Out, file: &File) -> Vec<Plan> {
        // Do not retry a grid already reduced for the item or history limit.
        if self.sheets.is_empty() || self.sheets.len() > 8 || out.items.len() > 8192 {
            return Vec::new();
        }
        let mut plans: Vec<Plan> = Vec::new();
        let mut remaining = 16;
        let mut reports = Vec::new();
        let mut views = Vec::new();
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
                if !unique_name(&mut reports, &p.props)
                    || !p.views.iter().all(|(_, v)| unique_name(&mut views, v))
                {
                    return Vec::new();
                }
                plans.push(p);
            }
        }
        plans
    }
}

// The plan admits at most eight reports and sixteen controls.
fn unique_name(names: &mut Vec<Box<str>>, props: &Props<'_>) -> bool {
    let Some(raw) = props
        .get(Key::wire("name"))
        .and_then(crate::PropValue::as_text)
    else {
        return false;
    };
    let name = litchi_ooxml_common::excel_key(raw);
    if names.contains(&name) {
        return false;
    }
    names.push(name);
    true
}

#[cold]
fn apply(out: &mut Out, plans: &[Plan], room: xlsx::Room, growth: usize) -> bool {
    let count: usize = plans.iter().map(|p| 1 + p.views.len()).sum();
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
    }
    // Connecting a slicer modifies the cache definition. Give the other
    // reports a chance to share the unchanged cache first.
    for p in plans {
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
        let Some(p) = plans.iter().find(|p| path.starts_with(&p.prefix)) else {
            return true;
        };
        if path == p.prefix {
            if item.kind.as_deref() == Some("cells") {
                // Keep assignments outside the report, even in the same import.
                props.retain(&mut |key, _| {
                    !key.split_once('.')
                        .is_some_and(|(at, _)| Address::from_a1(at).is_ok_and(|at| p.contains(at)))
                });
                return !props.is_empty();
            }
            return xlsx::keep_merges(props, p.area);
        }
        !path[p.prefix.len()..]
            .strip_prefix('/')
            .is_some_and(|r| Address::from_a1(r).is_ok_and(|at| p.contains(at)))
    });

    if let Some(original) = original
        && !xlsx::keep_reports(out, growth)
    {
        out.items = original;
        return false;
    }
    true
}
