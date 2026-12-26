//! Rebuild only reports which calculate to the saved cells from the values
//! in this dump. Leave those cells in place when a report is omitted.
use super::super::{BatchItem, Code, ElementKind, Error, FileFormat, Out, PropValue, Props};
use crate::{
    Key,
    format::workbook::objects::pivot::{self, request},
};
use litchi_sheet::{
    Cell, Rect,
    pivot::{Grid, Input, Report, Value, cache::Item, keep::Keep},
};
use std::collections::HashMap;

#[derive(Default)]
pub(in crate::batch::dump) struct Reports(Vec<(usize, Vec<Report>)>);

impl Reports {
    pub(in crate::batch::dump) fn collect(
        &mut self,
        index: usize,
        node: &crate::format::xlsb::Node<'_>,
    ) {
        if let Some(reports) = node.dump_pivots() {
            self.0.push((index, reports));
        }
    }

    pub(in crate::batch::dump) fn emit(self, out: &mut Out) {
        if self.0.is_empty() {
            return;
        }
        // Keep a bounded amount of additional part history. Large exports
        // and workbooks near the operation limit keep their scalar replay.
        let mut budget = 32_768usize;
        let mut slots = HashMap::new();
        let mut names = Vec::new();
        let mut skip = vec![false; out.items.len()];
        let mut additions = Vec::new();
        let mut seen = std::collections::HashSet::new();
        if out.items.len() < 8192 && self.0.len() <= 32 {
            for (i, item) in out.items.iter().enumerate() {
                if let Some(path) = item.path.as_deref() {
                    slots.insert(path, i);
                }
                if item.kind.as_deref() == Some("sheet")
                    || item.path.as_deref() == Some("/sheet[1]")
                {
                    names.push(
                        item.props
                            .as_ref()
                            .and_then(|p| p.get(Key::wire("name")))
                            .and_then(PropValue::as_text)
                            .unwrap_or(""),
                    );
                }
            }
        }
        for (sheet, reports) in self.0 {
            let mut omitted = reports.is_empty();
            for report in reports {
                let candidate = if additions.len() < 32 && !slots.is_empty() {
                    plan(&report, sheet, &names, &slots, &out.items, &mut budget)
                } else {
                    None
                };
                if let Some((props, targets)) = candidate
                    && targets.iter().all(|&i| !skip[i])
                    && seen.insert(litchi_ooxml_common::excel_key(&report.table.name))
                {
                    for i in targets {
                        skip[i] = true
                    }
                    additions.push((sheet, props));
                } else {
                    omitted = true
                }
            }
            if omitted {
                out.warnings.push(Error::new(
                    Code::UnsupportedElement,
                    format!("dump skipped XLSB pivot tables on /sheet[{sheet}]"),
                ));
            }
        }
        if !additions.is_empty() {
            let mut flags = skip.into_iter();
            out.items.retain(|_| !flags.next().unwrap_or(false));
            for (sheet, props) in additions {
                out.add(&format!("/sheet[{sheet}]"), ElementKind::PivotTable, props);
            }
        }
    }
}

fn plan(
    report: &Report,
    sheet: usize,
    names: &[&str],
    slots: &HashMap<&str, usize>,
    items: &[BatchItem<'_>],
    budget: &mut usize,
) -> Option<(Props<'static>, Vec<usize>)> {
    let t = &report.table;
    let location = Rect::from_a1(&t.location_ref).ok()?;
    let source = Rect::from_a1(t.source_ref.as_deref()?).ok()?;
    let owner = names
        .iter()
        .position(|s| Some(*s) == t.source_sheet.as_deref())?
        + 1;
    if report.settings.layout.is_none()
        || t.field_names.iter().any(|name| name.contains(','))
        || t.name.trim().is_empty()
        || t.name.chars().any(char::is_control)
        || t.name.encode_utf16().count() > 255
        || report.data_on_rows
        || report.repeat_labels
        || !report.sorted_fields.is_empty()
        || !report.collapsed_fields.is_empty()
        || report.settings.blank_rows == Some(true)
        || report.refresh_on_load != Some(false)
        || report.number_formats.iter().any(Option::is_some)
    {
        return None;
    }
    let pages = t.filter_fields.len() as u32;
    let start = location.start();
    let anchor = Cell::at(
        start
            .row()
            .get()
            .checked_sub(pages + u32::from(pages > 0))?,
        start.column().get(),
    )
    .ok()?;
    let mut props = Props::new().with(Key::wire("position"), anchor.a1());
    for i in (0..=11).chain(17..=21) {
        if let Some(value) = pivot::value(report, i) {
            props.push(Key::wire(pivot::PROPS[i].name), value.to_string());
        }
    }
    let create = request::parse(FileFormat::Xlsb, &props, true, None).ok()?;
    create.validate().ok()?;
    let path = |sheet, at| slots.get(format!("/sheet[{sheet}]/{at}").as_str()).copied();
    let key = litchi_ooxml_common::excel_key;
    let mut input = Input::new(owner, source, None, None, false, key).ok()?;
    *budget =
        budget.checked_sub((source.rows() as usize).saturating_mul(source.columns() as usize))?;
    for row in source.start().row().get()..source.end().0 {
        for col in source.start().column().get()..source.end().1 {
            let at = Cell::at(row, col).ok()?;
            let value = match path(owner, at) {
                None => Item::Missing,
                Some(i) => match items[i].props.as_ref()?.get(Key::wire("value"))? {
                    PropValue::Text(s) => {
                        *budget = budget.checked_sub(s.len())?;
                        Item::String(s.to_string())
                    },
                    PropValue::Number(n) => Item::Number(*n),
                    PropValue::Bool(b) => Item::Boolean(*b),
                    _ => return None,
                },
            };
            input.item(value).ok()?;
        }
    }
    let data = input.finish().ok()?;
    if data
        .definition()
        .cache_fields
        .iter()
        .map(|f| &f.name)
        .ne(&t.field_names)
    {
        return None;
    }
    let grid = Grid::build(&data, &create, &Keep::default(), anchor).ok()?;
    if grid.areas[0] != location {
        return None;
    }
    let mut occupied = 0;
    for area in &grid.areas {
        *budget =
            budget.checked_sub((area.rows() as usize).saturating_mul(area.columns() as usize))?;
        for row in area.start().row().get()..area.end().0 {
            for col in area.start().column().get()..area.end().1 {
                let at = Cell::at(row, col).ok()?;
                if owner == sheet && source.contains(at) {
                    return None;
                }
                occupied += usize::from(path(sheet, at).is_some());
            }
        }
    }
    if occupied != grid.cells.len() {
        return None;
    }
    let mut targets = Vec::new();
    for (at, value, _) in grid.cells {
        let i = path(sheet, at)?;
        match (items[i].props.as_ref()?.get(Key::wire("value"))?, value) {
            (PropValue::Number(a), Value::Number(b)) if a.to_bits() == b.to_bits() => {},
            (PropValue::Text(a), Value::Text(b)) if *a == b => {},
            _ => return None,
        }
        targets.push(i);
    }
    Some((props, targets))
}
