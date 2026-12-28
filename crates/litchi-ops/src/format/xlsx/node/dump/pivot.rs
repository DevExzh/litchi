//! Recalculate a report from just the scalar commands in its source rectangle.
//! Never batch unrelated worksheet edits to compare saved results.
use super::super::{Item, Node, SheetHandle};
use crate::format::workbook::objects::pivot::request;
use crate::{BatchItem, Key, PropValue, Props};
use litchi_core::FileFormat;
use litchi_ooxml_common::excel_key;
use litchi_sheet::pivot::{self, Grid, Input, Reference, cache::Item as Member};
use litchi_xlsx::{Address, Cell, Rect, cell::Value};

impl Node<'_> {
    pub(crate) fn pivot_growth(
        &self,
        items: &[BatchItem<'_>],
        area: Rect,
        pages: Option<Rect>,
        props: &Props<'_>,
        fields: &[pivot::PivotDataField],
        views: &mut Vec<(String, Props<'static>)>,
    ) -> Option<(usize, usize, Rect)> {
        let Item::Sheet(sheet) = self.item() else {
            return None;
        };
        let request = request::parse(FileFormat::Xlsx, props, true, None).ok()?;
        request.validate().ok()?;
        pivot::name(
            &Default::default(),
            request.settings.name.as_deref(),
            excel_key,
        )
        .ok()?;
        let lookup = |n: &str| Some(SheetHandle::named(self.file(), n).ok()??.position());
        let reference = Reference::parse(&request.source, sheet.position, &lookup).ok()?;
        let range = reference.area?;
        let width = range.columns() as usize;
        let count = width.checked_mul(range.rows() as usize)?;
        if count > 32768
            || request
                .settings
                .name
                .as_ref()
                .is_none_or(|n| n.starts_with('/'))
        {
            return None;
        }
        let touches =
            |r| super::super::super::feature_write::overlaps(&[area, pages.unwrap_or(area)], &[r]);
        if sheet.position == reference.sheet && touches(range) {
            return None;
        }
        let prefix = format!("/sheet[{}]/", reference.sheet + 1);
        let source_sheet = prefix.trim_end_matches('/');
        let target = format!("/sheet[{}]", sheet.position + 1);
        let mut input = Input::new(reference.sheet, range, None, None, false, excel_key).ok()?;
        let mut cells = vec![Member::Missing; count];
        let mut text = 0;
        for item in items {
            let Some(p) = &item.props else { continue };
            if item.kind.as_deref() == Some("cells")
                && item
                    .path
                    .as_deref()
                    .is_some_and(|s| s == source_sheet || s == target)
            {
                return None;
            }
            if item.parent.as_deref() == Some(&target)
                && item.kind.as_deref() == Some("table")
                && touches(Rect::from_a1(p.get(Key::wire("ref"))?.as_text()?).ok()?)
            {
                return None;
            }
            let Some(at) = item
                .path
                .as_deref()
                .and_then(|s| s.strip_prefix(&prefix))
                .and_then(|s| Address::from_a1(s).ok())
                .filter(|at| range.contains(*at))
            else {
                continue;
            };
            // A formula, rich string or formatted date may not have the
            // same value after projection. Keep the saved cells in that case.
            if p.get(Key::wire("formula")).is_some()
                || p.get(Key::wire("runs")).is_some()
                || p.get(Key::wire("numberformat")).is_some()
            {
                return None;
            }
            let offset = (at.row().get() - range.start().row().get()) as usize * width
                + (at.column().get() - range.start().column().get()) as usize;
            cells[offset] = match p.get(Key::wire("value")) {
                Some(PropValue::Text(t)) if !t.is_empty() => {
                    text += t.len();
                    match p.get(Key::wire("type")).and_then(PropValue::as_text) {
                        Some("date") if !t.contains('T') => {
                            Member::DateTime(format!("{t}T00:00:00"))
                        },
                        Some("date") => Member::DateTime(t.to_string()),
                        Some("error") => Member::Error(t.to_string()),
                        _ => Member::String(t.to_string()),
                    }
                },
                Some(PropValue::Number(n)) => Member::Number(*n),
                Some(PropValue::Bool(b)) => Member::Boolean(*b),
                None | Some(PropValue::Text(_)) => Member::Missing,
                _ => return None,
            };
        }
        for cell in cells {
            input.item(cell).ok()?;
        }
        let source = input.finish().ok()?;
        if !views.iter().all(|(_, v)| {
            let Some(field) = v.get(Key::wire("field")).and_then(PropValue::as_text) else {
                return false;
            };
            source
                .definition()
                .cache_fields
                .iter()
                .any(|f| f.name == field && !f.shared_items.is_empty())
        }) {
            views.clear()
        }
        let generated = Grid::new(&source, &request, request.position?).ok()?;
        let actual = sheet.grid().ok()?;
        if generated.areas.first() != Some(&area)
            || generated.areas.get(1) != pages.as_ref()
            || !generated
                .view
                .data
                .iter()
                .map(|f| &f.name)
                .eq(fields.iter().map(|f| &f.display_name))
            || !actual
                .merges()
                .ok()?
                .filter(|r| touches(*r))
                .eq(generated.merges.iter().copied())
        {
            return None;
        }
        let mut stored = 0;
        for r in generated.areas {
            stored += actual.cells(r).ok()?.count();
        }
        if stored != generated.cells.len() {
            return None;
        }
        for (at, v, style) in generated.cells {
            if style.is_some() || actual.format(at).ok()?.is_some() {
                return None;
            }
            let Cell::Value(before) = actual.record(at).ok()?? else {
                return None;
            };
            match (v, before) {
                (pivot::Value::Text(a), Value::Text(b)) if a == b.as_str() => text += a.len(),
                (pivot::Value::Number(a), Value::Number(b)) if b.as_f64() == Some(a) => {},
                (pivot::Value::Date(a), Value::Date(b)) if a == b.as_str() => {},
                (pivot::Value::Error(a), Value::Error(b)) if a == b.as_str() => {},
                _ => return None,
            }
        }
        // A cache member and record per input, an XML cell and axis entry
        // per result, plus the fixed part headers, field names and escaping.
        Some((
            16_384 + 192 * (count + stored) + 1024 * width + 8 * text,
            reference.sheet + 1,
            range,
        ))
    }
}
