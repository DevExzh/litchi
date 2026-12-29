//! Check the saved grid against the same worksheet source as pivot creation.
//! Never batch unrelated worksheet edits to compare saved results.
use super::super::{Item, Node, SheetHandle};
use crate::format::workbook::objects::pivot::request;
use crate::{BatchItem, Key, PropValue, Props};
use litchi_core::FileFormat;
use litchi_ooxml_common::excel_key;
use litchi_sheet::pivot::{self, Grid, Reference};
use litchi_xlsx::{Address, Cell, Rect, cell::Value, style::Format};

/// Only an unstyled ISO label can gain a format during replay. Numeric
/// labels must retain the complete local format, even across style tables.
pub(super) fn date_label(
    saved: &Value,
    style: Option<&Format>,
    serial: f64,
    rebuilt: &Format,
    date1904: bool,
) -> Option<()> {
    if !rebuilt.number_format().is_date_time() {
        return None;
    }
    let number = match saved {
        Value::Number(n) => n.as_f64()?,
        Value::Date(d) => {
            let (day, seconds, _) = crate::import::date(d.as_str())?;
            crate::import::serial(day, seconds, date1904)?
        },
        _ => return None,
    };
    if number != serial {
        return None;
    }
    let Some(style) = style else {
        return matches!(saved, Value::Date(_)).then_some(());
    };
    (style.same(rebuilt)
        || (style.number_format().code() == rebuilt.number_format().code()
            && style.font() == rebuilt.font()
            && style.fill() == rebuilt.fill()
            && style.border() == rebuilt.border()
            && style.alignment() == rebuilt.alignment()
            && style.protection() == rebuilt.protection()
            && style.quote_prefix() == rebuilt.quote_prefix()))
    .then_some(())
}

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

        let mut text = 0;
        for item in items {
            let Some(p) = &item.props else { continue };
            if item.kind.as_deref() == Some("cells")
                && item.path.as_deref() == Some(source_sheet)
                && p.iter().any(|(k, _)| {
                    k.as_str().split_once('.').is_some_and(|(at, key)| {
                        matches!(key, "formula" | "runs")
                            && Address::from_a1(at).is_ok_and(|at| range.contains(at))
                    })
                })
            {
                return None;
            }
            if item.parent.as_deref() == Some(&target)
                && item.kind.as_deref() == Some("table")
                && touches(Rect::from_a1(p.get(Key::wire("ref"))?.as_text()?).ok()?)
            {
                return None;
            }
            // Formula caches and rich text may not survive the projection.
            // Ordinary cell values and their number formats go through
            // the worksheet pivot reader, including date-formatted numbers.
            if (p.get(Key::wire("formula")).is_some() || p.get(Key::wire("runs")).is_some())
                && item
                    .path
                    .as_deref()
                    .and_then(|s| s.strip_prefix(&prefix))
                    .and_then(|s| Address::from_a1(s).ok())
                    .is_some_and(|at| range.contains(at))
            {
                return None;
            }
        }
        let editor = self.file().editor_for_write().ok()?;
        let source = editor.pivot_source(sheet.position, &request).ok()?;
        for field in &source.definition().cache_fields {
            text += field.name.len();
            for value in &field.shared_items {
                if let pivot::cache::Item::String(s) = value {
                    text += s.len();
                }
            }
        }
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
        let book = editor.workbook();
        let date1904 = book.date_system() == litchi_xlsx::DateSystem::Excel1904;
        for (at, v, style) in generated.cells {
            let Cell::Value(before) = actual.record(at).ok()?? else {
                return None;
            };
            let saved = actual.format(at).ok()?;
            if let Some(index) = style {
                let pivot::Value::Number(n) = v else {
                    return None;
                };
                let rebuilt = book.styles().ok()?.get(index as usize)?.format().ok()?;
                date_label(before, saved.as_ref(), n, &rebuilt, date1904)?;
                continue;
            }
            if saved.is_some() {
                return None;
            }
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
