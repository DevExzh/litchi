//! Preserve the cells when individual formatted sets would retain a copy
//! of the worksheet for every change, or exhaust the command count.
use super::super::budget::Xml;
use super::{BatchItem, Key, Out, Props, SemanticLimits};
use litchi_sheet::Cell;

fn cell(path: Option<&str>) -> Option<(&str, &str)> {
    let (sheet, at) = path?.rsplit_once('/')?;
    Cell::from_a1(at).ok()?;
    Some((sheet, at))
}

pub(in crate::batch::dump) fn compact(out: &mut Out, sheets: usize, reserve: usize) -> Vec<Xml> {
    let limits = SemanticLimits::default();
    if out.items.len() + reserve <= limits.max_operations() {
        let mut edits = 0usize;
        let mut scalar_bytes = 0usize;
        let mut scalar_history = 0usize;
        let mut rows = 0usize;
        let mut bytes = 0usize;
        for item in &out.items {
            let path = item.path.as_deref().unwrap_or_default();
            if path.contains(':') {
                rows += super::history::rows(path);
            }
            if let Some(p) = &item.props
                && cell(item.path.as_deref()).is_some()
            {
                let size = 128 + 32 * p.len() + super::history::payload(p);
                bytes = bytes.saturating_add(size);
                if matches!(p.as_slice(), [(k,_)] if matches!(k.as_str(), "value" | "formula")) {
                    scalar_bytes = scalar_bytes.saturating_add(size);
                    scalar_history = scalar_history.saturating_add(2 * size);
                } else {
                    // Earlier scalar runs are retained in full in both
                    // endpoints and both patch images of this edit.
                    scalar_history = scalar_history.saturating_add(scalar_bytes.saturating_mul(4));
                    edits += 1;
                }
            }
        }
        let limit = super::history::part_limit();
        // The formatted part grows over the run, with a mean size of
        // half its final size. Scalar history was counted in command order.
        let history = edits
            .saturating_mul(bytes - scalar_bytes)
            .saturating_mul(2)
            .saturating_add(scalar_history);
        if history < limits.max_snapshot_bytes()
            && bytes.saturating_mul(7) < limit.bytes
            && rows.saturating_mul(8) < limit.attributes
        {
            if bytes < limit.events {
                return Vec::new();
            }
            // Check the actual XML when entity references could exhaust
            // the event limit. Leave a fitting calculation plan intact.
            let before = out.items.len();
            let grid = fit_grid(out, sheets);
            if out.items.len() != before {
                pack(out);
            }
            return grid;
        }
    }
    let grid = fit_grid(out, sheets);
    pack(out);
    grid
}

// Keep row settings adjacent so they share the row writer. Never split
// one cell across blocks or move it past a non-row command.
#[cold]
fn pack(out: &mut Out) {
    let mut blocks: Vec<BatchItem<'static>> = Vec::new();
    let limits = SemanticLimits::default();
    let mut remaining = 0;
    let mut targets = 0;
    for item in std::mem::take(&mut out.items) {
        let Some((sheet, at)) = cell(item.path.as_deref()) else {
            if super::history::rows(item.path.as_deref().unwrap_or_default()) == 0 {
                out.items.append(&mut blocks);
            }
            out.items.push(item);
            continue;
        };
        let Some(props) = item.props else { continue };
        if props.is_empty() {
            continue;
        }
        // Reserve the native action, fill and border, plus the qualified
        // key and both the wire and native payload for each assignment.
        let base = if matches!(props.as_slice(),[(k,_)] if matches!(k.as_str(),"formula"|"value")) {
            crate::format::xlsx::write::dump::CELL_OVERHEAD + 32
        } else {
            1024
        };
        let cost = props.iter().fold(base, |sum, (k, v)| {
            sum.saturating_add(64 + k.as_str().len() + 2 * v.as_text().map_or(0, str::len))
        });
        if cost > remaining
            || targets == limits.max_expanded_targets()
            || blocks
                .last()
                .is_none_or(|b| b.path.as_deref() != Some(sheet))
        {
            let mut block = BatchItem::new("import");
            block.kind = Some("cells".into());
            block.path = Some(sheet.to_owned().into());
            blocks.push(block);
            remaining = limits.max_staged_bytes();
            targets = 0;
        }
        let block = blocks.last_mut().expect("started a worksheet block");
        let fields = block.props.get_or_insert_with(Props::new);
        for (k, v) in props {
            fields.push(Key::wire(format!("{at}.{}", k.as_str())), v);
        }
        targets += 1;
        remaining = remaining.saturating_sub(cost);
    }
    out.items.append(&mut blocks);
}

// Account for the published representation, not the source shared-string
// indices. Blocks on the same tab grow the same XML part. Reserve values
// before layout and cell styles, which may be left out independently.
#[cold]
fn fit_grid(out: &mut Out, sheets: usize) -> Vec<Xml> {
    let limit = super::history::part_limit();
    let mut parts = vec![Xml::new(224, 2, 7); sheets + 1];
    let mut index = 1;
    let mut last = None;
    let mut full = false;
    out.items.retain(|item| {
        if item.kind.as_deref() == Some("sheet") {
            index += 1;
            last = None;
            full = false;
        }
        // A non-default tab color or filter adds markup to the grid.
        let Some((_, at)) = cell(item.path.as_deref()) else {
            if let Some(p) = &item.props
                && (item.kind.as_deref() == Some("sheet")
                    || item.path.as_deref() == Some("/sheet[1]"))
            {
                let extra = p.len() - usize::from(p.get(Key::wire("name")).is_some());
                parts[index] = parts[index] + Xml::new(128 * extra, 4 * extra, 8 * extra);
            }
            return true;
        };
        if full {
            return false;
        }
        let Some(p) = item.props.as_ref() else {
            return true;
        };
        let row = Cell::from_a1(at).ok().map(|c| c.row());
        let value = p.get(Key::wire("value"));
        let text = value.and_then(crate::PropValue::as_text);
        let formula = p
            .get(Key::wire("formula"))
            .and_then(crate::PropValue::as_text);
        let inline = text.is_some() && p.get(Key::wire("type")).is_none();
        let payload = text
            .or(formula)
            .map_or(24, litchi_xlsx::workbook::Patch::inline_string_xml_len);
        let mut xml = if inline {
            Xml::new(
                r#"<c r="" t="inlineStr"><is><t xml:space="preserve"></t></is></c>"#.len(),
                3,
                7,
            )
        } else {
            Xml::new(
                32,
                1 + usize::from(text.is_some() || matches!(value, Some(crate::PropValue::Bool(_)))),
                5,
            )
        };
        // Entity references are separate reader events. Count both
        // references and intervening runs of ordinary text.
        if let Some(value) = text.or(formula).filter(|s| s.len() < payload) {
            let mut plain = false;
            let mut events = 0usize;
            for byte in value.bytes() {
                let escaped = matches!(byte, b'&' | b'<' | b'>' | b'"' | b'\'');
                events += usize::from(escaped || !plain);
                plain = !escaped;
            }
            xml.events += events.saturating_sub(1);
        }
        xml.bytes += at.len() + payload;
        if row != last {
            xml = xml
                + Xml::new(
                    16 + at
                        .trim_start_matches(|c: char| c.is_ascii_alphabetic())
                        .len(),
                    1,
                    2,
                );
            last = row;
        }
        let next = parts[index] + xml;
        if !next.fits(limit) {
            full = true;
            let path = format!("/sheet[{index}]/{at}");
            let msg =
                format!("dump skipped XLSX cells at the worksheet XML limit starting at {path}");
            out.warnings
                .push(crate::Error::new(crate::Code::UnsupportedProperty, msg));
            return false;
        }
        parts[index] = next;
        true
    });
    let mut index = 1;
    let mut skipped = false;
    out.items.retain_mut(|item| {
        if item.kind.as_deref() == Some("sheet") {
            index += 1;
            skipped = false;
        }
        let Some(p) = &mut item.props else {
            return true;
        };
        let rows = super::history::rows(item.path.as_deref().unwrap_or_default());
        let xml = if rows > 0 {
            Xml::new(
                rows * (24 + 24 * p.len()),
                rows * (1 + 2 * p.len()),
                2 * rows,
            )
        } else if cell(item.path.as_deref()).is_some()
            && p.iter()
                .any(|(k, _)| !matches!(k.as_str(), "value" | "formula" | "type"))
        {
            Xml::new(10, 1, 0)
        } else {
            return true;
        };
        let next = parts[index] + xml;
        if next.fits(limit) {
            parts[index] = next;
            return true;
        }
        if !skipped {
            let msg = format!(
                "dump skipped XLSX formatting at the worksheet XML limit on /sheet[{index}]"
            );
            out.warnings
                .push(crate::Error::new(crate::Code::UnsupportedProperty, msg));
            skipped = true;
        }
        if rows > 0 {
            return false;
        }
        p.retain(&mut |k, _| matches!(k, "value" | "formula" | "type"));
        !p.is_empty()
    });
    parts
}

#[cfg(test)]
#[test]
fn references_in_a_shared_string_each_consume_an_xml_event() {
    let mut out = Out::new(litchi_core::FileFormat::Xlsx);
    for row in 1..=32 {
        out.set(
            &format!("/sheet[1]/A{row}"),
            Props::new().with(Key::wire("value"), "&".repeat(32_000)),
        );
    }
    compact(&mut out, 1, 0);
    assert_eq!(out.warnings.len(), 1);
    assert_eq!(out.items.last().unwrap().props.as_ref().unwrap().len(), 31);
}

#[cfg(test)]
#[test]
fn plain_text_bytes_are_not_xml_events() {
    let mut out = Out::new(litchi_core::FileFormat::Xlsx);
    for row in 1..=32 {
        out.set(
            &format!("/sheet[1]/A{row}"),
            Props::new().with(Key::wire("value"), "x".repeat(32_000)),
        );
    }
    compact(&mut out, 1, 0);
    assert!(out.warnings.is_empty());
    assert_eq!(out.items.len(), 32);
    assert_eq!(out.items[31].path.as_deref(), Some("/sheet[1]/A32"));
}

#[cfg(test)]
#[test]
fn number_formats_count_towards_the_block_threshold() {
    let mut out = Out::new(litchi_core::FileFormat::Xlsx);
    for row in 1..=115 {
        out.set(
            &format!("/sheet[1]/A{row}"),
            Props::new()
                .with(Key::wire("numberformat"), "#,##0.00")
                .with(Key::wire("value"), "x".repeat(10_000)),
        );
    }
    compact(&mut out, 1, 0);
    assert!(out.warnings.is_empty());
    assert_eq!(out.items.len(), 1);
    assert_eq!(out.items[0].kind.as_deref(), Some("cells"));
}

#[cfg(test)]
#[test]
fn a_large_scalar_prefix_is_retained_in_each_later_formatted_edit() {
    let mut out = Out::new(litchi_core::FileFormat::Xlsx);
    for row in 1..=98 {
        let p = if row <= 63 {
            Props::new().with(Key::wire("value"), "x".repeat(30_000))
        } else {
            Props::new()
                .with(Key::wire("numberformat"), "#,##0.00")
                .with(Key::wire("value"), 1)
        };
        out.set(&format!("/sheet[1]/A{row}"), p);
    }
    compact(&mut out, 1, 0);
    assert_eq!(out.items.len(), 1);
    assert_eq!(out.items[0].kind.as_deref(), Some("cells"));
}
