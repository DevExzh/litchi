//! Resolve references to a report by its name and by the cells it covers.
use super::{Error, Records, Rect, Result, Staged, Workbook, kind, unsupported};
use litchi_core::sheet::{Cell as _, CellValue};
use litchi_ooxml_common::excel_key;
use litchi_sheet::pivot::read::{second_argument, split_source};
use quick_xml::events::Event;

/// Slicer and timeline links store the tab id, including in workbooks
/// whose sheet catalog also contains chart sheets.
pub(super) fn tab(stage: &Staged, book: &Workbook, sheet: &str) -> Result<u32> {
    let mut pos = book
        .sheets()
        .position(|s| s.name() == sheet)
        .ok_or_else(|| unsupported("missing pivot worksheet"))?;
    let mut records = Records::new(stage.opc().main_document_part()?.blob(), stage.raw_limits());
    while let Some(record) = records.step() {
        let r = record?;
        if r.kind() == kind::BUNDLE_SH {
            if pos == 0 {
                return Ok(litchi_core::binary::read_u32_le_at(r.payload(), 4)?);
            }
            pos -= 1;
        }
    }
    Err(unsupported("missing pivot worksheet tab id"))
}

/// An unreadable source is ambiguous. Chart titles and series names do
/// not participate in the pivot binding.
pub(super) fn chart(xml: &[u8], sheet: &str, name: &str) -> Option<bool> {
    let mut reader = quick_xml::Reader::from_reader(xml);
    let mut source = false;
    loop {
        match reader.read_event().ok()? {
            Event::Start(e) if e.local_name().as_ref() == b"pivotSource" => source = true,
            Event::Start(e) if source && e.local_name().as_ref() == b"name" => {
                let raw = reader.read_text(e.name()).ok()?;
                let raw = raw.decode().ok()?;
                if raw.is_empty() || raw.contains('<') {
                    return None;
                }
                let text = quick_xml::escape::unescape(&raw).ok()?;
                let (_, owner, target) = split_source(&text);
                return Some(
                    excel_key(target) == excel_key(name)
                        && owner.is_none_or(|n| excel_key(&n) == excel_key(sheet)),
                );
            },
            Event::End(e) if e.local_name().as_ref() == b"pivotSource" => return None,
            Event::Empty(e) if e.local_name().as_ref() == b"pivotSource" => return None,
            Event::Eof => return (!source).then_some(false),
            Event::Start(_)
            | Event::End(_)
            | Event::Empty(_)
            | Event::Text(_)
            | Event::CData(_)
            | Event::Comment(_)
            | Event::Decl(_)
            | Event::PI(_)
            | Event::DocType(_)
            | Event::GeneralRef(_) => {},
        }
    }
}

// Worksheet formulas have already been resolved against their XTI entries
// by the workbook reader. A computed second argument is not a direct address.
fn reads(text: &str, local: Option<&str>, sheet: &str, areas: &[Rect]) -> bool {
    for (start, call) in text.match_indices("GETPIVOTDATA(") {
        let tail = &text[start + call.len()..];

        let Some(arg) = second_argument(tail) else {
            return true;
        };
        let (book, owner, address) = split_source(arg);
        if book
            .and_then(|n| n.parse::<u32>().ok())
            .is_some_and(|i| i > 0)
        {
            continue;
        }
        let Ok(cell) = Rect::from_a1(address.trim()) else {
            return true;
        };
        if let Some(n) = owner.as_deref().or(local) {
            if n.contains(':') {
                return true;
            }
            if excel_key(n) != excel_key(sheet) {
                continue;
            }
        }

        let [e, f, g, h] = super::super::bounds(cell);
        if areas.iter().any(|area| {
            let [a, b, c, d] = super::super::bounds(*area);
            a <= f && e <= b && c <= h && g <= d
        }) {
            return true;
        }
    }
    false
}

pub(super) fn formulas(book: &Workbook, sheet: &str, areas: &[Rect]) -> Result<()> {
    for tab in book.sheets() {
        let Some(n) = tab.worksheet_position() else {
            continue;
        };
        let data = book
            .opc_package()
            .get_part(&book.worksheet_uri(n.get())?)?
            .blob();
        if memchr::memmem::find(data, &358u16.to_le_bytes()).is_none() {
            continue;
        }
        let Some(grid) = book.grid(tab.position().get())? else {
            continue;
        };
        for cell in grid.worksheet().ordered_cells() {
            if [cell.formula_bytes(), cell.formula_definition_bytes()]
                .into_iter()
                .flatten()
                .any(|p| {
                    p.windows(4).any(|w| {
                        matches!(w[0], 0x22 | 0x42 | 0x62) && w[2..] == 358u16.to_le_bytes()
                    })
                })
                && !matches!(cell.value(),CellValue::Formula{formula,..} if !reads(formula,Some(tab.name()),sheet,areas))
            {
                return Err(Error::PivotContent(
                    "source",
                    format!(
                        "GETPIVOTDATA in {}!{} may read this pivot table",
                        tab.name(),
                        cell.coordinate()
                    ),
                ));
            }
        }
    }
    for n in book.defined_name_entries()? {
        let local = n
            .scope
            .and_then(|pos| book.sheets().nth(pos).map(|tab| tab.name()));
        if let Some(formula) = &n.formula
            && formula.contains("GETPIVOTDATA(")
            && reads(formula, local, sheet, areas)
        {
            return Err(Error::PivotContent(
                "source",
                format!(
                    "GETPIVOTDATA in defined name {} may read this pivot table",
                    n.name
                ),
            ));
        }
    }
    Ok(())
}
