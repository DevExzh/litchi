//! Resolve worksheet links through the workbook's ExternSheet table.
//! Excel sometimes leaves the SIIndex sections empty for embedded charts.

use super::{Chart, Limits, Patch, Range, Role, SeriesChange, SeriesDetails, unsupported};
use crate::chart::codec::{write_cache, write_link};
use crate::chart::wire::{BLANK, BRAI, LABEL, NUMBER, SERIES_TEXT, SI_INDEX, record, short_text};
use crate::chart::{CacheKind, CellRef, DataKind, DataLink, Formula, Source, Value};
use crate::{Result, SupportingBook};
use litchi_core::sheet::{Cell, CellValue};
use std::io::Cursor;

type Reader = crate::raw::Reader<Cursor<Vec<u8>>>;

fn tab(reader: &Reader, xti: u16) -> Option<usize> {
    let links = reader.external_links();
    let x = links.sheet_references().get(usize::from(xti))?;
    if x.first_sheet_index() != x.last_sheet_index()
        || !matches!(
            links
                .supporting_books()
                .get(usize::from(x.supporting_book_index())),
            Some(SupportingBook::SelfReference)
        )
    {
        return None;
    }
    usize::try_from(x.first_sheet_index()).ok()
}

fn cells(reader: &Reader, r: &CellRef, budget: &mut usize) -> Option<Vec<Value>> {
    if r.first_column != r.last_column && r.first_row != r.last_row {
        return None;
    }
    let count =
        usize::from(r.last_column - r.first_column) + usize::from(r.last_row - r.first_row) + 1;
    *budget = budget.checked_sub(count)?;
    let sheet = reader
        .sheet(tab(reader, r.extern_sheet_index)?)?
        .parsed_worksheet_index()?;
    let sheet = reader.xls_worksheet(sheet).ok()?;
    let mut out = Vec::with_capacity(count);
    for row in r.first_row..=r.last_row {
        for col in r.first_column..=r.last_column {
            let cell = sheet.get_cell(row.into(), col.into());
            out.push(match cell.map(Cell::value) {
                None | Some(CellValue::Empty) => Value::Blank,
                Some(CellValue::Float(n) | CellValue::DateTime(n)) if n.is_finite() => {
                    Value::Number(*n)
                },
                Some(CellValue::Int(n)) => Value::Number(*n as f64),
                Some(CellValue::String(s)) if s.encode_utf16().take(256).count() <= 255 => {
                    Value::Text(s.clone())
                },
                _ => return None,
            });
        }
    }
    Some(out)
}

pub(super) fn resolve(reader: &Reader, chart: &Chart, details: &mut [SeriesDetails]) {
    let mut budget = Limits::default().max_cached_values;
    let mut cached = [[false; 4]; 256];
    for c in &chart.cached_values {
        cached[c.series as usize][c.kind as usize] = true;
    }
    for (index, (s, d)) in chart.series.iter().zip(details).enumerate() {
        for link in &s.links {
            let [r] = link.references.as_slice() else {
                continue;
            };
            if link.source != Source::Cells {
                continue;
            }
            let k = link.role as usize;
            d.references[k] = crate::formula::render_formula(
                &link.formula_tokens,
                Some(reader.cf_formula_context()),
            )
            .map(|s| s.trim_start_matches('=').to_owned());
            if !(cached[index][k] || k == 0 && s.name.is_some())
                && let Some(values) = cells(reader, r, &mut budget)
            {
                d.linked[k] = values;
            }
        }
    }
}

pub(super) fn patch(
    reader: &Reader,
    input: &[u8],
    records: &[Range],
    chart: &Chart,
    index: usize,
    d: &SeriesDetails,
    change: SeriesChange<'_>,
) -> Result<Patch> {
    let series = &chart.series[index];
    let role = match change {
        SeriesChange::Name(_) => Role::Name,
        SeriesChange::Range(role, ..) if role != Role::Bubbles => role,
        _ => return Err(unsupported()),
    };
    let block = &records[d.records.clone()];
    let mut brais = block.iter().enumerate().filter(|(_, r)| r.kind == BRAI);
    let (slot, source) = brais.nth(role as usize).ok_or_else(unsupported)?;
    if series.links.iter().map(|l| l.role).ne(Role::ALL) {
        return Err(unsupported());
    }
    let old = &series.links[role as usize];
    let xti = match old.source {
        Source::Cells => {
            old.formula(Limits::default()).map_err(|_| unsupported())?;
            let id = old
                .references
                .first()
                .ok_or_else(unsupported)?
                .extern_sheet_index;
            tab(reader, id).ok_or_else(unsupported)?;
            Some(id)
        },
        _ if old.formula_tokens.is_empty() => None,
        _ => return Err(unsupported()),
    };
    let mut values = Vec::new();
    let mut link = DataLink::automatic(role);
    link.unlinked_number_format = old.unlinked_number_format;
    link.number_format = old.number_format;
    let name = match change {
        SeriesChange::Name(name) => {
            if series.name.as_deref() == Some(name) {
                return Ok((0..0, Vec::new()));
            }
            link.source = Source::Literal;
            Some(name)
        },
        SeriesChange::Range(_, sheet, area) => {
            let target = match sheet {
                Some(name) => reader
                    .sheet_by_name(name)
                    .ok_or_else(unsupported)?
                    .workbook_index(),
                None => xti.and_then(|id| tab(reader, id)).ok_or_else(unsupported)?,
            };
            let id = xti
                .filter(|id| tab(reader, *id) == Some(target))
                .or_else(|| {
                    (0..reader.external_links().sheet_references().len())
                        .filter_map(|i| u16::try_from(i).ok())
                        .find(|i| tab(reader, *i) == Some(target))
                })
                .ok_or_else(unsupported)?;
            let r = CellRef {
                extern_sheet_index: id,
                first_row: area.first_row,
                last_row: area.last_row,
                first_column: area.first_column,
                last_column: area.last_column,
            };
            if area.first_row > area.last_row
                || area.first_column > area.last_column
                || area.last_column > 255
            {
                return Err(unsupported());
            }
            let count = match role {
                Role::Values => series.value_count,
                Role::Categories => series.category_count,
                _ => 1,
            };
            if usize::from(area.last_row - area.first_row)
                + usize::from(area.last_column - area.first_column)
                + 1
                != usize::from(count)
            {
                return Err(super::refusal(
                    "use a worksheet range with the same number of points as the existing series",
                ));
            }
            values = cells(reader, &r, &mut usize::from(count)).ok_or_else(unsupported)?;
            let formula = if count == 1 {
                Formula::cell(r)?
            } else {
                Formula::range(r)?
            };
            link.source = Source::Cells;
            link.formula_tokens = formula.tokens().to_vec();
            link.references = formula.references().to_vec();
            if role == Role::Name {
                let [Value::Text(name)] = values.as_slice() else {
                    return Err(unsupported());
                };
                Some(name.as_str())
            } else {
                let text = role == Role::Categories && series.category_kind == DataKind::Text;
                if values
                    .iter()
                    .any(|v| !matches!(v, Value::Blank) && matches!(v, Value::Text(_)) != text)
                {
                    return Err(super::refusal(if text {
                        "use a range of text labels for these categories"
                    } else {
                        "use a numeric range without text for these chart values"
                    }));
                }
                None
            }
        },
        _ => return Err(unsupported()),
    };
    let mut bytes = record(BRAI, &write_link(&link, Limits::default())?)?;
    if let Some(name) = name {
        let next = block.get(slot + 1).ok_or_else(unsupported)?;
        if name.is_empty()
            || name.chars().any(char::is_control)
            || name.encode_utf16().count() > 255
            || !matches!(next.kind, BRAI | SERIES_TEXT)
            || block.iter().filter(|r| r.kind == SERIES_TEXT).count()
                != usize::from(next.kind == SERIES_TEXT)
        {
            return Err(unsupported());
        }
        let end = if next.kind == SERIES_TEXT {
            next.end
        } else {
            source.end
        };
        if series.name.as_deref() == Some(name) {
            bytes.extend(&input[source.end..end]);
        } else {
            bytes.extend(record(SERIES_TEXT, &short_text(name)?)?);
        }
        return Ok((source.start..end, bytes));
    }

    let kind = if role == Role::Values {
        CacheKind::Values
    } else {
        CacheKind::Categories
    };
    let mut end = source.end;
    let mut seen = vec![false; values.len()];
    let mut caches = chart.cached_values.iter();
    for r in records {
        if !matches!(r.kind, NUMBER | BLANK | LABEL) {
            continue;
        }
        let cell = caches.next().ok_or_else(unsupported)?;
        if cell.kind != kind || usize::from(cell.series) != index {
            continue;
        }
        let point = usize::from(cell.point);
        if point >= values.len() || std::mem::replace(&mut seen[point], true) || r.start < end {
            return Err(unsupported());
        }
        if cell.value != values[point] {
            bytes.extend_from_slice(&input[end..r.start]);
            let mut updated = cell.clone();
            updated.value = values[point].clone();
            let (id, data) = write_cache(&updated)?;
            bytes.extend(record(id, &data)?);
            end = r.end;
        }
    }
    if seen.contains(&false)
        && (seen.contains(&true)
            || chart.cached_values.iter().any(|c| c.kind == kind)
            || !records.iter().any(|r| r.kind == SI_INDEX))
    {
        return Err(unsupported());
    }
    Ok((source.start..end, bytes))
}
