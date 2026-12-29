//! Restore tables after their headings, before any populated totals or protection.
use super::super::{ElementKind, FileFormat, Out, Props, replay_cost, trial};
use crate::{
    Key,
    format::{workbook::Label, xls::Xls},
};
use litchi_core::sheet::Cell as _;
use litchi_xls::{ListObject, ListObjectStyleOptions as Style, Worksheet, sheet_features::Area};

fn properties(grid: &Worksheet, t: &ListObject) -> Option<Props<'static>> {
    let r = t.range();
    let style = t.style()?;
    let total = t.has_totals_row();
    if (!style.name().is_empty() && !Style::is_builtin(style.name()))
        || !t.has_valid_name()
        || t.columns().is_empty()
        || r.last_row() - r.first_row() < u16::from(t.has_header_row()) + u16::from(total)
        || t.external_metadata().is_some()
        || t.source_metadata().is_some()
        || t.columns().iter().any(|c| c.name().contains(','))
    {
        return None;
    }
    for (c, col) in (r.first_column()..=r.last_column()).zip(t.columns()) {
        if t.has_header_row()
            && grid
                .get_cell(r.first_row().into(), c.into())
                .is_none_or(|cell| cell.is_formula() || cell.value().as_str() != Some(col.name()))
        {
            return None;
        }
    }
    let range = Label::range(
        (r.first_column().into(), r.first_row().into()),
        (
            r.last_column().into(),
            (r.last_row() - u16::from(total)).into(),
        ),
    );
    let mut props = Props::new();
    props.push(Key::wire("name"), t.name().to_owned());
    props.push(Key::wire("ref"), range.as_str().to_owned());
    props.push(
        Key::wire("columns"),
        t.columns()
            .iter()
            .map(|c| c.name())
            .collect::<Vec<_>>()
            .join(","),
    );
    props.push(Key::wire("style"), style.name().to_owned());
    for (name, flag) in [
        ("bandedRows", style.shows_row_stripes()),
        ("bandedCols", style.shows_column_stripes()),
        ("firstCol", style.shows_first_column()),
        ("lastCol", style.shows_last_column()),
        ("headerRow", t.has_header_row()),
        ("totalRow", total),
        ("autoFilter", t.shows_autofilter()),
    ] {
        props.push(Key::wire(name), flag);
    }
    Some(props)
}

pub(in crate::batch::dump) fn emit(
    out: &mut Out,
    book: &Xls,
    source: usize,
    filters: &[Option<Area>],
) {
    let Ok(reader) = book.owner().reader_ref() else {
        return;
    };
    let start = out.items.len();
    let mut growth = 0;
    let mut totals = std::collections::HashMap::new();
    let mut names = None;
    for (sheet, tab) in reader.sheets().iter().enumerate() {
        let Some(grid) = tab
            .parsed_worksheet_index()
            .and_then(|i| reader.xls_worksheet(i).ok())
        else {
            continue;
        };
        if grid.list_objects().is_empty() {
            continue;
        }
        let names = names.get_or_insert_with(|| {
            reader
                .defined_names()
                .iter()
                .map(|n| litchi_xls::sheet_name::key(&n.name))
                .collect::<std::collections::HashSet<_>>()
        });
        let path = format!("/sheet[{}]", sheet + 1);
        let mut omitted = false;
        let mut overlap = false;
        for t in grid.list_objects() {
            let r = t.range();
            if filters.get(sheet + 1).copied().flatten().is_some_and(|a| {
                a.overlaps(Area::new(
                    r.first_row(),
                    r.first_column(),
                    r.last_row(),
                    r.last_column(),
                ))
            }) {
                overlap = true;
                continue;
            }
            if let Some(props) = properties(grid, t)
                && names.insert(litchi_xls::sheet_name::key(t.name()))
            {
                growth += 4096
                    + t.columns()
                        .iter()
                        .map(|c| 128 + c.name().len() * 4)
                        .sum::<usize>();
                if t.has_totals_row() {
                    for c in r.first_column()..=r.last_column() {
                        let row = r.last_row().into();
                        if let Some(cell) = grid.get_cell(row, c.into())
                            && (cell.is_formula()
                                || !matches!(cell.value(), litchi_core::sheet::CellValue::Empty))
                        {
                            let at = Label::cell(c.into(), row);
                            totals
                                .insert(format!("{path}/{}", at.as_str()), out.items.len() - start);
                            growth += cell.formula_bytes().map_or(0, |b| b.len() + 16);
                        }
                    }
                }
                out.add(&path, ElementKind::Table, props);
                omitted |= t.columns().iter().any(|c| {
                    !matches!(
                        c.total_aggregation(),
                        litchi_xls::ListTotalAggregation::None
                            | litchi_xls::ListTotalAggregation::Custom
                    )
                }) || !t.comment().is_empty()
                    || t.autofilter12_criteria().is_some()
                    || !t.opaque_future_records().is_empty();
            } else {
                omitted = true;
            }
        }
        if overlap {
            out.skip_sheet_format(sheet + 1, "XLS tables overlapping the worksheet filter");
        }
        if omitted {
            out.skip_sheet_format(sheet + 1, "XLS tables or table details");
        }
    }
    let count = out.items.len() - start;
    if count == 0 {
        return;
    }
    // An already full cell plan has priority. Replaying it to see if one
    // more table would fit can cost thousands of unrelated cell edits.
    let (_, remaining, size) = replay_cost::remaining(&out.items[..start], source, 0, &mut None);
    if remaining == 0 {
        out.items.truncate(start);
        out.warnings.push(crate::Error::new(
            crate::Code::UnsupportedElement,
            "dump omitted XLS tables at the replay limit",
        ));
        return;
    }
    let before = out.items[..start]
        .iter()
        .position(|item| {
            replay_cost::assigns(item, "protect")
                || replay_cost::assigns(item, "workbook.lockStructure")
        })
        .unwrap_or(start);
    // A table must claim an empty totals row. Insert the optional add
    // before the first write to that row. Dropping it during settlement
    // restores the original cell commands in their exact order.
    let mut ranks = vec![0; out.items.len()];
    let mut first = before;
    if totals.is_empty() {
        out.items[before..].rotate_right(count);
        for (i, rank) in ranks[before..before + count].iter_mut().enumerate() {
            *rank = i as u32 + 1;
        }
    } else {
        let mut positions = vec![before; count];
        for (slot, item) in out.items[..before].iter().enumerate() {
            if let Some(&id) = item.path.as_deref().and_then(|p| totals.get(p)) {
                positions[id] = positions[id].min(slot);
            }
        }
        // Keep earlier tables ahead of later ones even if only the
        // latter have totals. Each existing command moves at most once.
        let mut additions = out.items.split_off(start);
        out.items.resize_with(start + count, Default::default);
        let mut end = start;
        for (i, position) in positions.into_iter().enumerate().rev() {
            first = first.min(position);
            for old in (first..end).rev() {
                out.items.swap(old, old + i + 1);
            }
            out.items[first + i] = std::mem::take(&mut additions[i]);
            ranks[first + i] = i as u32 + 1;
            end = first;
        }
    }
    let near = 2 * (count + start - before + 2 * totals.len()) * (growth + size)
        + 2 * (before - first) * growth
        > remaining;
    let mut omitted = false;
    trial::settle(
        FileFormat::Xls,
        &mut out.items,
        &mut ranks,
        near,
        &|items, _| items.count() * (size + growth) * 2,
        &mut |_, _, _| omitted = true,
    );
    if omitted {
        out.warnings.push(crate::Error::new(
            crate::Code::UnsupportedElement,
            "dump omitted XLS tables at the replay limit",
        ));
    }
}
