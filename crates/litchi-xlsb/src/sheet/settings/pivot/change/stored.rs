//! Recover field settings before calculating new axis items from the current cells.
mod cache;
mod looks;

use super::{Create, Existing, Result, Settings, Staged, unsupported, view};
use crate::{
    Workbook,
    package::{error::Error, pivot::PivotCacheItemValue},
    raw::{Cursor, Record, Records, kind::*},
};
use litchi_ooxml_common::excel_key;
use litchi_sheet::pivot::{
    AxisType, Layout, Order, SortType,
    cache::Item,
    fields::{Field, Subtotal},
    identity,
    keep::{Keep, Kept, Measure},
};
use looks::Looks;

/// Something that the rebuilt report could not have.
#[cold]
#[inline(never)]
fn lost(what: impl std::fmt::Display) -> Error {
    Error::PivotContent("source", format!("this change would lose {what}"))
}

// The final member is a BIFF12 wide string. Do not discard a trailing
// extension when regenerating a record with a different string length.
#[inline(never)]
fn ends_in_text(data: &[u8], at: usize) -> bool {
    litchi_core::binary::read_u32_le_at(data, at)
        .is_ok_and(|n| data.len() == (n as usize).saturating_mul(2).saturating_add(at + 4))
}

/// Pass over the unique number that Excel gives to each revision of a part.
/// A new part needs none.
fn bookkeeping(record: &Record<'_>, records: &mut Records<'_>) -> Result<bool> {
    if record.kind() != AC_BEGIN || record.payload() != [1, 0, 0, 16, 0, 128] {
        return Ok(false);
    }
    let id = records.step().transpose()?;
    let end = records.step().transpose()?;
    Ok(
        id.is_some_and(|r| r.kind() == REVISION_PTR && r.len() == 16)
            && end.is_some_and(|r| r.kind() == AC_END && r.is_empty()),
    )
}

/// A byte of a record, the bits to compare, their usual value, and what
/// another value means.
type Rule = (usize, u8, u8, &'static str);

#[inline(never)]
fn unusual(data: &[u8], rules: &[Rule]) -> Option<&'static str> {
    rules
        .iter()
        .find_map(|&(at, mask, usual, what)| (data.get(at)? & mask != usual).then_some(what))
}

// The other members of BrtBeginSXView remain as they are.
static VIEW: &[Rule] = &[
    (1, 0x20, 0, "the totals that include hidden items"),
    (
        1,
        0x40,
        0x40,
        "the label of report filters with several items",
    ),
    (3, 0x80, 0, "the hidden field headers"),
    (4, 0x0c, 0, "the rows or columns without data"),
    (5, 0x02, 0, "the text for error values"),
    (5, 0x04, 0x04, "the setting for empty cells"),
    (5, 0x08, 0, "the arrangement of the report filters"),
    (5, 0x10, 0, "the subtotals that include hidden items"),
    (6, 0x04, 0, "the merged labels (mergeLabels)"),
    (8, 0x80, 0x80, "the text for empty cells"),
    (13, 0xff, 0, "the arrangement of the report filters"),
    (
        16,
        0xff,
        0xff,
        "the position of the values among the fields",
    ),
    (
        17,
        0xff,
        0xff,
        "the position of the values among the fields",
    ),
    (
        18,
        0xff,
        0xff,
        "the position of the values among the fields",
    ),
    (
        19,
        0xff,
        0xff,
        "the position of the values among the fields",
    ),
];

// BrtBeginSXVD. Without automatic sorting, its direction has no meaning.
static FIELD: &[Rule] = &[
    (0, 0xf0, 0, "unknown settings of the field"),
    (1, 0xfe, 0, "the custom subtotals of the field"),
    (2, 0xff, 0, "the custom subtotals of the field"),
    (3, 0x02, 0, "the hidden filter button of the field"),
    (3, 0x40, 0, "the subtotal caption of the field"),
    (3, 0x8d, 0, "the data cube settings of the field"),
    (8, 0x1f, 0x1f, "the areas that do not allow the field"),
    (8, 0x20, 0, "the items without data of the field"),
    (9, 0x06, 0, "the server filter of the field"),
    (9, 0x08, 0, "the page breaks after the items of the field"),
    (9, 0x40, 0, "the top or bottom filter of the field"),
    (10, 0x02, 0, "the value filter of the field"),
    (10, 0x08, 0, "the choice of several items of the field"),
    (10, 0x10, 0, "the sort setting of the field"),
    (10, 0xe1, 0, "the data cube settings of the field"),
    (11, 0x01, 0, "the data cube settings of the field"),
    (12, 0xff, 10, "the top or bottom filter of the field"),
    (13, 0xff, 0, "the top or bottom filter of the field"),
    (14, 0xff, 0, "the top or bottom filter of the field"),
    (15, 0xff, 0, "the top or bottom filter of the field"),
    (16, 0xff, 0xff, "the top or bottom filter of the field"),
    (17, 0xff, 0xff, "the top or bottom filter of the field"),
    (18, 0xff, 0xff, "the top or bottom filter of the field"),
    (19, 0xff, 0xff, "the top or bottom filter of the field"),
];

// BrtBeginSXVI of a member.
static MEMBER: &[Rule] = &[
    (0, 0xff, 0, "the custom subtotals of the field"),
    (1, 0x01, 0, "the hidden items of the field"),
    (1, 0x02, 0, "the collapsed items of the field"),
    (1, 0x04, 0, "the calculated items of the field"),
    (1, 0x10, 0, "the renamed items of the field"),
    (1, 0xe0, 0, "the data cube settings of the field"),
    (2, 0xff, 0, "the data cube settings of the field"),
];

#[inline(never)]
fn member(value: &PivotCacheItemValue) -> Result<Box<str>> {
    use PivotCacheItemValue as V;
    let item = match value {
        V::Number(n) => Item::Number(*n),
        V::Boolean(b) => Item::Boolean(*b),
        V::Missing => Item::Missing,
        V::String(s) => Item::String(s.to_string()),
        V::Error(e) => Item::Error(
            crate::cell_values::CellError::from_code(*e as u8)?
                .as_str()
                .into(),
        ),
        V::DateTime(d) => {
            // The record has the displayed date, which is a day ahead of the
            // calendar before March 1900.
            let (year, month, day) = match (d.year, d.month, d.day) {
                (1900, 1, day @ 0..=1) => (1899, 12, 30 + day),
                (1900, 2, 1) => (1900, 1, 31),
                (1900, month @ 1..=2, day) if day > 0 => (1900, month, day - 1),
                date => date,
            };
            Item::DateTime(format!(
                "{year:04}-{month:02}-{day:02}T{:02}:{:02}:{:02}",
                d.hour, d.minute, d.second
            ))
        },
        V::Index(_) => return Err(lost("the grouped items of a field")),
    };
    Ok(identity(&item, excel_key))
}

fn layout_of(field: &[u8]) -> Layout {
    match (field[3] & 16 != 0, field[8] & 64 != 0) {
        (_, false) => Layout::Tabular,
        (true, true) => Layout::Compact,
        (false, true) => Layout::Outline,
    }
}

/// The settings of the whole report, with the captions that its cells show.
#[inline(never)]
fn frame(
    b: &[u8],
    limits: crate::raw::Limits,
    measures: usize,
    keep: &mut Keep,
) -> Result<view::Frame> {
    if let Some(what) = unusual(b, VIEW) {
        return Err(lost(what));
    }
    let mut frame = view::Frame::default();
    let mut c = Cursor::new(b, "BrtBeginSXView", limits);
    frame.head.copy_from_slice(c.read_bytes(28)?);
    // A single measure is on no axis, whatever the record says.
    if frame.head[12] != 2 && measures > 1 {
        return Err(lost("the values on rows"));
    }
    frame.head[12] = 2;
    c.skip(4)?;
    c.read_wide_string()?;
    if b[6] & 8 != 0 {
        frame.caption = Some(c.read_wide_string()?);
    }
    if b[6] & 16 != 0 {
        c.read_wide_string()?;
    }
    let rest = c.position();
    let mut captions = [None, None];
    for (at, mask, usual, caption) in [
        (8, 0x40, 0x40, None),
        (6, 0x20, 0, None),
        (6, 0x40, 0, None),
        (6, 0x80, 0, None),
        (7, 0x40, 0, None),
        (9, 0x08, 0, Some(1)),
        (9, 0x04, 0, Some(0)),
    ] {
        if b[at] & mask != usual {
            let text = c.read_wide_string()?;
            if let Some(i) = caption {
                captions[i] = Some(text);
            }
        }
    }
    c.finish()?;
    frame.tail = b[rest..].to_vec();
    keep.data_caption.clone_from(&frame.caption);
    [keep.row_caption, keep.col_caption] = captions;
    Ok(frame)
}

pub(super) fn read(
    stage: &Staged,
    book: &Workbook,
    grid: &crate::sheet::Grid,
    old: &Existing,
    request: &mut Create,
    change: &Settings,
) -> Result<(Keep, view::Frame)> {
    let r = &old.report;
    let t = &r.table;
    if request.source.is_empty() {
        // A sheet with a name means that only that sheet knows the name.
        let place = t.source_name.as_ref().or(t.source_ref.as_ref());
        request.source = match (&t.source_sheet, place) {
            (Some(sheet), Some(place)) => format!("'{}'!{place}", sheet.replace('\'', "''")),
            (None, Some(name)) if t.source_name.is_some() => name.clone(),
            _ => return Err(unsupported("pivot requires a local worksheet source")),
        };
    }
    if r.repeat_labels && change.repeat_labels != Some(false) {
        return Err(unsupported(
            "turn off repeatLabels before changing pivot fields",
        ));
    }
    if r.settings.blank_rows == Some(true) && change.blank_rows != Some(false) {
        return Err(unsupported(
            "turn off blankRows before changing pivot fields",
        ));
    }
    if r.settings.layout == Some(Layout::Classic) && change.layout.is_none() {
        return Err(unsupported(
            "switch the classic pivot layout to tabular before changing fields",
        ));
    }
    let def = book
        .pivot_cache_definition(t.cache_id)
        .ok_or_else(|| unsupported("missing workbook pivot cache"))?;
    cache::check(stage, old, def)?;
    let limits = stage.raw_limits();
    let mut keep = Keep {
        subtotal: r.settings.subtotals,
        ..Default::default()
    };
    let bytes = stage.blob(&old.uri)?;
    let mut frame = view::Frame::default();
    let mut looks = Looks::new(book, grid, t)?;
    let mut records = Records::new(bytes, limits);
    let mut fields = def.fields.iter();
    let mut column = None;
    let mut members = Vec::new();
    let mut seen = Vec::new();
    let mut data = t.data_fields.iter();
    let mut layout = None;
    while let Some(record) = records.step() {
        let record = record?;
        let b = record.payload();
        match record.kind() {
            BEGIN_SX_VIEW if b.len() >= 32 => {
                frame = self::frame(b, limits, t.data_fields.len(), &mut keep)?;
            },
            BEGIN_SXVD if b.len() >= 20 => {
                let f = fields
                    .next()
                    .ok_or_else(|| unsupported("pivot field does not match the cache"))?;
                if b[8] & 128 != 0 && change.blank_rows != Some(false) {
                    return Err(unsupported(
                        "turn off blankRows before changing pivot fields",
                    ));
                }
                if let Some(what) = unusual(b, FIELD) {
                    return Err(lost(format!("{what} \"{}\"", f.name)));
                }
                let name = if b[3] & 32 != 0 && ends_in_text(b, 20) {
                    let mut c = Cursor::new(b, "BrtBeginSXVD", limits);
                    c.skip(20)?;
                    Some(c.read_wide_string()?)
                } else if b.len() == 20 {
                    None
                } else {
                    return Err(lost(format!(
                        "unknown settings of the field \"{}\"",
                        f.name
                    )));
                };
                let axis = match b[0] & 7 {
                    1 => Some(AxisType::AxisRow),
                    2 => Some(AxisType::AxisCol),
                    4 => Some(AxisType::AxisPage),
                    _ => None,
                };
                if b[0] & 3 == 0 && b[9] & 16 != 0 {
                    return Err(lost(format!(
                        "the automatic sorting of the field \"{}\"",
                        f.name
                    )));
                }
                if b[0] & 3 != 0 {
                    let own = layout_of(b);
                    if *layout.get_or_insert(own) != own && change.layout.is_none() {
                        return Err(lost("the different layouts of the fields"));
                    }
                    if b[0] & 1 != 0 && own != Layout::Tabular && b[1] & 1 != 0 && b[9] & 1 == 0 {
                        return Err(lost(format!(
                            "the subtotals below the groups of the field \"{}\"",
                            f.name
                        )));
                    }
                }
                let format = litchi_core::binary::read_u32_le_at(b, 4)?;
                let field = Field {
                    axis,
                    name,
                    default_subtotal: b[1] != 0,
                    subtotal_top: b[9] & 1 != 0,
                    include_new_items_in_filter: Some(b[10] & 4 == 0),
                    num_fmt_id: (format != 0).then_some(format),
                    ..Default::default()
                };
                column = Some((f, field));
                seen.clear();
                seen.resize(f.shared_items.items.len(), false);
            },
            BEGIN_SXVI if b == [1, 0, 0, 255, 255, 255, 255] => {},
            BEGIN_SXVI if b.len() >= 7 => {
                let Some((f, _)) = column.as_ref() else {
                    return Err(unsupported("pivot item outside its field"));
                };
                if let Some(what) = unusual(b, MEMBER) {
                    return Err(lost(format!("{what} \"{}\"", f.name)));
                }
                let i = litchi_core::binary::read_u32_le_at(b, 3)? as usize;
                if b.len() != 7 || seen.get_mut(i).is_none_or(|v| std::mem::replace(v, true)) {
                    return Err(unsupported("invalid or repeated pivot member"));
                }
                // A missing item is one that the source no longer holds.
                if b[1] & 8 == 0 {
                    members.push(member(&f.shared_items.items[i].value)?);
                }
            },
            END_SXVD if b.is_empty() => {
                if let Some((f, field)) = column.take() {
                    if field.axis.is_some() && seen.contains(&false) {
                        return Err(unsupported("pivot field has a partial item list"));
                    }
                    keep.fields.insert(
                        excel_key(&f.name),
                        Kept {
                            field,
                            members: std::mem::take(&mut members),
                        },
                    );
                }
            },
            BEGIN_SXPI if b.len() == 13 && b[4..8] == [254, 0, 16, 0] && b[12] == 0 => {},
            BEGIN_SXPI => return Err(lost("the selection of a report filter")),
            BEGIN_SXDI if b.len() >= 25 && b[8..12] != [0; 4] => {
                return Err(lost("the calculation of a value (showDataAs)"));
            },
            BEGIN_SXDI
                if (b.len() == 25 && b[24] == 0)
                    || (b.get(24) == Some(&1) && ends_in_text(b, 25)) =>
            {
                use Subtotal::*;
                static FUNCTIONS: &[Subtotal] = &[
                    Sum, Count, Average, Max, Min, Product, CountNums, StdDev, StdDevP, Var, VarP,
                ];
                let f = data
                    .next()
                    .ok_or_else(|| unsupported("pivot measure does not match its field"))?;
                let subtotal = FUNCTIONS
                    .iter()
                    .find(|s| s.to_pivot_value_function() == f.function)
                    .ok_or_else(|| unsupported("custom pivot aggregate"))?;
                keep.measures.push(Measure {
                    field: excel_key(&f.field_name),
                    subtotal: *subtotal,
                    caption: f.display_name.clone(),
                    number_format: r.number_formats.get(keep.measures.len()).copied().flatten(),
                    style: None,
                });
            },
            BEGIN_SXLI_RWS | BEGIN_SXLI_COLS if b.len() == 4 => {
                looks.rows(record.kind() == BEGIN_SXLI_RWS);
            },
            BEGIN_SXLI if b.len() == 12 => looks.line(b)?,
            // The repeated labels of a field, which the settings govern.
            FRT_BEGIN if b == [2, 14, 0, 0] && column.is_some() => {
                let labels = records.step().transpose()?;
                let end = records.step().transpose()?;
                if !labels.is_some_and(|v| {
                    v.kind() == SXVD14
                        && v.len() == 12
                        && v.payload()[..4] == [0; 4]
                        && v.payload()[8..] == [0; 4]
                }) || !end.is_some_and(|v| v.kind() == FRT_END && v.is_empty())
                {
                    return Err(lost("an unknown extension of a field"));
                }
            },
            FRT_BEGIN => {
                keep.headless |= hides_heading(b, &mut records)?;
                frame
                    .extensions
                    .extend_from_slice(&bytes[record.offset()..records.offset()]);
            },
            BEGIN_SX_LOCATION if b.len() == 36 => looks.location(b)?,
            BEGIN_SXVDS | BEGIN_SXVIS | BEGIN_SXPIS | BEGIN_SXDIS if b.len() == 4 => {},
            BEGIN_ISXVD_RWS | BEGIN_ISXVD_COLS | BEGIN_ISXVIS if b.len().is_multiple_of(4) => {},
            TABLE_STYLE_CLIENT if frame.style.is_empty() => {
                frame.style = bytes[record.offset()..records.offset()].to_vec();
            },
            END_SX_LOCATION | END_SXVDS | END_SXVIS | END_SXVI | END_ISXVD_RWS | END_ISXVD_COLS
            | END_SXLI_RWS | END_SXLI_COLS | END_SXLI | END_ISXVIS | END_SXPIS | END_SXPI
            | END_SXDIS | END_SXDI | END_SX_VIEW
                if b.is_empty() => {},
            _ if bookkeeping(&record, &mut records)? => {},
            BEGIN_SX_FORMATS => return Err(lost("the formats of single areas")),
            BEGIN_SX_CRT_FORMATS => return Err(lost("the formats of a pivot chart")),
            BEGIN_SX_COND_FMTS => return Err(lost("a conditional format")),
            BEGIN_SX_FILTERS => return Err(lost("the filters of a field")),
            BEGIN_PRULE => return Err(lost("the automatic sorting by a value")),
            kind => {
                return Err(lost(format!("the pivot view record {}", kind.get())));
            },
        }
    }
    if !r.uniform_sort() {
        return Err(lost("the different automatic sorting of the fields"));
    }
    let custom = frame.head[9] & 64 == 0;
    request.selection.order =
        r.sorted_fields
            .first()
            .map(|(_, direction)| match (direction, custom) {
                (SortType::Descending, false) => Order::Descending,
                (SortType::Descending, true) => Order::CustomDescending,
                (_, false) => Order::Ascending,
                (_, true) => Order::CustomAscending,
            });
    request.settings.layout = layout.or(r.settings.layout);
    let total = looks.finish(layout, &mut keep);
    if request.settings.grand_total_caption.is_none() {
        frame.shown_total = total.is_some();
        request.settings.grand_total_caption = total;
    }
    Ok((keep, frame))
}

/// Pass over an extension of the whole report that suits the new report as it
/// is. The result tells whether it hides the heading of several values.
fn hides_heading(id: &[u8], records: &mut Records<'_>) -> Result<bool> {
    let first = records.step().transpose()?;
    let headless = match (&first, id) {
        // Defaults for the fields that somebody adds in Excel.
        (Some(r), [3, 17, 0, 0]) if r.kind() == BEGIN_SX_VIEW_DEFAULTS && r.len() == 3 => false,
        // Alternative texts and the setting for the heading of the values.
        (Some(r), [2, 14, 0, 0]) if r.kind() == BEGIN_SX_VIEW14 && r.len() >= 9 => {
            r.payload()[4] & 16 == 0
        },
        _ => return Err(lost("an unknown extension of the pivot table")),
    };
    let end = records.step().transpose()?;
    let last = records.step().transpose()?;
    if !end
        .is_some_and(|r| matches!(r.kind(), END_SX_VIEW14 | END_SX_VIEW_DEFAULTS) && r.is_empty())
        || !last.is_some_and(|r| r.kind() == FRT_END && r.is_empty())
    {
        return Err(lost("an unknown extension of the pivot table"));
    }
    Ok(headless)
}
