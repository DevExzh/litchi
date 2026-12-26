//! Encode a calculated report as a BIFF12 PivotTable view.
use super::Result;
use crate::raw::{Encoder, Kind, Limits, kind::*};
use litchi_sheet::{
    Rect,
    pivot::{
        AxisType, Create, ItemType, View,
        fields::{AxisField, AxisItem, Subtotal},
    },
};
type Writer = Encoder<Vec<u8>>;

fn add(out: &mut Writer, k: Kind, payload: &[u8]) -> Result<()> {
    Ok(out.write_record(k, payload)?)
}
fn word(out: &mut Vec<u8>, n: u32) {
    out.extend_from_slice(&n.to_le_bytes());
}
fn pair(out: &mut Writer, k: Kind, payload: &[u8], end: Kind) -> Result<()> {
    add(out, k, payload)?;
    add(out, end, &[])
}
fn header(out: &mut Writer, k: Kind, n: usize) -> Result<()> {
    add(out, k, &(n as u32).to_le_bytes())
}
fn wide(out: &mut Vec<u8>, text: &str) -> Result<()> {
    Ok(Encoder::new(out, Limits::DEFAULT).write_wide_string(text)?)
}
fn axis(out: &mut Writer, fields: &[AxisField], items: &[AxisItem], row: bool) -> Result<()> {
    let (a, b, c, d) = if row {
        (BEGIN_ISXVD_RWS, END_ISXVD_RWS, BEGIN_SXLI_RWS, END_SXLI_RWS)
    } else {
        (
            BEGIN_ISXVD_COLS,
            END_ISXVD_COLS,
            BEGIN_SXLI_COLS,
            END_SXLI_COLS,
        )
    };
    let mut payload = Vec::new();
    if !fields.is_empty() {
        word(&mut payload, fields.len() as u32);
        for f in fields {
            word(&mut payload, f.x);
        }
        pair(out, a, &payload, b)?;
    }
    if !items.is_empty() {
        header(out, c, items.len())?;
        for it in items {
            payload.clear();
            // BrtBeginSXLI packs the repeated prefix and line type into a word each.
            let k = match it.item_type {
                ItemType::Default => 1,
                ItemType::Grand => 13,
                ItemType::Blank => 14,
                ItemType::Data => 0,
                ItemType::Sum
                | ItemType::CountA
                | ItemType::Avg
                | ItemType::Max
                | ItemType::Min
                | ItemType::Product
                | ItemType::Count
                | ItemType::StdDev
                | ItemType::StdDevP
                | ItemType::Var
                | ItemType::VarP => {
                    return Err(crate::package::error::Error::InvalidFormat(
                        "unexpected custom pivot subtotal",
                    ));
                },
            };
            word(&mut payload, it.r | k << 16);
            // Excel writes a zero-length line with no BrtBeginISXVis
            // on an empty axis. A grand total on a populated axis has
            // one placeholder even when it has no explicit members.
            word(
                &mut payload,
                it.x.len().max(usize::from(!fields.is_empty())) as u32,
            );
            word(&mut payload, it.i);
            add(out, BEGIN_SXLI, &payload)?;
            if !fields.is_empty() {
                payload.clear();
                for x in &it.x {
                    word(&mut payload, *x)
                }
                if payload.is_empty() {
                    word(&mut payload, 0)
                }
                pair(out, BEGIN_ISXVIS, &payload, END_ISXVIS)?;
            }
            add(out, END_SXLI, &[])?;
        }
        add(out, d, &[])?;
    }
    Ok(())
}
pub(super) fn encode(
    name: &str,
    id: u32,
    mut view: View,
    request: &Create,
    area: Rect,
) -> Result<Vec<u8>> {
    let settings = &request.settings;
    let range = super::bounds(area);
    if view.data.len() > 1 {
        view.cols.push(AxisField::DATA_LAYOUT);
    }
    // BrtBeginSXView. Excel uses version 3 with data on columns,
    // a default data position, a single page field per line and indent 1.
    let mut out = Writer::new(vec![], Limits::DEFAULT);
    let mut payload = vec![
        3, 81, 64, 0, 240, 5, 11, 0, 208, 0, 0, 0, 2, 0, 8, 3, 255, 255, 255, 255, 1, 0, 0, 0, 0,
        0, 0, 0,
    ];
    payload[2] |= u8::from(!request.show_drill.unwrap_or(true)) << 4;
    payload[5] |= (u8::from(settings.row_grand_totals.unwrap_or(true)) << 5)
        | (u8::from(settings.col_grand_totals.unwrap_or(true)) << 6);
    payload[6] |= u8::from(settings.grand_total_caption.is_some()) << 4;
    payload[8] |= (u8::from(view.fields[0].compact) * 9) | (u8::from(view.fields[0].outline) * 6);
    word(&mut payload, id);
    wide(&mut payload, name)?;
    wide(&mut payload, "Values")?;
    if let Some(g) = &settings.grand_total_caption {
        wide(&mut payload, g)?
    }
    add(&mut out, BEGIN_SX_VIEW, &payload)?;
    payload.clear();
    for n in range {
        word(&mut payload, n);
    }
    let a = view.location;
    for n in [
        a.first_header_row + range[0],
        a.first_data_row + range[0],
        a.first_data_col + range[2],
        a.row_page_count.unwrap_or(0),
        a.col_page_count.unwrap_or(0),
    ] {
        word(&mut payload, n)
    }
    pair(&mut out, BEGIN_SX_LOCATION, &payload, END_SX_LOCATION)?;
    header(&mut out, BEGIN_SXVDS, view.fields.len())?;
    for f in view.fields {
        payload.clear();
        payload.push(
            match f.axis {
                Some(AxisType::AxisRow) => 1,
                Some(AxisType::AxisCol) => 2,
                Some(AxisType::AxisPage) => 4,
                _ => 0,
            } | (u8::from(f.data_field.unwrap_or(false)) * 8),
        );
        payload.extend([u8::from(f.default_subtotal), 0, u8::from(f.compact) << 4]);
        for n in [
            f.num_fmt_id.unwrap_or(0),
            0x0004_801f | (u32::from(f.outline) << 6) | (u32::from(f.subtotal_top) << 8),
            10,
            u32::MAX,
        ] {
            word(&mut payload, n);
        }
        add(&mut out, BEGIN_SXVD, &payload)?;
        if !f.items.is_empty() {
            header(&mut out, BEGIN_SXVIS, f.items.len())?;
            for item in &f.items {
                let mut data = [0; 7];
                data[0] = u8::from(item.index.is_none());
                data[3..].copy_from_slice(&item.index.unwrap_or(u32::MAX).to_le_bytes());
                pair(&mut out, BEGIN_SXVI, &data, END_SXVI)?;
            }
            add(&mut out, END_SXVIS, &[])?;
        }
        add(&mut out, END_SXVD, &[])?;
    }
    add(&mut out, END_SXVDS, &[])?;
    axis(&mut out, &view.rows, &view.row_items, true)?;
    axis(&mut out, &view.cols, &view.col_items, false)?;
    if !view.pages.is_empty() {
        header(&mut out, BEGIN_SXPIS, view.pages.len())?;
        for f in view.pages {
            payload.clear(); // A report filter initially selects all items.
            for n in [f.fld, 0x10_00fe, 0] {
                word(&mut payload, n);
            }
            payload.push(0);
            pair(&mut out, BEGIN_SXPI, &payload, END_SXPI)?;
        }
        add(&mut out, END_SXPIS, &[])?;
    }
    header(&mut out, BEGIN_SXDIS, view.data.len())?;
    for f in view.data {
        use Subtotal::{
            Average, Count, CountNums, Max, Min, Product, StdDev, StdDevP, Sum, Var, VarP,
        };
        payload.clear();
        for n in [
            f.fld,
            match f.subtotal {
                Sum => 0,
                Count => 1,
                Average => 2,
                Max => 3,
                Min => 4,
                Product => 5,
                CountNums => 6,
                StdDev => 7,
                StdDevP => 8,
                Var => 9,
                VarP => 10,
            },
            0,
            0,
            0,
            f.num_fmt_id.unwrap_or(0),
        ] {
            word(&mut payload, n);
        }
        payload.push(u8::from(f.name.is_some()));
        if let Some(n) = &f.name {
            wide(&mut payload, n)?
        }
        pair(&mut out, BEGIN_SXDI, &payload, END_SXDI)?;
    }
    add(&mut out, END_SXDIS, &[])?;
    {
        let s = request.style();
        payload.clear();
        let mut flags = 0;
        for (i, x) in [
            s.show_last_column,
            s.show_row_stripes,
            s.show_col_stripes,
            s.show_row_headers,
            s.show_col_headers,
        ]
        .iter()
        .enumerate()
        {
            flags |= (u8::from(x.unwrap_or(false))) << (i + 1);
        }
        payload.extend([flags, 0]);
        wide(
            &mut payload,
            s.name.as_deref().unwrap_or("PivotStyleLight16"),
        )?;
        add(&mut out, TABLE_STYLE_CLIENT, &payload)?;
    }
    add(&mut out, END_SX_VIEW, &[])?;
    Ok(out.finish())
}
