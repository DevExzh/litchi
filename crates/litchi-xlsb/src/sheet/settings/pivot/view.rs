//! Encode a calculated report as a BIFF12 PivotTable view.
use crate::raw::Result;
use crate::raw::{Encoder, Kind, Limits, kind::*};
use litchi_sheet::{
    Rect,
    pivot::{
        AxisType, Create, ItemType, Layout, Settings, SortType, View,
        fields::{AxisField, AxisItem, Subtotal},
    },
};
type Writer = Encoder<Vec<u8>>;

#[inline(never)]
fn add(out: &mut Writer, k: Kind, payload: &[u8]) -> Result<()> {
    out.write_record(k, payload)
}
#[inline(never)]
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
    Encoder::new(out, Limits::DEFAULT).write_wide_string(text)
}
fn axis(out: &mut Writer, fields: &[AxisField], items: &[AxisItem], row: bool) -> Result<()> {
    let (field_begin, field_end, item_begin, item_end) = if row {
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
        pair(out, field_begin, &payload, field_end)?;
    }
    if !items.is_empty() {
        header(out, item_begin, items.len())?;
        for it in items {
            payload.clear();
            // BrtBeginSXLI packs the repeated prefix and line type into a word each.
            let k = match it.item_type {
                ItemType::Default => 1,
                ItemType::Grand => 13,
                ItemType::Blank => 14,
                ItemType::Data => 0,
                ItemType::Sum => 2,
                ItemType::CountA => 3,
                ItemType::Avg => 4,
                ItemType::Max => 5,
                ItemType::Min => 6,
                ItemType::Product => 7,
                ItemType::Count => 8,
                ItemType::StdDev => 9,
                ItemType::StdDevP => 10,
                ItemType::Var => 11,
                ItemType::VarP => 12,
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
        add(out, item_end, &[])?;
    }
    Ok(())
}
/// The members of a report that do not follow from its fields.
pub(super) struct Frame {
    /// The fixed members of BrtBeginSXView before the cache number.
    pub(super) head: [u8; 28],
    /// The heading of several values.
    pub(super) caption: Option<String>,
    /// The encoded texts after the caption of the grand total.
    pub(super) tail: Vec<u8>,
    /// The complete style record of a stored report.
    pub(super) style: Vec<u8>,
    /// Complete records that follow the style.
    pub(super) extensions: Vec<u8>,
    /// The caption of the grand total is only that of the saved cells.
    pub(super) shown_total: bool,
}

impl Default for Frame {
    /// Excel uses version 3 with data on columns, a default data position, a
    /// single page field per line and indent 1.
    fn default() -> Self {
        Self {
            head: [
                3, 81, 64, 0, 240, 5, 11, 0, 208, 0, 0, 0, 2, 0, 8, 3, 255, 255, 255, 255, 1, 0, 0,
                0, 0, 0, 0, 0,
            ],
            caption: Some("Values".into()),
            tail: Vec::new(),
            style: Vec::new(),
            extensions: Vec::new(),
            shown_total: false,
        }
    }
}

impl Frame {
    pub(super) fn new(request: &Create) -> Self {
        let mut frame = Self::default();
        frame.head[2] |= u8::from(!request.show_drill.unwrap_or(true)) << 4;
        frame.set_layout(request.settings.layout.unwrap_or(Layout::Compact));
        frame
    }

    /// Whether new fields are compact or outlined, and the drop zones.
    pub(super) fn set_layout(&mut self, layout: Layout) {
        self.head[8] = (self.head[8] & !31) | layout_bits(layout);
    }

    fn root(&self, name: &str, id: u32, settings: &Settings) -> Result<Vec<u8>> {
        let mut head = self.head;
        head[5] = (head[5] & !0x60)
            | (u8::from(settings.row_grand_totals.unwrap_or(true)) << 5)
            | (u8::from(settings.col_grand_totals.unwrap_or(true)) << 6);
        let total = settings
            .grand_total_caption
            .as_ref()
            .filter(|_| !self.shown_total);
        head[6] = (head[6] & !0x18)
            | (u8::from(self.caption.is_some()) << 3)
            | (u8::from(total.is_some()) << 4);
        let mut payload = head.to_vec();
        word(&mut payload, id);
        wide(&mut payload, name)?;
        for text in self.caption.iter().chain(total) {
            wide(&mut payload, text)?;
        }
        payload.extend_from_slice(&self.tail);
        Ok(payload)
    }
}

pub(super) fn layout_bits(layout: Layout) -> u8 {
    match layout {
        Layout::Classic => 0,
        Layout::Compact => 31,
        Layout::Outline => 22,
        Layout::Tabular => 16,
    }
}

pub(super) fn encode(
    name: &str,
    id: u32,
    view: &View,
    frame: &Frame,
    request: &Create,
    area: Rect,
    limits: Limits,
) -> Result<Vec<u8>> {
    let range = super::bounds(area);
    let mut out = Writer::new(vec![], limits);
    let mut payload = frame.root(name, id, &request.settings)?;
    add(&mut out, BEGIN_SX_VIEW, &payload)?;
    payload.clear();
    for n in range {
        word(&mut payload, n);
    }
    let a = &view.location;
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
    for f in &view.fields {
        payload.clear();
        payload.push(
            match f.axis {
                Some(AxisType::AxisRow) => 1,
                Some(AxisType::AxisCol) => 2,
                Some(AxisType::AxisPage) => 4,
                _ => 0,
            } | (u8::from(f.data_field.unwrap_or(false)) * 8),
        );
        payload.extend([
            u8::from(f.default_subtotal),
            0,
            (u8::from(f.compact) << 4) | (u8::from(f.name.is_some()) << 5),
        ]);
        for n in [
            f.num_fmt_id.unwrap_or(0),
            0x801f
                | (u32::from(f.outline) << 6)
                | (u32::from(f.subtotal_top) << 8)
                | match f.sort_type {
                    SortType::Manual => 0,
                    SortType::Ascending => 0x3000,
                    SortType::Descending => 0x1000,
                }
                | (u32::from(f.include_new_items_in_filter != Some(true)) << 18),
            10,
            u32::MAX,
        ] {
            word(&mut payload, n);
        }
        if let Some(name) = &f.name {
            wide(&mut payload, name)?;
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
        for f in &view.pages {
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
    for f in &view.data {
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
    if frame.style.is_empty() {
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
    // The stored records are complete, with their headers.
    let mut out = out.finish();
    out.extend_from_slice(&frame.style);
    out.extend_from_slice(&frame.extensions);
    Encoder::new(&mut out, limits).write_record(END_SX_VIEW, &[])?;
    Ok(out)
}
