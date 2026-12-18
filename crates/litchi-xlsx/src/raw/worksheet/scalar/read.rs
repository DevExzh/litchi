//! Check an entire sheet before resolving workbook dependencies. Keep the
//! lexical values together so iteration can release the XML before yielding
//! the first cell, without allocating an owned cell for every record.

use super::{Address, Envelope, Outline, Scalar, Store, Stored, Text, Value, metadata, row, scan};
use crate::cell::{Cell, Date, Number};
use crate::error::{Result, allocation};
use crate::formula::{Cache, Formula, Kind};
use litchi_sheet::{Rect, Row};

// The scanner bounds each lexical value to at most 32,767 bytes. Concatenate
// them in visit order so records need lengths but no pointers or offsets.
#[derive(Clone, Copy)]
enum Payload {
    Empty,
    Bool(bool),
    Number(u16),
    Text(u16),
    Date,
    Shared,
    Formula,
}

#[derive(Default)]
struct Values<'a> {
    data: Data,
    dates: Vec<&'a str>,
}

fn append(text: &mut String, value: &str) -> Option<u16> {
    let len = u16::try_from(value.len()).ok()?;
    text.try_reserve(value.len()).ok()?;
    text.push_str(value);
    Some(len)
}

impl<'a> Values<'a> {
    fn push(&mut self, at: Address, value: Scalar<'a>) -> Option<()> {
        let payload = match value {
            Scalar::Empty { .. } => Payload::Empty,
            Scalar::Bool(b) => Payload::Bool(b),
            Scalar::Number(n) => Payload::Number(append(&mut self.data.text, n)?),
            Scalar::Text(t) => Payload::Text(append(&mut self.data.text, t)?),
            Scalar::Date(t) => {
                self.dates.try_reserve(1).ok()?;
                self.dates.push(t);
                Payload::Date
            },
            Scalar::Shared(index) => {
                self.data.shared.try_reserve(1).ok()?;
                self.data.shared.push(index);
                Payload::Shared
            },
            Scalar::Formula { expression, cached } => {
                self.data.formulas.try_reserve(1).ok()?;
                self.data.formulas.push((
                    append(&mut self.data.text, expression)?,
                    append(&mut self.data.text, cached)?,
                ));
                Payload::Formula
            },
        };
        self.data.records.try_reserve(1).ok()?;
        self.data.records.push((at, payload));
        Some(())
    }

    fn resolve(mut self) -> Option<Data> {
        // Validate dates after resolving dependencies and before publishing
        // any cells. A declined scan drops the same buffers as a full read.
        self.data.dates.try_reserve_exact(self.dates.len()).ok()?;
        for date in self.dates {
            self.data.dates.push(Date::new(date).ok()?);
        }
        Some(self.data)
    }
}

#[derive(Default)]
struct Data {
    records: Vec<(Address, Payload)>,
    text: String,
    dates: Vec<Date>,
    shared: Vec<usize>,
    formulas: Vec<(u16, u16)>,
}

#[derive(Clone, Copy, Default)]
struct Offsets {
    text: usize,
    date: usize,
    shared: usize,
    formula: usize,
}

pub(crate) struct Cells<'a> {
    data: &'a Data,
    next: usize,
    offsets: Offsets,
    strings: &'a [Text],
}

// Dropping a large mapping at its full size raises glibc's mmap threshold.
// The caller's growing result can then leave earlier allocations resident
// across sheets. Shrink these temporary buffers before releasing them.
#[cfg(all(target_os = "linux", target_env = "gnu"))]
pub(crate) fn release_buffer<T>(buffer: &mut Vec<T>) {
    let keep = (64 * 1024) / size_of::<T>().max(1);
    if buffer.capacity() > keep {
        buffer.clear();
        buffer.shrink_to(keep);
    }
}

#[cfg(all(target_os = "linux", target_env = "gnu"))]
impl Drop for Data {
    fn drop(&mut self) {
        release_buffer(&mut self.records);
        release_buffer(&mut std::mem::take(&mut self.text).into_bytes());
    }
}

impl Offsets {
    fn advance(&mut self, payload: Payload, data: &Data) {
        match payload {
            Payload::Empty | Payload::Bool(_) => (),
            Payload::Number(n) | Payload::Text(n) => self.text += usize::from(n),
            Payload::Date => self.date += 1,
            Payload::Shared => self.shared += 1,
            Payload::Formula => {
                let (expression, cached) = data.formulas[self.formula];
                self.text += usize::from(expression) + usize::from(cached);
                self.formula += 1;
            },
        }
    }
}

impl<'a> Cells<'a> {
    fn new(data: &'a Data, strings: &'a [Text]) -> Self {
        Self {
            data,
            next: 0,
            offsets: Offsets::default(),
            strings,
        }
    }
}

impl Iterator for Cells<'_> {
    type Item = (Address, Cell, Option<usize>);

    fn next(&mut self) -> Option<Self::Item> {
        let data = self.data;
        let &(at, payload) = data.records.get(self.next)?;
        self.next += 1;
        let start = self.offsets;
        self.offsets.advance(payload, data);
        let text = || &data.text[start.text..self.offsets.text];
        let mut shared = None;
        let cell = match payload {
            Payload::Empty => Cell::Empty,
            Payload::Bool(b) => Cell::Value(Value::Bool(b)),
            Payload::Number(_) => Cell::Value(Value::Number(Number::from_validated(text()))),
            Payload::Text(_) => Cell::Value(Value::text(text())),
            Payload::Date => Cell::Value(Value::Date(data.dates[start.date].clone())),
            Payload::Shared => {
                let index = data.shared[start.shared];
                shared = Some(index);
                Cell::Value(Value::Text(self.strings[index].clone()))
            },
            Payload::Formula => {
                let (expression, cached) =
                    text().split_at(usize::from(data.formulas[start.formula].0));
                Cell::Formula(Formula::parsed(
                    expression.to_owned(),
                    Kind::Scalar,
                    Some(Cache::stored(Value::Number(Number::from_validated(cached)))),
                ))
            },
        };
        Some((at, cell, shared))
    }
}

struct Layout {
    styles: Vec<(u32, u32)>,
    rows: Vec<Row>,
    store: Store,
}

// Keep a starting position for each short run of records. A binary search
// finds the address, then at most one run of payload lengths needs summing.
const RECORDS_PER_RUN: usize = 64;

pub(crate) struct Projection {
    pub(crate) snapshot: Snapshot,
    offsets: Vec<Offsets>,
    pub(crate) extent: Option<Rect>,
}

pub(crate) struct Snapshot {
    data: Data,
    layout: Layout,
}

impl Snapshot {
    pub(crate) fn cells<'s>(&'s self, strings: &'s [Text]) -> Cells<'s> {
        Cells::new(&self.data, strings)
    }

    pub(crate) fn store(&self, strings: &[Text]) -> Result<Store> {
        self.layout.materialize(self.cells(strings))
    }

    pub(crate) fn indexed(self) -> Option<Projection> {
        let data = &self.data;
        let mut offsets = Vec::new();
        offsets
            .try_reserve_exact(data.records.len().div_ceil(RECORDS_PER_RUN))
            .ok()?;
        let mut pos = Offsets::default();
        let mut extent: Option<Rect> = None;
        for chunk in data.records.chunks(RECORDS_PER_RUN) {
            offsets.push(pos);
            for &(at, payload) in chunk {
                let rect = Rect::single(at);
                extent = Some(extent.map_or(rect, |old| old.union(rect)));
                pos.advance(payload, data);
            }
        }
        Some(Projection {
            snapshot: self,
            offsets,
            extent,
        })
    }
}

impl Projection {
    pub(crate) fn weight_bytes(&self) -> usize {
        let data = &self.snapshot.data;
        size_of::<Self>()
            + data.records.capacity() * size_of::<(Address, Payload)>()
            + data.text.capacity()
            + data.dates.capacity() * size_of::<Date>()
            + data.dates.iter().map(|date| date.len()).sum::<usize>()
            + data.shared.capacity() * size_of::<usize>()
            + data.formulas.capacity() * size_of::<(u16, u16)>()
            + self.offsets.capacity() * size_of::<Offsets>()
            + self.snapshot.layout.styles.capacity() * size_of::<(u32, u32)>()
            + self.snapshot.layout.rows.capacity() * size_of::<Row>()
            + self.snapshot.layout.store.weight_bytes()
    }

    pub(crate) fn covered(&self, at: Address) -> Option<Rect> {
        self.snapshot.layout.store.view(at).merge()
    }

    pub(crate) fn selected<'s>(
        &'s self,
        range: Rect,
        strings: &'s [Text],
    ) -> impl Iterator<Item = (Address, Cell)> + 's {
        let mut cells = self.snapshot.cells(strings);
        let next = self
            .snapshot
            .data
            .records
            .partition_point(|(at, _)| *at < range.start());
        if next < self.snapshot.data.records.len() {
            let run = next / RECORDS_PER_RUN;
            cells.offsets = self.offsets[run];
            for &(_, payload) in &self.snapshot.data.records[run * RECORDS_PER_RUN..next] {
                cells.offsets.advance(payload, &self.snapshot.data);
            }
        }
        cells.next = next;
        std::iter::from_fn(move || {
            while let Some(&(at, payload)) = cells.data.records.get(cells.next) {
                let (end_row, end_column) = range.end();
                if at.row().get() >= end_row
                    || (at.row().get() + 1 == end_row && at.column().get() >= end_column)
                {
                    return None;
                }
                if range.contains(at) {
                    return cells.next().map(|(at, cell, _)| (at, cell));
                }
                cells.offsets.advance(payload, cells.data);
                cells.next += 1;
            }
            None
        })
    }
}

pub(crate) struct Records<'a> {
    values: Values<'a>,
    layout: Layout,
    max_shared: Option<usize>,
    pub(crate) max_style: Option<u32>,
}

// A known dangling reference always needs the repairing parser. Inspect
// only the final cell, without loading a table just for this probe.
fn trailing_stale_string(tail: &[u8], count: usize) -> bool {
    const SHARED: &[u8] = br#" t="s"><v>"#;
    let Some(end) = tail.strip_suffix(b"</v></c></row>") else {
        return false;
    };
    let Some(start) = memchr::memmem::rfind(end, SHARED) else {
        return false;
    };
    std::str::from_utf8(&end[start + SHARED.len()..])
        .ok()
        .and_then(|digits| digits.parse::<usize>().ok())
        .is_some_and(|index| index >= count)
}

impl<'a> Records<'a> {
    pub(crate) fn scan(xml: &'a [u8], known_strings: Option<usize>) -> Option<Self> {
        if xml.len() < 16 * 1024 || xml.len() > crate::raw::web::MAX_XML_BYTES {
            return None;
        }
        let (envelope, layout) = if let Some(envelope) = Envelope::read(xml) {
            let layout = Store::from_unsorted(
                Vec::new(),
                Vec::new(),
                Box::new([]),
                None,
                Vec::new(),
                envelope.dimension,
            )
            .ok()?;
            (envelope, layout)
        } else {
            // Producer metadata is checked independently of the row body.
            // Leave namespace rewriting and extension capture to the codec.
            // Formula attributes and explicit row heights both require the
            // full codec. Decline before parsing a potentially large header.
            if memchr::memmem::find(xml, b"<f ").is_some()
                || memchr::memmem::find(xml, b" ht=").is_some()
            {
                return None;
            }
            let layout = metadata::layout(xml, |outer| {
                !outer.contains(&b'&')
                    && memchr::memmem::find(outer, b"markup-compatibility").is_none()
                    && memchr::memmem::find(outer, b"dyDescent").is_none()
            })?;
            (layout.envelope, layout.store)
        };
        // Catch a trailing error, string result or shared formula before
        // allocating records. Bound the probe on ordinary large sheets. The
        // delimiters cannot occur inside literal text admitted by scan_row.
        let tail = &envelope.rows[envelope.rows.len().saturating_sub(4096)..];
        if memchr::memmem::find(tail, br#" t="e">"#).is_some()
            || memchr::memmem::find(tail, br#" t="str">"#).is_some()
            || memchr::memmem::find(tail, b"<f ").is_some()
            || known_strings.is_some_and(|count| trailing_stale_string(tail, count))
        {
            return None;
        }
        let mut max_style = layout
            .column_entries()
            .iter()
            .filter_map(|c| c.properties.style)
            .max();
        let mut max_shared = None;
        let mut values = Values::default();
        let mut styles = Vec::new();
        let mut rows = Vec::new();
        scan::<true>(
            &envelope,
            |address, scalar, style| {
                max_style = max_style.max(style);
                if let Scalar::Shared(index) = scalar {
                    max_shared = max_shared.max(Some(index));
                }
                if let Some(style) = style {
                    styles.try_reserve(1).ok()?;
                    styles.push((u32::try_from(values.data.records.len()).ok()?, style));
                }
                values.push(address, scalar)
            },
            |row, _, _| {
                rows.try_reserve(1).ok()?;
                rows.push(row);
                Some(())
            },
        )?;
        Some(Self {
            values,
            layout: Layout {
                styles,
                rows,
                store: layout,
            },
            max_shared,
            max_style,
        })
    }

    pub(crate) fn needs_date_validation(&self) -> bool {
        !self.values.dates.is_empty()
    }

    pub(crate) fn needs_strings(&self) -> bool {
        self.max_shared.is_some()
    }

    pub(crate) fn resolved(&self, strings: &[Text]) -> bool {
        self.max_shared.is_none_or(|index| index < strings.len())
    }

    pub(crate) fn into_snapshot(self, strings: &[Text]) -> Option<Snapshot> {
        self.resolved(strings).then_some(())?;
        Some(Snapshot {
            data: self.values.resolve()?,
            layout: self.layout,
        })
    }

    pub(crate) fn into_store(self, strings: &[Text]) -> Option<Store> {
        self.into_snapshot(strings)?.store(strings).ok()
    }
}

impl Layout {
    fn materialize(&self, values: Cells<'_>) -> Result<Store> {
        let mut rows = Vec::new();
        rows.try_reserve_exact(self.rows.len())
            .map_err(|e| allocation("worksheet rows", e))?;
        for &row in &self.rows {
            rows.push(row::Stored::new(
                row,
                row::Properties {
                    height: None,
                    descent: None,
                    style: None,
                    outline: Outline::NONE,
                    flags: row::Flags::empty(),
                },
            ));
        }
        let mut styles = self.styles.iter().copied().peekable();
        let mut cells = Vec::new();
        cells
            .try_reserve_exact(values.data.records.len())
            .map_err(|e| allocation("worksheet cells", e))?;
        for (i, (address, cell, shared_string)) in values.enumerate() {
            let style = styles.next_if(|&(at, _)| at as usize == i).map(|(_, s)| s);
            cells.push(Stored {
                address,
                cell,
                style,
                shared_string,
                inline_rich: false,
                formula_range: None,
                shared_formula: None,
                cell_metadata: None,
                value_metadata: None,
            });
        }
        Store::from_unsorted(
            cells,
            rows,
            self.store.column_entries().into(),
            self.store.defaults().cloned(),
            self.store.merge_ranges().into(),
            self.store.extents().declared(),
        )
    }
}

#[cfg(test)]
mod tests {
    use super::*;
    use crate::raw::worksheet::{Repairs, parse_with_repairs, scalar::RowIndex};
    use std::fmt::Write as _;

    fn mixed(extra: &str, producer: bool) -> String {
        let mut xml = String::from(
            r#"<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">"#,
        );
        if producer {
            xml.push_str(r#"<dimension ref="A1:H200"/><sheetFormatPr defaultRowHeight="15"/><cols><col min="2" max="3" width="10" style="1"/></cols>"#);
        }
        xml.push_str("<sheetData>");
        for i in 1..=100 {
            write!(xml, r#"<row r="{i}" spans="1:8"><c r="A{i}" t="s"><v>1</v></c><c r="B{i}" s="2"><v>00123</v></c><c r="C{i}"><f>SUM(B{i}:B{i})</f><v>1.23E2</v></c><c r="D{i}" t="inlineStr"><is><t>東京_1</t></is></c><c r="E{i}" t="b"><v>0</v></c><c r="F{i}"/><c r="G{i}" s="1"></c><c r="H{i}" t="d"><v>2024-02-29</v></c></row>"#).unwrap();
        }
        xml.push_str(extra);
        xml.push_str("</sheetData>");
        if producer {
            xml.push_str(r#"<mergeCells count="1"><mergeCell ref="F3:G3"/></mergeCells>"#);
        }
        xml.push_str("</worksheet>");
        xml
    }

    #[test]
    fn mixed_cells_and_grid_match_the_full_codec() {
        let strings = [Text::from("zero"), Text::from("one")];
        for producer in [false, true] {
            let xml = mixed("", producer);
            let reference =
                parse_with_repairs(xml.as_bytes(), || Ok(Some(&strings)), Repairs::Apply).unwrap();
            let scan = Records::scan(xml.as_bytes(), None).unwrap();
            assert_eq!(scan.max_style, Some(2));
            assert!(!scan.resolved(&strings[..1]));
            let cells: Vec<_> = scan
                .into_snapshot(&strings)
                .unwrap()
                .cells(&strings)
                .collect();
            assert!(
                reference
                    .cells(Rect::ALL)
                    .eq(cells.iter().map(|(at, cell, _)| (*at, cell)))
            );
            let store = Records::scan(xml.as_bytes(), None)
                .unwrap()
                .into_store(&strings)
                .unwrap();
            assert_eq!(format!("{store:?}"), format!("{reference:?}"));
            assert!(RowIndex::build_checked(xml.as_bytes(), |_, _| true).is_none());
        }
    }

    #[test]
    fn positional_seeks_across_runs_preserve_payloads_and_grid_metadata() {
        let strings = [Text::from("zero"), Text::from("one")];
        let xml = mixed("", true);
        let snapshot = Records::scan(xml.as_bytes(), None)
            .unwrap()
            .into_snapshot(&strings)
            .unwrap()
            .indexed()
            .unwrap();
        let grid =
            parse_with_repairs(xml.as_bytes(), || Ok(Some(&strings)), Repairs::Apply).unwrap();
        assert_eq!(snapshot.extent, grid.extents().stored());
        for (at, cell) in grid.cells(Rect::ALL) {
            let mut selected = snapshot.selected(Rect::single(at), &strings);
            assert_eq!(selected.next(), Some((at, cell.clone())));
            assert!(selected.next().is_none());
            assert_eq!(snapshot.covered(at), grid.view(at).merge());
        }
        for area in ["B3:G94", "A8:A9", "H1:XFD100", "I100:XFD101", "A101:XFD101"] {
            let range = Rect::from_a1(area).unwrap();
            assert!(
                snapshot
                    .selected(range, &strings)
                    .eq(grid.cells(range).map(|(at, c)| (at, c.clone())))
            );
        }
        let promoted = snapshot.snapshot.store(&strings).unwrap();
        assert_eq!(format!("{promoted:?}"), format!("{grid:?}"));
    }

    #[test]
    fn projection_validates_all_dependencies_before_iteration() {
        let xml = mixed("", false);
        let read = || Records::scan(xml.as_bytes(), None).unwrap();
        let strings = [Text::from("zero"), Text::from("one")];
        assert!(read().into_snapshot(&strings[..1]).is_none());
        let mut invalid = xml.clone();
        let start = invalid.rfind("2024-02-29").unwrap();
        invalid.replace_range(start..start + 10, "2023-02-29");
        assert!(
            Records::scan(invalid.as_bytes(), None)
                .unwrap()
                .into_snapshot(&strings)
                .is_none()
        );

        let snapshot = read().into_snapshot(&strings).unwrap();
        let mut cells = snapshot.cells(&strings);
        let first = cells.next().unwrap();
        assert_eq!(first.2, Some(1));
        assert_eq!(
            cells.nth(798).unwrap().1,
            Cell::Value(Value::Date(Date::new("2024-02-29").unwrap()))
        );
        assert!(cells.next().is_none());
    }

    #[test]
    fn trailing_shared_string_probe_uses_only_known_bounds() {
        let xml = mixed(
            r#"<row r="101"><c r="A101" t="s"><v>002</v></c></row>"#,
            false,
        );
        for count in [Some(0), Some(2)] {
            assert!(Records::scan(xml.as_bytes(), count).is_none());
        }
        for count in [None, Some(3)] {
            assert!(Records::scan(xml.as_bytes(), count).is_some());
        }
    }

    #[test]
    fn late_irregularities_leave_the_whole_sheet_to_the_codec() {
        for last in [
            r#"<c r="A101" t="e"><v>#N/A</v></c>"#,
            r#"<c r="A101" t="str"><v>text</v></c>"#,
            r#"<c r="A101"><f>=1</f><v>1</v></c>"#,
            r#"<c r="A101"><f></f><v>1</v></c>"#,
            r#"<c r="A101"><f t="shared" si="0">1</f><v>1</v></c>"#,
            r#"<c r="A101"><f>1&amp;2</f><v>1</v></c>"#,
            r#"<c r="A101"><f>1</f><v>NaN</v></c>"#,
            r#"<c r="A101" xmlns="foreign"><v>1</v></c>"#,
            r#"<c r="A101"/><c r="A101"/>"#,
            r#"<c r="B102"/>"#,
        ] {
            let xml = mixed(&format!(r#"<row r="101">{last}</row>"#), false);
            assert!(Records::scan(xml.as_bytes(), None).is_none(), "{last}");
        }
    }
}
