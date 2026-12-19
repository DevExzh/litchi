//! Check an entire sheet before resolving workbook dependencies. Keep the
//! lexical values together so iteration can release the XML before yielding
//! the first cell, without allocating an owned cell for every record.

use super::{Address, Envelope, Outline, Scalar, Store, Stored, Text, Value, metadata, row, scan};
use crate::cell::{Cell, Date, Number};
use crate::formula::{Cache, Formula, Kind};
use litchi_sheet::Row;

// The scanner bounds each lexical value to at most 32,767 bytes. Concatenate
// them in visit order so records need lengths but no pointers or offsets.
#[derive(Clone, Copy)]
enum Payload {
    Empty,
    Bool(bool),
    Number(u16),
    Text(u16),
    Date,
    Shared(u16),
    WideShared,
    Formula,
}

#[derive(Default)]
struct Buffers {
    records: Vec<(Address, Payload)>,
    text: String,
}

#[derive(Default)]
struct Values<'a> {
    buffers: Buffers,
    dates: Vec<&'a str>,
    // Keep the wide payloads separate so a number needs just its length.
    wide_shared: Vec<usize>,
    formulas: Vec<(u16, u16)>,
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
            Scalar::Number(n) => Payload::Number(append(&mut self.buffers.text, n)?),
            Scalar::Text(t) => Payload::Text(append(&mut self.buffers.text, t)?),
            Scalar::Date(t) => {
                self.dates.try_reserve(1).ok()?;
                self.dates.push(t);
                Payload::Date
            },
            Scalar::Shared(index) => match u16::try_from(index) {
                Ok(index) => Payload::Shared(index),
                Err(_) => {
                    self.wide_shared.try_reserve(1).ok()?;
                    self.wide_shared.push(index);
                    Payload::WideShared
                },
            },
            Scalar::Formula { expression, cached } => {
                self.formulas.try_reserve(1).ok()?;
                self.formulas.push((
                    append(&mut self.buffers.text, expression)?,
                    append(&mut self.buffers.text, cached)?,
                ));
                Payload::Formula
            },
        };
        self.buffers.records.try_reserve(1).ok()?;
        self.buffers.records.push((at, payload));
        Some(())
    }

    fn resolve(self, strings: &[Text]) -> Option<Cells<'_>> {
        // Dates are the only scalars still needing lexical validation. Do it
        // after resolving dependencies, before publishing any cells.
        let mut dates = Vec::new();
        dates.try_reserve_exact(self.dates.len()).ok()?;
        for date in self.dates {
            dates.push(Date::new(date).ok()?);
        }
        Some(Cells {
            buffers: self.buffers,
            position: 0,
            offset: 0,
            dates: dates.into_iter(),
            wide_shared: self.wide_shared.into_iter(),
            formulas: self.formulas.into_iter(),
            strings,
        })
    }
}

pub(crate) struct Cells<'a> {
    buffers: Buffers,
    position: usize,
    offset: usize,
    dates: std::vec::IntoIter<Date>,
    wide_shared: std::vec::IntoIter<usize>,
    formulas: std::vec::IntoIter<(u16, u16)>,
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
impl Drop for Buffers {
    fn drop(&mut self) {
        release_buffer(&mut self.records);
        release_buffer(&mut std::mem::take(&mut self.text).into_bytes());
    }
}

impl Cells<'_> {
    fn take_text(&mut self, len: u16) -> &str {
        let start = self.offset;
        self.offset += usize::from(len);
        &self.buffers.text[start..self.offset]
    }
}

impl Iterator for Cells<'_> {
    type Item = (Address, Cell, Option<usize>);

    fn next(&mut self) -> Option<Self::Item> {
        let &(at, payload) = self.buffers.records.get(self.position)?;
        self.position += 1;
        let mut shared = None;
        let cell = match payload {
            Payload::Empty => Cell::Empty,
            Payload::Bool(b) => Cell::Value(Value::Bool(b)),
            Payload::Number(len) => {
                Cell::Value(Value::Number(Number::from_validated(self.take_text(len))))
            },
            Payload::Text(len) => Cell::Value(Value::text(self.take_text(len))),
            Payload::Date => Cell::Value(Value::Date(
                self.dates
                    .next()
                    .expect("one validated date per date record"),
            )),
            Payload::Shared(index) => {
                let index = usize::from(index);
                shared = Some(index);
                Cell::Value(Value::Text(self.strings[index].clone()))
            },
            Payload::WideShared => {
                let index = self
                    .wide_shared
                    .next()
                    .expect("one index per wide shared string record");
                shared = Some(index);
                Cell::Value(Value::Text(self.strings[index].clone()))
            },
            Payload::Formula => {
                let (expression, cached) = self
                    .formulas
                    .next()
                    .expect("one length pair per formula record");
                Cell::Formula(Formula::parsed(
                    self.take_text(expression).to_owned(),
                    Kind::Scalar,
                    Some(Cache::stored(Value::Number(Number::from_validated(
                        self.take_text(cached),
                    )))),
                ))
            },
        };
        Some((at, cell, shared))
    }
}

pub(crate) struct Records<'a> {
    values: Values<'a>,
    styles: Vec<(u32, u32)>,
    rows: Vec<Row>,
    layout: Store,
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
                    styles.push((u32::try_from(values.buffers.records.len()).ok()?, style));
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
            styles,
            rows,
            layout,
            max_shared,
            max_style,
        })
    }

    pub(crate) fn needs_strings(&self) -> bool {
        self.max_shared.is_some()
    }

    pub(crate) fn resolved(&self, strings: &[Text]) -> bool {
        self.max_shared.is_none_or(|index| index < strings.len())
    }

    pub(crate) fn into_cells(self, strings: &[Text]) -> Option<Cells<'_>> {
        self.resolved(strings).then_some(())?;
        self.values.resolve(strings)
    }

    pub(crate) fn into_store(self, strings: &[Text]) -> Option<Store> {
        self.resolved(strings).then_some(())?;
        let mut rows = Vec::new();
        rows.try_reserve_exact(self.rows.len()).ok()?;
        for row in self.rows {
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
        let values = self.values.resolve(strings)?;
        let mut styles = self.styles.into_iter().peekable();
        let mut cells = Vec::new();
        cells.try_reserve_exact(values.buffers.records.len()).ok()?;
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
            self.layout.column_entries().into(),
            self.layout.defaults().cloned(),
            self.layout.merge_ranges().into(),
            self.layout.extents().declared(),
        )
        .ok()
    }
}

#[cfg(test)]
mod tests {
    use super::*;
    use crate::raw::worksheet::{Repairs, parse_with_repairs, scalar::RowIndex};
    use litchi_sheet::Rect;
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
            let cells: Vec<_> = scan.into_cells(&strings).unwrap().collect();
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
    fn projection_validates_all_dependencies_before_iteration() {
        let xml = mixed("", false);
        let read = || Records::scan(xml.as_bytes(), None).unwrap();
        let strings = [Text::from("zero"), Text::from("one")];
        assert!(read().into_cells(&strings[..1]).is_none());
        let mut invalid = xml.clone();
        let start = invalid.rfind("2024-02-29").unwrap();
        invalid.replace_range(start..start + 10, "2023-02-29");
        assert!(
            Records::scan(invalid.as_bytes(), None)
                .unwrap()
                .into_cells(&strings)
                .is_none()
        );

        let mut cells = read().into_cells(&strings).unwrap();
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
