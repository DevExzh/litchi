//! Check an entire sheet before resolving workbook dependencies. Borrow
//! lexical values for the check so a late decline leaves no partial grid.

use super::{Address, Envelope, Outline, Scalar, Store, Stored, Text, Value, metadata, row, scan};
use crate::cell::{Cell, Date, Number};
use crate::formula::{Cache, Formula, Kind};
use crate::workbook::source::SourceCell;

pub(crate) struct Records<'a> {
    cells: Vec<(Address, Scalar<'a>, Option<u32>)>,
    rows: Vec<row::Stored>,
    layout: Store,
    max_shared: Option<usize>,
    pub(crate) max_style: Option<u32>,
}

impl<'a> Records<'a> {
    pub(crate) fn scan(xml: &'a [u8]) -> Option<Self> {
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
        {
            return None;
        }
        let mut max_style = layout
            .column_entries()
            .iter()
            .filter_map(|c| c.properties.style)
            .max();
        let mut max_shared = None;
        let mut cells = Vec::new();
        let mut rows = Vec::new();
        scan::<true>(
            &envelope,
            |address, scalar, style| {
                max_style = max_style.max(style);
                if let Scalar::Shared(index) = scalar {
                    max_shared = max_shared.max(Some(index));
                }
                cells.try_reserve(1).ok()?;
                cells.push((address, scalar, style));
                Some(())
            },
            |row, _, _| {
                rows.try_reserve(1).ok()?;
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
                Some(())
            },
        )?;
        Some(Self {
            cells,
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

    pub(crate) fn into_cells(self, strings: &[Text]) -> Option<Vec<SourceCell>> {
        let mut cells = Vec::new();
        cells.try_reserve_exact(self.cells.len()).ok()?;
        for (address, value, _) in self.cells {
            cells.push(SourceCell {
                address,
                cell: value.cell(strings)?,
            });
        }
        Some(cells)
    }

    pub(crate) fn into_store(self, strings: &[Text]) -> Option<Store> {
        let mut cells = Vec::new();
        cells.try_reserve_exact(self.cells.len()).ok()?;
        for (address, value, style) in self.cells {
            let shared_string = match value {
                Scalar::Shared(index) => Some(index),
                _ => None,
            };
            cells.push(Stored {
                address,
                cell: value.cell(strings)?,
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
            self.rows,
            self.layout.column_entries().into(),
            self.layout.defaults().cloned(),
            self.layout.merge_ranges().into(),
            self.layout.extents().declared(),
        )
        .ok()
    }
}

impl Scalar<'_> {
    fn cell(self, strings: &[Text]) -> Option<Cell> {
        Some(match self {
            Self::Empty { .. } => Cell::Empty,
            Self::Number(n) => Cell::Value(Value::Number(Number::new(n).ok()?)),
            Self::Date(text) => Cell::Value(Value::Date(Date::new(text).ok()?)),
            Self::Bool(b) => Cell::Value(Value::Bool(b)),
            Self::Text(text) => Cell::Value(Value::text(text)),
            Self::Shared(index) => Cell::Value(Value::Text(strings.get(index)?.clone())),
            Self::Formula { expression, cached } => Cell::Formula(Formula::parsed(
                expression.to_owned(),
                Kind::Scalar,
                Some(Cache::stored(Value::Number(Number::new(cached).ok()?))),
            )),
        })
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
            let scan = Records::scan(xml.as_bytes()).unwrap();
            assert_eq!(scan.max_style, Some(2));
            assert!(!scan.resolved(&strings[..1]));
            let cells = scan.into_cells(&strings).unwrap();
            assert!(
                reference
                    .cells(Rect::ALL)
                    .eq(cells.iter().map(|c| (c.address, &c.cell)))
            );
            let store = Records::scan(xml.as_bytes())
                .unwrap()
                .into_store(&strings)
                .unwrap();
            assert_eq!(format!("{store:?}"), format!("{reference:?}"));
            assert!(RowIndex::build_checked(xml.as_bytes(), |_, _| true).is_none());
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
            assert!(Records::scan(xml.as_bytes()).is_none(), "{last}");
        }
    }
}
