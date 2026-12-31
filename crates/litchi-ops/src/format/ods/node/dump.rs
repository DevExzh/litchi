//! ODS cell content and style projection for batch replay.
use super::{CellValue, Format, Item, Merge, Node, Result, cell_type};

impl<'f> Node<'f> {
    pub(crate) fn omitted_sheet_properties(&self) -> Result<Option<&'static str>> {
        let mut features = false;
        let hidden = self
            .sheet()?
            .rows
            .iter()
            .flat_map(|row| &row.cells)
            .any(|cell| {
                features |= cell.has_hyperlinks() || matches!(cell.merge, Merge::Span { .. });
                cell.merge == Merge::Covered
                    && (!matches!(cell.value, CellValue::Empty)
                        || cell.formula.is_some()
                        || !cell.text.is_empty()
                        || cell.has_hyperlinks())
            });
        let drawings = self.file.layout_index().is_some_and(|idx| {
            let (pictures, shapes) = idx.drawing_counts(self.sheet_position() as usize);
            shapes || pictures != 0 && !self.file.standard_drawings()
        });
        Ok(match (self.dump_omits_layout()?, features, drawings) {
            (true, _, true) if hidden => Some(
                "ODS row and column layout, links, merged spans, hidden cell contents and drawings",
            ),
            (true, _, false) if hidden => {
                Some("ODS row and column layout, links, merged spans and hidden cell contents")
            },
            (false, _, true) if hidden => {
                Some("ODS links, merged spans, hidden cell contents and drawings")
            },
            (false, _, false) if hidden => Some("ODS links, merged spans and hidden cell contents"),
            (true, true, true) => {
                Some("ODS row and column layout, links, merged spans and drawings")
            },
            (true, false, true) => Some("ODS row and column layout and drawings"),
            (false, true, true) => Some("ODS links, merged spans and drawings"),
            (false, false, true) => Some("ODS drawings"),
            (true, true, false) => Some("ODS row and column layout, links and merged spans"),
            (true, false, false) => Some("ODS row and column layout"),
            (false, true, false) => Some("ODS links and merged spans"),
            (false, false, false) => None,
        })
    }

    pub(crate) fn dump_props(
        &self,
        omitted: &mut bool,
        number: &mut Option<&'static str>,
    ) -> Result<Format<'f>> {
        self.file
            .finish(|| self.project_props(Some((omitted, number)), true))
    }

    /// Only retype the display when it reproduces the stored scalar.
    pub(crate) fn dump_date(&self, text: &str) -> bool {
        use crate::format::workbook::date;
        let Item::Cell(item) = &self.item else {
            return false;
        };
        match item.cell.map(|c| &c.value) {
            Some(CellValue::Date(value)) => text == value && crate::import::date(text).is_some(),
            Some(CellValue::Time(value)) => {
                date::clock(text).is_some() && date::duration(text) == *value
            },
            _ => false,
        }
    }

    pub(crate) fn dump_content(&self) -> (Option<String>, Option<String>) {
        if let Item::Cell(item) = &self.item
            && let Some(cell) = item.cell
        {
            return (
                cell_type(&cell.value).map(str::to_owned),
                cell.formula.clone(),
            );
        }
        (None, None)
    }
}
