//! ODS cell content and style projection for batch replay.
use super::{CellValue, Format, Item, Node, Result, cell_type};

impl<'f> Node<'f> {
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
