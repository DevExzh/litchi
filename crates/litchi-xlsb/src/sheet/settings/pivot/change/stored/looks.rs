//! The formats and captions that the saved cells of a report show.
use crate::{
    Workbook,
    package::{error::Result, styles_table::StylesTable},
};
use litchi_core::{
    binary::read_u32_le_at,
    sheet::{Cell as _, CellValue},
};
use litchi_ooxml_common::excel_key;
use litchi_sheet::{
    Rect,
    pivot::{
        Layout, PivotTable,
        keep::{Keep, Label},
    },
};

/// Reads the cells while the records of the view tell what they hold.
pub(super) struct Looks<'a> {
    grid: &'a crate::sheet::Grid,
    styles: &'a StylesTable,
    table: &'a PivotTable,
    area: Rect,
    /// The first row and column of the values within the table.
    data: [u32; 2],
    /// The row of the next line, while the lines are those of the rows.
    line: Option<u32>,
    /// The last line of the rows is the grand total.
    total: bool,
    labels: Vec<Option<Label>>,
}

impl<'a> Looks<'a> {
    pub(super) fn new(
        book: &'a Workbook,
        grid: &'a crate::sheet::Grid,
        table: &'a PivotTable,
    ) -> Result<Self> {
        let mut labels = Vec::new();
        labels.resize_with(table.row_fields.len(), || None);
        Ok(Self {
            grid,
            styles: book.styles(),
            table,
            area: Rect::from_a1(&table.location_ref)?,
            data: [1, 0],
            line: None,
            total: false,
            labels,
        })
    }

    /// The format of a cell and its number format, unless somebody gave the
    /// cell a font, fill or border.
    #[inline(never)]
    fn style(&self, row: u32, column: u32) -> Option<(u32, u32)> {
        let start = self.area.start();
        let at = (start.row().get() + row, start.column().get() + column);
        let id = self.grid.cell_at(at).ok()??.style_id();
        let f = self.styles.get_cell_format(id as usize)?;
        (f.font_id == 0 && f.fill_id == 0 && f.border_id == 0).then_some((id, f.num_fmt_id))
    }

    #[inline(never)]
    fn text(&self, row: u32, column: u32) -> Option<String> {
        let start = self.area.start();
        let at = (start.row().get() + row, start.column().get() + column);
        let CellValue::String(text) = self.grid.cell_at(at).ok()??.value() else {
            return None;
        };
        Some(text.clone())
    }

    pub(super) fn location(&mut self, b: &[u8]) -> Result<()> {
        let start = self.area.start();
        let row = read_u32_le_at(b, 20)?.saturating_sub(start.row().get());
        let column = read_u32_le_at(b, 24)?.saturating_sub(start.column().get());
        self.data = [row.max(1), column];
        Ok(())
    }

    /// Whether the lines that follow are those of the rows.
    pub(super) fn rows(&mut self, on: bool) {
        self.line = on.then_some(self.data[0]);
    }

    /// Each level of the row labels has a format, such as its indentation.
    pub(super) fn line(&mut self, b: &[u8]) -> Result<()> {
        let Some(row) = self.line else {
            return Ok(());
        };
        self.line = Some(row + 1);
        let kind = read_u32_le_at(b, 0)?;
        let first = (kind & 0xffff) as usize;
        let count = read_u32_le_at(b, 4)? as usize;
        self.total = kind >> 16 == 13;
        if kind >> 16 != 0 {
            return Ok(());
        }
        for level in first..first.saturating_add(count).min(self.labels.len()) {
            // A compact report has all levels in one column.
            let column = (level as u32).min(self.data[1].saturating_sub(1));
            let Some((style, number)) = self.style(row, column) else {
                continue;
            };
            let plain = number == 0;
            match &mut self.labels[level] {
                None => {
                    self.labels[level] = Some(Label {
                        style,
                        field: excel_key(&self.table.row_fields[level].field_name),
                        plain,
                    });
                },
                Some(label) if label.style != style => {
                    // The labels differ, so that a number format is that of
                    // single ones. Later formats have higher numbers.
                    label.field = Box::default();
                    if plain && (!label.plain || style < label.style) {
                        (label.style, label.plain) = (style, plain);
                    }
                },
                Some(_) => {},
            }
        }
        Ok(())
    }

    /// Complete what a rebuilt report keeps. The result is the caption of the
    /// grand total, which Excel saves in the language of the user.
    #[inline(never)]
    pub(super) fn finish(mut self, layout: Option<Layout>, keep: &mut Keep) -> Option<String> {
        let table = self.table;
        let [dy, dx] = self.data;
        let height = self.area.rows();
        for (column, measure) in (dx..).zip(&mut keep.measures) {
            // Later columns repeat the format, and blanks may have none.
            measure.style = measure.number_format.and_then(|format| {
                (dy..height)
                    .filter_map(|row| self.style(row, column))
                    .find(|(_, number)| *number == format)
                    .map(|(style, _)| style)
            });
        }
        for label in &mut self.labels {
            label.take_if(|label| label.style == 0);
        }
        keep.labels = std::mem::take(&mut self.labels);

        let rows = !table.row_fields.is_empty();
        let cols = !table.column_fields.is_empty();
        let style = |looks: &Self, row, column, shown: bool| {
            looks
                .style(row, column)
                .filter(|(style, _)| shown && *style > 0)
                .map(|(style, _)| style)
        };
        keep.heads[0] = style(&self, dy - 1, 0, rows);
        keep.heads[1] = style(
            &self,
            0,
            dx,
            cols || (table.data_fields.len() > 1 && !keep.headless),
        );
        // Until a refresh, a report that has become compact shows field names
        // instead of the captions.
        let heading = |row, column, shown: bool| {
            self.text(row, column).filter(|text| {
                shown
                    && !keep.fields.contains_key(&excel_key(text))
                    && !keep
                        .fields
                        .values()
                        .any(|kept| kept.field.name.as_ref() == Some(text))
            })
        };
        let compact = layout == Some(Layout::Compact);
        let captions = [
            heading(dy - 1, 0, rows && compact),
            heading(0, dx, cols && compact),
        ];
        for (kept, shown) in [&mut keep.row_caption, &mut keep.col_caption]
            .into_iter()
            .zip(captions)
        {
            if shown.is_some() {
                *kept = shown;
            }
        }
        let total = self.text(height - 1, 0).filter(|_| rows && self.total);
        let filters = table.filter_fields.len() as u32;
        if filters > 0
            && let Some(top) = self.area.start().row().get().checked_sub(filters + 1)
            && let Ok(area) = Rect::at(
                top,
                self.area.start().column().get(),
                top + 1,
                self.area.end().1,
            )
        {
            self.area = area;
            keep.heads[2] = style(&self, 0, 0, true);
            keep.heads[3] = style(&self, 0, 1, true);
            keep.all = self.text(0, 1);
        }
        total
    }
}
