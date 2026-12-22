//! The same one-grid-per-table mapping as the Numbers workbook view.

use std::fmt::Write;

use litchi_markdown::escape;
use litchi_numbers::Package;
use litchi_numbers::sheet::drawable::{Kind, plain_text};

use super::{Book, byte_limit};
use crate::format::iwork::LeafError;
use crate::view::sheet::numbers::Catalog;
use crate::{Code, Error, Result};

pub(super) fn render(package: &Package, catalog: &Catalog, book: &mut Book<'_>) -> Result<()> {
    let mut names = catalog.names().iter();
    let mut next_name = || {
        names
            .next()
            .ok_or_else(|| Error::new(Code::InternalError, "missing Numbers worksheet name"))
    };
    for (sheet_index, sheet) in package.sheets().iter().enumerate() {
        if sheet.table_count() == 0 {
            book.heading(next_name()?, false)?;
        }
        for (table_index, table) in sheet.tables().enumerate() {
            let heading = next_name()?;
            book.heading(heading, false)?;
            // A multi-table worksheet already includes the table name.
            if sheet.table_count() == 1
                && table.name() != heading
                && !table.name().trim().is_empty()
                && package
                    .table_title_settings(sheet_index, table_index)
                    .map_err(LeafError::NumbersTableTitle)?
                    .is_visible()
            {
                let title = escape::heading(
                    escape::trim_block_breaks(table.name()),
                    book.options.line_break_style,
                );
                write!(book.out, "## {title}\n\n").map_err(byte_limit)?;
            }
            let mut grid = book.grid();
            for cell in table.iter_cells() {
                let at = cell.position();
                grid.cell(at.row(), at.column(), cell.display_value())?;
            }
            let merges = package
                .table_merges(sheet_index, table_index)
                .map_err(LeafError::NumbersTableMerges)?;
            for region in merges {
                let end = region.end();
                grid.merge(region.row(), region.column(), end.row(), end.column())?;
            }
            book.table(grid)?;
        }
        // A sheet's drawings belong to its canvas, including on a sheet
        // without any table. Emit them only once, after its last grid.
        let drawings = package
            .sheet_drawable_list(sheet_index)
            .map_err(LeafError::NumbersDrawables)?;
        for drawing in drawings.iter() {
            match drawing.kind() {
                Kind::Chart => book.placeholder("Chart")?,
                Kind::Image => {
                    let bytes = book.images.and_then(|_| {
                        package
                            .sheet_drawable_media(sheet_index, drawing.selector())
                            .ok()
                    });
                    book.picture("", bytes.unwrap_or_default(), "")?;
                },
                Kind::Movie => book.placeholder("Movie")?,
                Kind::Audio => book.placeholder("Audio")?,
                Kind::TextBox | Kind::Shape => {
                    let text =
                        match package.sheet_drawable_plain_text(sheet_index, drawing.selector()) {
                            Ok(text) => text,
                            Err(plain_text::Error::Refused(plain_text::Refusal::NoText {
                                ..
                            })) => continue,
                            Err(error) => return Err(LeafError::NumbersDrawableText(error).into()),
                        };
                    if !text.trim().is_empty() {
                        let shown = escape::paragraph(&text, book.options.line_break_style);
                        write!(book.out, "{shown}\n\n").map_err(byte_limit)?;
                    }
                },
                _ => {},
            }
        }
    }
    Ok(())
}
