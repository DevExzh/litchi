//! Column captions that follow the header cells of a worksheet's tables.
//!
//! [MS-XLSB] 2.4.101: a visible header cell holds the caption of its column
//! as text. A write to such a cell therefore stores text and renames the
//! column in the same commit.

use super::super::{Code, Commit, Error, Result, Xlsb, authored, error, xlsb};
use super::{CellValue, List, Type, unavailable};
use crate::format::xlsb::{
    node::{Grid, display_text},
    owner::SheetHandle,
    projection,
};
use litchi_core::sheet::WorkbookTrait as _;
use std::collections::HashMap;
use xlsb::cell_values::{Reference, Scalar};

/// The text `value` shows in the format of `cell`.
pub(super) fn display(
    book: &xlsb::Workbook,
    cell: Option<&xlsb::Cell>,
    value: &CellValue,
) -> String {
    let format = cell.and_then(|cell| book.style_for_cell(cell));
    let code = format.map_or("General", |xf| {
        crate::view::sheet::display::xlsb(xf.num_fmt_id, book.styles().get_num_fmt(xf.num_fmt_id))
    });
    litchi_sheet::number_format::display(value, code, book.is_1904_date_system()).to_string()
}

struct Header {
    index: usize,
    list: List,
    changed: bool,
    /// How often each caption occurs, in lower case. Filled on the first edit.
    names: HashMap<String, usize>,
    repeated: usize,
}

impl Header {
    fn count(&mut self, name: &str, add: bool) {
        let count = self.names.entry(name.to_lowercase()).or_default();
        if add {
            self.repeated += usize::from(*count > 0);
            *count += 1;
        } else {
            *count -= 1;
            self.repeated -= usize::from(*count > 0);
        }
    }
}

/// A staged caption: table, column and the previous text.
pub(in crate::format::xlsb) struct Renamed(usize, usize, String);

/// The tables of one worksheet that show their header row.
pub(in crate::format::xlsb) struct Headers {
    sheet: usize,
    tables: Vec<Header>,
    /// The workbook that supplies number formats, once a number needs one.
    book: Option<xlsb::Package>,
}

impl Headers {
    /// `None` for a worksheet without tables, before reading anything.
    pub(in crate::format::xlsb) fn read(file: &Xlsb, sheet: usize) -> Result<Option<Self>> {
        let Some(handle) = SheetHandle::at(file, sheet)?.filter(SheetHandle::has_tables) else {
            return Ok(None);
        };
        let tables = handle
            .tables()?
            .into_iter()
            .enumerate()
            .filter(|(_, list)| list.header_row_count == 1)
            .map(|(index, list)| Header {
                index,
                list,
                changed: false,
                names: HashMap::new(),
                repeated: 0,
            })
            .collect();
        Ok(Some(Self {
            sheet,
            tables,
            book: None,
        }))
    }

    fn find(&self, at: Reference) -> Option<(usize, usize)> {
        self.tables.iter().enumerate().find_map(|(i, t)| {
            let r = t.list.range;
            (r.first_row == at.row() && (r.first_column..=r.last_column).contains(&at.column()))
                .then(|| (i, (at.column() - r.first_column) as usize))
        })
    }

    pub(in crate::format::xlsb) fn holds(&self, at: Reference) -> bool {
        self.find(at).is_some()
    }

    /// Take the value written to `at`. In a header cell it becomes text and
    /// the caption of its column; `None` stands for a formula. `code` is a
    /// number format assigned together with the value.
    ///
    /// Repeated captions are left to [`Self::check`], so that one command can
    /// exchange two of them.
    pub(in crate::format::xlsb) fn take(
        &mut self,
        file: &Xlsb,
        at: Reference,
        value: Option<&mut Scalar>,
        code: Option<&str>,
        key: Option<&str>,
    ) -> Result<Option<Renamed>> {
        let Some((i, c)) = self.find(at) else {
            return Ok(None);
        };
        let Some(value) = value else {
            return Err(refused(
                key,
                "a table header cell holds text, not a formula",
            ));
        };
        let shown = match value {
            Scalar::Text(text) => {
                let text = std::mem::take(text);
                *value = Scalar::Text(text.clone());
                text
            },
            Scalar::Blank => String::new(),
            Scalar::Number(_) | Scalar::Boolean(_) => {
                let cell = match value {
                    Scalar::Boolean(b) => CellValue::Bool(*b),
                    Scalar::Number(n) => CellValue::Float(*n),
                    _ => CellValue::Empty,
                };
                let base = match &mut self.book {
                    Some(base) => base,
                    slot => slot.insert(xlsb::Package::clone(&*file.editor_for_write()?)),
                };
                let book = projection(base)?;
                let text = match code {
                    Some(code) => litchi_sheet::number_format::display(
                        &cell,
                        code,
                        book.is_1904_date_system(),
                    )
                    .to_string(),
                    None => {
                        let grid = book.grid(self.sheet)?;
                        let old = grid
                            .as_ref()
                            .and_then(|g| g.worksheet().get_cell(at.row(), at.column()));
                        display(book, old, &cell)
                    },
                };
                *value = Scalar::Text(text.clone());
                text
            },
        };
        let header = &mut self.tables[i];
        let column = header
            .list
            .columns
            .get(c)
            .ok_or_else(|| error(Code::CorruptFile, "a table column is missing"))?;
        let old = column.caption.as_ref().or(column.name.as_ref());
        if old == Some(&shown) {
            return Ok(None);
        }
        if shown.is_empty() || shown.encode_utf16().count() > 255 || shown.contains('\0') {
            return Err(refused(
                key,
                "a table header cell needs a text of 1 to 255 characters",
            ));
        }
        if header.list.table_type != Type::Range {
            return Err(refused(key, "cannot rename mapped or query table columns"));
        }
        if header.names.is_empty() {
            let names: Vec<_> = super::names(&header.list).map(str::to_owned).collect();
            for name in names {
                header.count(&name, true);
            }
        }
        Ok(Some(self.rename(Renamed(i, c, shown))))
    }

    /// Set a caption and return the one it replaces.
    pub(in crate::format::xlsb) fn rename(&mut self, new: Renamed) -> Renamed {
        let Renamed(i, c, name) = new;
        let header = &mut self.tables[i];
        header.changed = true;
        header.count(&name, true);
        let column = &mut header.list.columns[c];
        // A plain worksheet table must not carry a separate field name.
        let field = column.name.take();
        let old = column.caption.replace(name).or(field).unwrap_or_default();
        header.count(&old, false);
        Renamed(i, c, old)
    }

    /// Refuse repeated captions.
    pub(in crate::format::xlsb) fn check(&self, key: Option<&str>) -> Result<()> {
        if self.tables.iter().any(|t| t.repeated > 0) {
            return Err(refused(key, "another column of the table has this name"));
        }
        Ok(())
    }

    /// Add the new captions to a commit that wrote the header cells.
    pub(in crate::format::xlsb) fn finish(
        self,
        file: &Xlsb,
        commit: Commit,
        maximum: usize,
    ) -> Result<Commit> {
        if !self.tables.iter().any(|t| t.changed) {
            return Ok(commit);
        }
        let prior = commit.snapshot_bytes();
        let middle = commit.into_file();
        let mut edit = middle
            .editor_for_write()?
            .edit_worksheet_settings_with_options(
                xlsb::sheet::settings::EditOptions::default().max_snapshot_bytes(maximum),
            )?;
        for table in self.tables.iter().filter(|t| t.changed) {
            edit.set_table_labels(self.sheet, table.index, &table.list)
                .map_err(authored)?;
        }
        let last = middle.publish(edit.commit().map_err(authored)?, 1, maximum)?;
        file.combine_within(prior, last, maximum)
    }

    /// Follow an edit that already stored text in `at`.
    pub(in crate::format::xlsb) fn follow(
        file: &Xlsb,
        commit: Commit,
        (sheet, at): (usize, Reference),
        key: &str,
        maximum: usize,
    ) -> Result<Commit> {
        let Some(mut headers) = Self::read(file, sheet)?.filter(|h| h.holds(at)) else {
            return Ok(commit);
        };
        let text = SheetHandle::at(commit.file(), sheet)?
            .map(|handle| {
                let grid = Grid::from_handle(&handle)?;
                let cell = grid.record((at.row(), at.column()))?;
                Ok::<_, Error>(cell.map(|cell| display_text(cell).into_owned()))
            })
            .transpose()?
            .flatten()
            .unwrap_or_default();
        headers.take(file, at, Some(&mut Scalar::Text(text)), None, Some(key))?;
        headers.check(Some(key))?;
        headers.finish(file, commit, maximum)
    }
}

fn refused(key: Option<&str>, message: &'static str) -> Error {
    match key {
        Some(key) => unavailable(key, message),
        None => error(Code::UnsupportedProperty, message),
    }
}
