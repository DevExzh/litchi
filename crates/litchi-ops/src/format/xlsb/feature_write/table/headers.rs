//! Column captions that follow the header cells of a worksheet's tables.
//!
//! [MS-XLSB] 2.4.101: a visible header cell holds the caption of its column
//! as text. A write to such a cell therefore stores text and renames the
//! column in the same commit.

use super::super::{Code, Commit, Error, Result, Xlsb, authored, error, xlsb};
use super::{CellValue, List, Type, caption, is_name, unavailable};
use crate::format::xlsb::feature_write::FeatureEdit as _;
use crate::format::xlsb::{
    node::{Grid, display_text},
    owner::SheetHandle,
    projection,
};
use litchi_core::sheet::WorkbookTrait as _;
use std::collections::HashMap;
use xlsb::cell_values::{Reference, Scalar};
use xlsb::sheet::settings::{Edit, EditOptions};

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

/// Names compared without regard to case, with how often each occurs.
#[derive(Default)]
pub(super) struct Names(HashMap<String, usize>);

impl Names {
    #[inline(never)]
    pub(super) fn count(&mut self, name: &str) -> &mut usize {
        self.0.entry(name.to_lowercase()).or_default()
    }
}

/// Start an edit of worksheet settings and tables.
#[inline(never)]
pub(super) fn settings(base: &xlsb::Package, maximum: usize) -> Result<Edit> {
    Ok(base
        .edit_worksheet_settings_with_options(EditOptions::default().max_snapshot_bytes(maximum))?)
}

/// Change the tables of the workbook that a cell edit of `file` produced, and
/// join both changes into one commit. Without a cell edit, `source` is the
/// package of `file` itself.
pub(super) fn publish(
    file: &Xlsb,
    source: std::result::Result<Commit, &xlsb::Package>,
    maximum: usize,
    change: &mut dyn FnMut(&mut Edit) -> std::result::Result<(), xlsb::package::PackageError>,
) -> Result<Commit> {
    let mut prior = 0;
    let mut middle = None;
    let mut edit = match source {
        Ok(cells) => {
            prior = cells.snapshot_bytes();
            let file = middle.insert(cells.into_file());
            settings(&*file.editor_for_write()?, maximum)?
        },
        Err(base) => settings(base, maximum)?,
    };
    change(&mut edit).map_err(authored)?;
    let last = middle.as_ref().unwrap_or(file).publish_staged(
        edit.finish().map_err(authored),
        1,
        maximum,
    )?;
    file.combine_within(prior, last, maximum)
}

struct Header {
    index: usize,
    list: List,
    changed: bool,
    /// The captions; filled on the first edit.
    names: Option<Names>,
    repeated: usize,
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
                names: None,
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
            Scalar::Rich(runs) => runs.iter().map(|(text, _)| text.as_str()).collect(),
            Scalar::Number(_) | Scalar::Boolean(_) | Scalar::Error(_) => {
                let cell = match value {
                    Scalar::Boolean(b) => CellValue::Bool(*b),
                    Scalar::Number(n) => CellValue::Float(*n),
                    Scalar::Error(error) => CellValue::Error(error.as_str().to_owned()),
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
        if caption(column) == Some(&shown) {
            return Ok(None);
        }
        if !is_name(&shown) {
            return Err(refused(
                key,
                "a table header cell needs a text of 1 to 255 characters",
            ));
        }
        if header.list.table_type != Type::Range {
            return Err(refused(key, "cannot rename mapped or query table columns"));
        }
        if header.names.is_none() {
            let mut names = Names::default();
            for name in header.list.columns.iter().filter_map(caption) {
                *names.count(name) += 1;
            }
            header.names = Some(names);
        }
        Ok(Some(self.rename(Renamed(i, c, shown))))
    }

    /// Set a caption and return the one it replaces.
    pub(in crate::format::xlsb) fn rename(&mut self, new: Renamed) -> Renamed {
        let Renamed(i, c, name) = new;
        let header = &mut self.tables[i];
        header.changed = true;
        let column = &mut header.list.columns[c];
        // A plain worksheet table must not carry a separate field name.
        let field = column.name.take();
        let old = column.caption.take().or(field).unwrap_or_default();
        if let Some(names) = &mut header.names {
            let count = names.count(&name);
            header.repeated += usize::from(*count > 0);
            *count += 1;
            let count = names.count(&old);
            *count -= 1;
            header.repeated -= usize::from(*count > 0);
        }
        column.caption = Some(name);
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
        publish(file, Ok(commit), maximum, &mut |edit| {
            for table in self.tables.iter().filter(|t| t.changed) {
                edit.set_table_headings(self.sheet, table.index, &table.list)?;
            }
            Ok(())
        })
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

#[cold]
fn refused(key: Option<&str>, message: &'static str) -> Error {
    match key {
        Some(key) => unavailable(key, message),
        None => error(Code::UnsupportedProperty, message),
    }
}
