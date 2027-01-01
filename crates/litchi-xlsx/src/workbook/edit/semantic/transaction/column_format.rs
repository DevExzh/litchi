//! Lower the default styles of selected columns with the cell style requests.
use super::{Arc, ColumnIndex, Commit, Edit, Error, HashMap, Result, Workbook, invalid, raw};

pub(super) struct Formats<'a> {
    targets: &'a [(usize, ColumnIndex)],
    code: Option<Arc<str>>,
}

impl Edit {
    /// Commit individual column commands without combining adjacent records.
    ///
    /// # Errors
    /// As for [`Self::commit`].
    #[doc(hidden)]
    pub fn commit_individual_columns(mut self) -> Result<Commit> {
        for sheet in self.sheets.values_mut() {
            for column in sheet.columns.values_mut() {
                column.separate = true;
            }
        }
        self.commit()
    }

    /// Commit a layout edit with one number format for the selected columns.
    /// A distinct cell number format overrides the column. Other facets stay local.
    ///
    /// # Errors
    /// As for [`Self::commit`]. The columns must belong to existing sheets and
    /// have a stored or newly assigned width. A separate style may not be
    /// assigned to the same column in the transaction.
    #[doc(hidden)]
    pub fn commit_column_format(
        self,
        targets: &[(usize, ColumnIndex)],
        code: Option<&str>,
    ) -> Result<Commit> {
        if targets.is_empty() {
            return self.commit();
        }
        if !self.removed.is_empty() {
            return Err(Error::Unsupported {
                feature: "column formatting with worksheet removal",
            });
        }
        let code = code
            .map(crate::style::validate_number_format_code)
            .transpose()?;
        self.finish(Some(Formats { targets, code }), None)
    }
}

/// Resolve each source XF once. All cells sharing it can use the same
/// number-format rewrite, without changing any existing stylesheet entry.
struct Styles<'a> {
    book: &'a Workbook,
    code: Option<Arc<str>>,
    requests: &'a mut Vec<raw::styles_edit::StyleRequest>,
    mapped: HashMap<u32, (u32, Option<usize>)>,
}

impl Styles<'_> {
    fn request(
        &mut self,
        style: u32,
        previous: Option<u32>,
    ) -> Result<Option<(u32, Option<usize>)>> {
        use crate::style::cell_format::raw::number_format_id;
        if let Some(&(id, request)) = self.mapped.get(&style) {
            return Ok((id == 0 || previous.is_none_or(|v| v == id)).then_some((id, request)));
        }
        let format = self.book.inner.format(style)?;
        let number = format.number_format();
        let id = if number.code() == Some("General") {
            0
        } else {
            number_format_id(&number)
        };
        if id != 0 && previous.is_some_and(|old| id != old) {
            return Ok(None);
        }
        let index = if self
            .code
            .as_deref()
            .map_or(number.is_general(), |code| number.code() == Some(code))
        {
            None
        } else {
            let i = self.requests.len();
            self.requests.push(raw::styles_edit::StyleRequest {
                style,
                change: Default::default(),
                fill: Default::default(),
                border: Default::default(),
                alignment: Default::default(),
                protection: Default::default(),
                quote_prefix: None,
                number_format: Some(self.code.clone()),
            });
            Some(i)
        };
        self.mapped.insert(style, (id, index));
        Ok(Some((id, index)))
    }
}

#[cold]
pub(super) fn queue(
    formats: Option<Formats<'_>>,
    book: &Workbook,
    sheets: &mut std::collections::BTreeMap<usize, super::SheetActions>,
    plan: &mut super::StyleRequestPlan,
) -> Result<Vec<(usize, ColumnIndex, usize)>> {
    let Some(Formats { targets, code }) = formats else {
        return Ok(Vec::new());
    };
    let mut styles = Styles {
        book,
        code,
        requests: &mut plan.requests,
        mapped: HashMap::new(),
    };
    let mut pending = Vec::new();
    // The dimension adapter resolves, sorts and deduplicates the selection.
    for group in targets.chunk_by(|a, b| a.0 == b.0) {
        let position = group[0].0;
        let sheet = book
            .sheet(position)?
            .ok_or_else(|| invalid("missing column worksheet"))?;
        let store = sheet.store()?;
        let actions = sheets.entry(position).or_default();
        let mut selected = HashMap::with_capacity(group.len());
        for &(_, column) in group {
            if actions
                .columns
                .get(&column)
                .is_some_and(|c| c.style.is_some())
            {
                return Err(invalid("a column style was assigned twice"));
            }
            let style = store
                .column_entry(column)
                .and_then(|c| c.properties.style)
                .unwrap_or(0);
            if let Some((id, request)) = styles.request(style, None)? {
                selected.insert(column, id);
                if let Some(i) = request {
                    pending.push((position, column, i));
                }
            }
        }
        // Column defaults apply to future input in Excel. Existing records
        // must also reference a matching cell XF for Excel to display it.
        for cell in store.entries() {
            let Some(&previous) = selected.get(&cell.address.column()) else {
                continue;
            };
            let source_style = cell.style.unwrap_or(0);
            if let Some((_, Some(request_index))) = styles.request(source_style, Some(previous))? {
                plan.pending.push(super::PendingStyleRequest {
                    target: super::StyleTarget::Base(position),
                    address: cell.address,
                    source_style,
                    request_index,
                });
            }
        }
    }
    Ok(pending)
}

/// Apply just the number format when a payload creates a cell. Do this at
/// the shared lowering boundary so coalesced writes and rich text agree.
pub(super) fn inherit(
    book: &Workbook,
    position: usize,
    actions: &mut super::SheetActions,
) -> Result<()> {
    use super::{Action, Payload};
    if actions.cells.is_empty() {
        return Ok(());
    }
    let sheet = book
        .sheet(position)?
        .ok_or_else(|| invalid("missing cell worksheet"))?;
    // A scalar row projection excludes the surrounding column records.
    // Leave large sheets without any column style on the scalar path.
    if sheet.data.cells.get().is_none()
        && memchr::memmem::find(
            book.inner.package.get_part(&sheet.data.part_uri)?.blob(),
            b"style",
        )
        .is_none()
    {
        return Ok(());
    }
    let store = sheet.store()?;
    if store.column_entries().is_empty() {
        return Ok(());
    }
    let mut codes: HashMap<u32, Arc<str>> = HashMap::new();
    for (&at, action) in &actions.cells {
        let Action::Update {
            style: None,
            payload: Some(Payload::Set(_) | Payload::Rich(_)),
        } = action
        else {
            continue;
        };
        let Some(style) = inherited_style(store, at) else {
            continue;
        };
        if actions.number_formats.contains_key(&at) {
            continue;
        }
        let code = if let Some(code) = codes.get(&style) {
            Arc::clone(code)
        } else {
            let format = book.inner.format(style)?;
            let Some(code) = format.number_format().code().filter(|s| *s != "General") else {
                continue;
            };
            let code = Arc::<str>::from(code);
            codes.insert(style, Arc::clone(&code));
            code
        };
        actions.number_formats.insert(at, Some(code));
    }
    Ok(())
}

fn inherited_style(store: &crate::cell::Store, at: crate::Address) -> Option<u32> {
    let column = store.column_entry(at.column())?.properties.style?;
    // A stored cell style takes priority even when it says General.
    if let Some(cell) = store.entry(at)
        && (cell.style.is_some() || !matches!(cell.cell, crate::Cell::Empty))
    {
        return None;
    }
    let row = store
        .row_entry(at.row())
        .and_then(|r| r.properties.style)
        .filter(|_| store.row(at.row()).custom_format());
    Some(row.unwrap_or(column))
}

impl crate::Worksheet {
    /// Format used to enter a new scalar, including inherited column defaults.
    /// With a column format change, only a distinct local format survives.
    #[doc(hidden)]
    pub fn input_format(
        &self,
        at: crate::Address,
        changing_column: bool,
    ) -> Result<Option<crate::style::Format>> {
        use crate::style::cell_format::raw::number_format_id;
        let store = self.store()?;
        if self.owner.style_count()? == 0 {
            return Ok(None);
        }
        let local = store.entry(at).and_then(|cell| cell.style);
        if changing_column {
            let Some(local) = local else { return Ok(None) };
            let format = self.owner.format(local)?;
            let number = format.number_format();
            if number.is_general() {
                return Ok(None);
            }
            let column = store
                .column_entry(at.column())
                .and_then(|c| c.properties.style)
                .unwrap_or(0);
            let previous = self.owner.format(column)?;
            return Ok(
                (number_format_id(&number) != number_format_id(&previous.number_format()))
                    .then_some(format),
            );
        }
        self.owner
            .format(local.or_else(|| inherited_style(store, at)).unwrap_or(0))
            .map(Some)
    }
}
