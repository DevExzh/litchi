//! Lower the default styles of selected columns with the cell style requests.
use super::{Arc, ColumnIndex, Commit, Edit, Error, HashMap, Result, Workbook, invalid, raw};

pub(super) struct Formats<'a> {
    targets: &'a [(usize, ColumnIndex)],
    code: Option<Arc<str>>,
}

impl Edit {
    /// Commit a layout edit with one number format for the selected columns.
    /// Cells with local styles retain those styles.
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
        self.finish(Some(Formats { targets, code }))
    }
}

#[cold]
pub(super) fn queue(
    formats: Option<Formats<'_>>,
    book: &Workbook,
    sheets: &std::collections::BTreeMap<usize, super::SheetActions>,
    requests: &mut Vec<raw::styles_edit::StyleRequest>,
) -> Result<Vec<(usize, ColumnIndex, usize)>> {
    let Some(Formats { targets, code }) = formats else {
        return Ok(Vec::new());
    };
    let mut indices = HashMap::new();
    let mut pending = Vec::new();
    for &(position, column) in targets {
        let sheet = book
            .sheet(position)?
            .ok_or_else(|| invalid("missing column worksheet"))?;
        if sheets
            .get(&position)
            .and_then(|s| s.columns.get(&column))
            .is_some_and(|c| c.style.is_some())
        {
            return Err(invalid("a column style was assigned twice"));
        }
        let style = sheet
            .store()?
            .column_entry(column)
            .and_then(|c| c.properties.style)
            .unwrap_or(0);
        let request = if let Some(&old) = indices.get(&style) {
            old
        } else {
            let format = book.inner.format(style)?;
            let number = format.number_format();
            let next =
                if number.code() == code.as_deref() || (code.is_none() && number.is_general()) {
                    None
                } else {
                    let i = requests.len();
                    requests.push(raw::styles_edit::StyleRequest {
                        style,
                        change: Default::default(),
                        fill: Default::default(),
                        border: Default::default(),
                        alignment: Default::default(),
                        protection: Default::default(),
                        quote_prefix: None,
                        number_format: Some(code.clone()),
                    });
                    Some(i)
                };
            indices.insert(style, next);
            next
        };
        if let Some(i) = request {
            pending.push((position, column, i));
        }
    }
    Ok(pending)
}
