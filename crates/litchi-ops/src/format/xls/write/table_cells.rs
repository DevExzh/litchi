//! Keep a table's column records together with the cells edited in one command.
use super::{Code, Error, NativeValue, Props, Reference, Result, SemanticLimits, WriteCommit, Xls};
use crate::format::xls::feature_write::native;
use std::collections::BTreeMap;

pub(in crate::format::xls) fn key<'a>(props: &'a Props<'_>) -> &'a str {
    // A type conversion can stand alone or accompany an explicit value.
    let mut fallback = "type";
    for (k, _) in props.iter() {
        if k.eq_ignore_ascii_case("type") {
            fallback = k.as_str();
        } else if [
            "value", "clear", "formula", "runs", "display", "text", "replace",
        ]
        .iter()
        .any(|n| k.eq_ignore_ascii_case(n))
        {
            return k.as_str();
        }
    }
    fallback
}

// The entries of a row are disjoint, even when several tables start on it.
pub(in crate::format::xls) type Rows = BTreeMap<(usize, u16), Vec<(u16, u16, Boundary)>>;
#[derive(Clone, Copy)]
pub(in crate::format::xls) enum Boundary {
    Heading(usize),
    Total(usize),
}

impl Xls {
    pub(super) fn table_cell(&self, sheet: usize, at: Reference) -> Result<Option<Boundary>> {
        let cache = &self.0.table_rows;
        if cache.get().is_none() {
            // The normal cell scan has already checked the worksheet through EOF.
            if self
                .owner()
                .source_workbook()
                .is_some_and(|s| !s.may_have_tables(sheet))
            {
                return Ok(None);
            }
            let book = self.owner().reader_ref()?;
            let mut rows = Rows::new();
            for tab in book.sheets() {
                let Some(i) = tab.parsed_worksheet_index() else {
                    continue;
                };
                for (index, t) in book.xls_worksheet(i)?.list_objects().iter().enumerate() {
                    let r = t.range();
                    if t.has_header_row() {
                        rows.entry((tab.workbook_index(), r.first_row()))
                            .or_default()
                            .push((r.first_column(), r.last_column(), Boundary::Heading(index)));
                    }
                    if t.has_totals_row() {
                        rows.entry((tab.workbook_index(), r.last_row()))
                            .or_default()
                            .push((r.first_column(), r.last_column(), Boundary::Total(index)));
                    }
                }
            }
            let _ = cache.set(rows);
        }
        let col = u16::from(at.column());
        Ok(cache
            .get()
            .and_then(|rows| rows.get(&(sheet, at.row())))
            .and_then(|columns| columns.iter().find(|&&(a, b, _)| (a..=b).contains(&col)))
            .map(|x| x.2))
    }
}

#[derive(Default)]
pub(in crate::format::xls) struct Changes(BTreeMap<(usize, usize), Vec<Reference>>);

impl Changes {
    pub(in crate::format::xls) fn track(
        &mut self,
        file: &Xls,
        sheet: usize,
        at: Reference,
    ) -> Result<Option<Boundary>> {
        let cell = file.table_cell(sheet, at)?;
        if let Some(Boundary::Heading(index) | Boundary::Total(index)) = cell {
            self.0.entry((sheet, index)).or_default().push(at);
        }
        Ok(cell)
    }
    /// Excel drops the totals row if a number is stored as a scalar. A
    /// constant formula is a numeric cell and a custom column total.
    pub(super) fn scalar(
        &mut self,
        file: &Xls,
        sheet: usize,
        at: Reference,
        value: &mut NativeValue,
    ) -> Result<Option<String>> {
        let role = self.track(file, sheet, at)?;
        if let Some(role) = role {
            let text = match value {
                NativeValue::Number(n) => n.to_string(),
                NativeValue::Boolean(b) => if *b { "TRUE" } else { "FALSE" }.into(),
                NativeValue::Error(e) => litchi_sheet::formula::ErrorValue::from_code(e.code())
                    .map_or("", |v| v.text())
                    .to_owned(),
                _ => return Ok(None),
            };
            if matches!(role, Boundary::Total(_)) {
                return Ok(Some(text));
            }
            *value = NativeValue::Text(text);
        }
        Ok(None)
    }

    pub(in crate::format::xls) fn finish(
        self,
        commit: WriteCommit,
        key: Option<&str>,
        limits: &SemanticLimits,
    ) -> Result<WriteCommit> {
        if self.0.is_empty() {
            return Ok(commit);
        }
        let mut edit = commit.after.feature_edit(
            limits
                .max_snapshot_bytes()
                .saturating_sub(commit.snapshot_bytes),
        )?;
        for ((sheet, index), cells) in self.0 {
            let fail = |msg: &str| match key {
                Some(k) => {
                    Error::new(Code::UnsupportedProperty, msg.to_owned()).with_property_wire(k)
                },
                None => Error::new(Code::UnsupportedCapability, msg.to_owned()),
            };
            edit.follow_table_cells(sheet, index, &cells)
                .map_err(|e| match e {
                    litchi_xls::sheet_features::edit::Error::Refused(r) => fail(r.reason()),
                    e => native(e),
                })?;
        }
        commit.with_features(edit, limits)
    }
}

impl WriteCommit {
    pub(in crate::format::xls) fn follow_table_cell(
        self,
        sheet: usize,
        at: Reference,
        key: Option<&str>,
        limits: &SemanticLimits,
    ) -> Result<Self> {
        let mut changes = Changes::default();
        changes.track(&self.before, sheet, at)?;
        changes.finish(self, key, limits)
    }
}
