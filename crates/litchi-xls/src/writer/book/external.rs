//! Validated external directories, name formulas and sheet caches for BIFF8.
use super::encode_virtual_path;
use crate::writer::{ExternalDefinedNameOptions, ExternalSheetOptions, ExternalWorkbookOptions};
use litchi_sheet::formula::{CellRef, Reference, SheetScope, Target};
use litchi_sheet::names::{NameScope, NameTable};

/// A complete, inert SUPBOOK block. References and name indices are checked
/// against the directory used to produce the records.
pub struct ExternalLink {
    pub(super) data: Vec<u8>,
    sheets: Vec<String>,
    names: NameTable,
}

impl ExternalLink {
    /// Prepare the directory and cache, including absolute, single-sheet
    /// external name definitions. Returns `None` for an unencodable link.
    pub fn prepare(
        target: &str,
        sheets: Vec<ExternalSheetOptions>,
        names: Vec<(String, Option<usize>, Reference)>,
    ) -> Option<Self> {
        let book = ExternalWorkbookOptions {
            encoded_virtual_path: encode_virtual_path(target),
            sheets,
        };
        book.validate().ok()?;
        let mut link = Self {
            data: Vec::new(),
            sheets: book.sheets.iter().map(|s| s.name.clone()).collect(),
            names: NameTable::default(),
        };
        let mut definitions = Vec::with_capacity(names.len());
        for (name, scope, reference) in names {
            let formula_bytes =
                if reference.scope == SheetScope::Local && reference.target == Target::Error {
                    vec![0x1c, 0x17]
                } else {
                    let sheet = match &reference.scope {
                        SheetScope::Sheet(s) => link.sheet(s)?,
                        SheetScope::Local => scope?,
                        _ => return None,
                    };
                    external_reference(u16::try_from(sheet).ok()?, reference.target)?
                };
            let item = ExternalDefinedNameOptions {
                name: name.clone(),
                sheet_index: match scope {
                    Some(s) => Some(u16::try_from(s).ok()?),
                    None => None,
                },
                built_in: false,
                formula_bytes,
            };
            item.validate(book.sheets.len()).ok()?;
            definitions.push(item);
            link.names.push(NameScope::from_sheet(scope), None, name);
        }
        crate::writer::biff::write_external_supbook(&mut link.data, &book, &definitions).ok()?;
        Some(link)
    }

    fn sheet(&self, name: &str) -> Option<usize> {
        self.sheets
            .iter()
            .position(|sheet| crate::sheet_name::equivalent(sheet, name))
    }

    /// Whether a projected formula can select this external operand.
    pub fn supports(&self, first: Option<&str>, last: Option<&str>, name: Option<&str>) -> bool {
        if let Some(name) = name {
            return self.name_index(first, name).is_some();
        }
        first.is_some_and(|s| self.sheet(s).is_some())
            && last.is_none_or(|s| self.sheet(s).is_some())
    }

    pub(super) fn name_index(&self, first: Option<&str>, name: &str) -> Option<usize> {
        let scope = match first {
            Some(sheet) => NameScope::Sheet(self.sheet(sheet)?),
            None => NameScope::Workbook,
        };
        self.names
            .lookup_biff(name, scope, first.is_none())
            .map(|b| b.ordinal)
    }
}

fn external_reference(sheet: u16, target: Target) -> Option<Vec<u8>> {
    // ExternName uses the first and last SupBook sheet indices directly,
    // in place of the XTI used in a worksheet formula.
    let position = |cell: CellRef| {
        if !cell.column_absolute || !cell.row_absolute || cell.column > super::MAX_COLUMN {
            return None;
        }
        Some((u16::try_from(cell.row).ok()?, cell.column as u16))
    };
    let mut data = Vec::new();
    let (first, last) = match target {
        Target::Cell(c) => (position(c)?, None),
        Target::Area(a, b) => (position(a)?, Some(position(b)?)),
        _ => return None,
    };
    data.push(if last.is_some() { 0x3b } else { 0x3a });
    data.extend(sheet.to_le_bytes());
    data.extend(sheet.to_le_bytes());
    data.extend(first.0.to_le_bytes());
    if let Some((row, _)) = last {
        data.extend(row.to_le_bytes());
    }
    data.extend(first.1.to_le_bytes());
    if let Some((_, col)) = last {
        data.extend(col.to_le_bytes());
    }
    Some(data)
}
