//! Rename a worksheet table without changing its formula bindings.

use super::{Edit, Result, attrs, invalid, splice, table_root};
use crate::sheet::key;
use crate::workbook::name_use::CatalogChange;
use litchi_opc::constants::content_type::SML_TABLE;
use litchi_opc::{OpcPackage, PackURI};
use unicode_normalization::char::is_combining_mark;

fn r1c1(name: &str) -> bool {
    let digits = |s: &str| s.bytes().all(|b| b.is_ascii_digit());
    let upper = name.to_ascii_uppercase();
    if let Some(row) = upper.strip_prefix('R') {
        return match row.split_once('C') {
            Some((r, c)) => digits(r) && digits(c),
            None => digits(row),
        };
    }
    upper.strip_prefix('C').is_some_and(digits)
}

pub(super) fn valid(name: &str) -> bool {
    let mut chars = name.chars();
    name.encode_utf16().count() <= 255
        && chars
            .next()
            .is_some_and(|c| c.is_alphabetic() || matches!(c, '_' | '\\'))
        && chars.all(|c| c.is_alphanumeric() || matches!(c, '_' | '.') || is_combining_mark(c))
        && !r1c1(name)
        && !["TRUE", "FALSE"]
            .iter()
            .any(|v| name.eq_ignore_ascii_case(v))
        && litchi_sheet::formula::text::parse_range(name).is_none()
        && crate::raw::strings::decode_spreadsheet_text(name).is_ok_and(|text| text == name)
}

/// The folded names of all defined names and of the tables other than
/// `except`, and the highest table identifier.
#[cold]
pub(super) fn taken_names(
    package: &OpcPackage,
    except: Option<&PackURI>,
) -> Result<(Vec<Box<str>>, u32)> {
    let catalog =
        crate::raw::parse_catalog(package.main_document_part()?.blob(), &package.read_limits())?;
    let mut names: Vec<_> = catalog.defined_names.iter().map(|n| key(&n.name)).collect();
    let mut highest = 0;
    for part in package.iter_parts() {
        if part.content_type() == SML_TABLE && Some(part.partname()) != except {
            let table = crate::table::parse_table_xml(package.get_part(part.partname())?.blob())?
                .ok_or_else(|| invalid("missing table"))?;
            highest = highest.max(table.id);
            names.push(key(&table.name));
            names.push(key(&table.display_name));
        }
    }
    Ok((names, highest))
}

impl Edit {
    /// Rename a table by its zero-based worksheet and table positions.
    /// Both name attributes follow the new spelling. Refuse a name that
    /// collides with another declaration or would change a formula binding.
    pub fn rename_table(&mut self, sheet: usize, table: usize, name: &str) -> Result<bool> {
        let uri = self.table_uri(sheet, table)?;
        let xml = self.staged.blob(&uri)?;
        let current =
            crate::table::parse_table_xml(xml)?.ok_or_else(|| invalid("missing table"))?;
        if current.name == name && current.display_name == name {
            return Ok(false);
        }
        if !valid(name) {
            return Err(invalid("invalid Excel table name"));
        }
        let worksheet = self.staged.worksheet(sheet)?;
        if crate::sheet_protection::parse_protection(self.staged.blob(&worksheet)?)?
            .sheet_protection()
            .is_some_and(|p| p.sheet_locked())
        {
            return Err(crate::Error::Unsupported {
                feature: "renaming a table on a protected sheet",
            });
        }
        let package = self.staged.opc();
        let catalog = crate::raw::parse_catalog(
            package.main_document_part()?.blob(),
            &package.read_limits(),
        )?;
        if taken_names(package, Some(&uri))?.0.contains(&key(name)) {
            return Err(crate::Error::Unsupported {
                feature: "a table name already used by a defined name or another table",
            });
        }
        if CatalogChange::table_dependency(
            package,
            &catalog.defined_names,
            &[&current.name, &current.display_name, name],
        )?
        .is_some()
        {
            return Err(crate::Error::Unsupported {
                feature: "renaming a table used in a formula or linked data source",
            });
        }
        let start = table_root(xml)?.0;
        let body = attrs(
            &xml[start..],
            &[
                ("name", Some(name.into())),
                ("displayName", Some(name.into())),
            ],
        )?;
        let output = splice(xml, start..xml.len(), &body);
        self.staged.replace_blob(&uri, output)
    }
}
