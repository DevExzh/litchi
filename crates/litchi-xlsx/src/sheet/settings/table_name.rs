//! Rename a worksheet table without changing its formula bindings.

use super::{Edit, Event, Result, attrs, invalid, malformed, splice};
use crate::sheet::equivalent;
use crate::workbook::name_use::CatalogChange;
use litchi_opc::constants::content_type::SML_TABLE;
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
        if catalog
            .defined_names
            .iter()
            .any(|n| equivalent(name, &n.name))
        {
            return Err(crate::Error::Unsupported {
                feature: "a table name already used by a defined name",
            });
        }
        for part in package
            .iter_parts()
            .filter(|p| p.content_type() == SML_TABLE && p.partname() != &uri)
        {
            let other = crate::table::parse_table_xml(self.staged.blob(part.partname())?)?
                .ok_or_else(|| invalid("missing table"))?;
            if equivalent(&other.name, name) || equivalent(&other.display_name, name) {
                return Err(crate::Error::Unsupported {
                    feature: "a name already used by another table",
                });
            }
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
        let mut reader = quick_xml::Reader::from_reader(xml);
        let start = loop {
            let pos = reader.buffer_position() as usize;
            match reader.read_event().map_err(malformed)? {
                Event::Start(e) if e.local_name().as_ref() == b"table" => break pos,
                Event::Decl(_) | Event::Text(_) | Event::PI(_) | Event::Comment(_) => {},
                _ => return Err(invalid("missing table root")),
            }
        };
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
