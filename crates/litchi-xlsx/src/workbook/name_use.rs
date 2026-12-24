//! Compare the bindings of unchanged formula text across a proposed catalog edit.

mod parts;

use super::{
    Workbook, cell_search,
    package::{INTL_MACROSHEET_REL, MACROSHEET_REL},
};
use crate::conditional_formatting::{Payload, Rule, ValueKind};
use crate::data_validation::ListSource;
use crate::error::{Result, invalid};
use crate::raw::{self, DefinedName};
use crate::source_payload::SourcePayload;
use litchi_opc::{
    OpcPackage, PackURI, Relationships, SourceBackedPackage, constants::relationship_type as rt,
};
use litchi_sheet::names::{NameScope, NameTable};
use litchi_spreadsheet_drawing::chart::any_formula;
use parts::Surface;

pub(crate) fn table(names: &[DefinedName]) -> NameTable {
    let mut table = NameTable::default();
    for (i, name) in names.iter().enumerate() {
        table.push_binding(name.binding(i));
    }
    table
}

impl Workbook {
    /// Find the first worksheet, rule, chart or alias whose binding would
    /// change if this declaration were removed.
    pub fn defined_name_dependency(&self, index: usize) -> Result<Option<String>> {
        let before = self.defined_names();
        if index >= before.len() {
            return Err(invalid("defined-name index outside the workbook"));
        }
        let mut after = before.to_vec();
        after.remove(index);
        self.defined_name_change_dependency(&after)
    }

    /// The first consumer that would change binding under a proposed name
    /// directory, including a newly introduced local shadow.
    pub fn defined_name_change_dependency(&self, after: &[DefinedName]) -> Result<Option<String>> {
        CatalogChange::new(self.defined_names(), after).in_package(self.opc_package())
    }
}

pub(crate) struct CatalogChange<'a> {
    before: NameTable,
    after: NameTable,
    old: &'a [DefinedName],
    new: &'a [DefinedName],
    table_names: &'a [&'a str],
    columns: Option<&'a ColumnUse>,
}

/// The columns of one table that structured references name.
pub(crate) struct ColumnUse {
    table: String,
    columns: Vec<(String, std::cell::Cell<bool>)>,
}

impl ColumnUse {
    pub(crate) fn new(table: &str, columns: &[String]) -> Self {
        Self {
            table: table.to_lowercase(),
            columns: columns
                .iter()
                .map(|name| (Self::plain(name) + "]", std::cell::Cell::new(false)))
                .collect(),
        }
    }

    // An apostrophe escapes a bracket, a number sign or an apostrophe in a
    // structured reference.
    fn plain(text: &str) -> String {
        text.replace('\'', "").to_lowercase()
    }

    fn note(&self, formula: &str) {
        if !formula.contains('[') {
            return;
        }
        let formula = Self::plain(formula);
        if formula.contains(&self.table) {
            // `Table[Name]`, `Table[[#Data],[Name]]` and `Table[@Name]`.
            for (name, used) in &self.columns {
                if !used.get()
                    && formula
                        .match_indices(name.as_str())
                        .any(|(at, _)| formula[..at].trim_end().ends_with(['[', '@']))
                {
                    used.set(true);
                }
            }
        }
    }

    /// A slicer of a table names the table column in its cache.
    fn slicer(&self, xml: &[u8]) {
        if memchr::memmem::find(xml, b"tableSlicerCache").is_some() {
            for (_, used) in &self.columns {
                used.set(true);
            }
        }
    }

    pub(crate) fn into_used(self) -> Vec<bool> {
        self.columns
            .into_iter()
            .map(|(_, used)| used.get())
            .collect()
    }
}

impl<'a> CatalogChange<'a> {
    pub(crate) fn new(old: &'a [DefinedName], new: &'a [DefinedName]) -> Self {
        Self {
            before: table(old),
            after: table(new),
            old,
            new,
            table_names: &[],
            columns: None,
        }
    }

    /// Follow the same formula surfaces as a defined-name edit. Table operands
    /// can be bare names or structured references, including in extension XML.
    pub(crate) fn table_dependency(
        package: &OpcPackage,
        names: &'a [DefinedName],
        table_names: &'a [&'a str],
    ) -> Result<Option<String>> {
        let mut change = Self::new(names, names);
        change.table_names = table_names;
        change.in_package(package).map_err(|err| match err {
            crate::Error::Refused(r) if r.operation() == "replace_defined_names" => {
                crate::Error::refused(r.kind(), "rename_table", r.reason())
            },
            // The requested spelling has already been validated. A rule the
            // dependency scan cannot interpret prevents only the rename.
            crate::Error::Invalid(_) => crate::Error::Unsupported {
                feature: "changing a table with unreadable formula dependencies",
            },
            err => err,
        })
    }

    /// Mark every column that a formula of the package names.
    #[cold]
    pub(crate) fn column_dependency(
        package: &OpcPackage,
        names: &'a [DefinedName],
        columns: &'a ColumnUse,
    ) -> Result<()> {
        let mut change = Self::new(names, names);
        change.columns = Some(columns);
        change.in_package(package).map(|_| ())
    }

    // A name-typed attribute can have the spelling of a constant or a cell
    // reference. It is a directory key, not an expression to tokenize.
    fn changed_name(&self, scope: NameScope, spelling: &str) -> bool {
        if !self.table_names.is_empty() {
            return self
                .table_names
                .iter()
                .any(|name| crate::sheet::equivalent(name, spelling));
        }
        match (
            self.before.lookup(spelling, scope, true),
            self.after.lookup(spelling, scope, true),
        ) {
            (Some(a), Some(b)) => !a.same_identity(b) || a.kind != b.kind,
            (None, None) => false,
            _ => true,
        }
    }

    fn needs_scan(&self) -> Result<bool> {
        // Body edits and metadata changes do not alter the directory.
        let mut changed = self.old.len() != self.new.len();
        for entry in self.after.entries() {
            let original = self.before.equivalent(entry, entry.scope);
            if original.is_none()
                && (entry.kind.is_procedure()
                    || self
                        .before
                        .lookup(&entry.formula_spelling(), entry.scope, false)
                        .is_some_and(|b| b.kind != entry.kind))
            {
                return Err(refused(
                    "changing a defined name's procedure kind is unsupported",
                ));
            }
            changed |= original.is_none();
        }
        Ok(changed)
    }

    pub(crate) fn guard(&self, package: &OpcPackage) -> Result<()> {
        if self.needs_scan()? {
            check(self.in_package(package)?)?;
        }
        Ok(())
    }

    fn in_package(&self, package: &OpcPackage) -> Result<Option<String>> {
        let book = package.main_document_part()?;
        let catalog = raw::parse_catalog(book.blob(), &package.read_limits())?;
        self.first_change(
            &catalog,
            book.rels(),
            |uri, _| {
                Ok(Some(SourcePayload::Owned(
                    package.get_part(uri)?.blob_arc(),
                )))
            },
            |uri| Ok(package.get_part(uri)?.rels()),
            package.iter_parts().filter_map(|p| {
                parts::surface(p.content_type()).map(|surface| (p.partname().clone(), surface))
            }),
        )
    }

    pub(crate) fn guard_source(&self, package: &SourceBackedPackage, xml: &[u8]) -> Result<()> {
        if !self.needs_scan()? {
            return Ok(());
        }
        let book = package.main_document_part()?;
        let catalog = raw::parse_catalog(xml, &package.read_limits())?;
        check(self.first_change(
            &catalog,
            book.rels(),
            |uri, probe_grid| {
                let part = package.part(uri)?;
                if probe_grid {
                    let mut probe = FormulaMarkup::default();
                    part.stream_to(&mut probe)?;
                    if !probe.found {
                        return Ok(None);
                    }
                }
                SourcePayload::from_part_data(package, part.data()?).map(Some)
            },
            |uri| Ok(package.part(uri)?.rels()),
            package.iter_parts().filter_map(|p| {
                parts::surface(p.content_type()).map(|surface| (p.partname().clone(), surface))
            }),
        )?)
    }

    fn first_change<'part>(
        &self,
        catalog: &raw::Catalog,
        rels: &Relationships,
        read: impl Fn(&PackURI, bool) -> Result<Option<SourcePayload>>,
        related: impl Fn(&PackURI) -> Result<&'part Relationships>,
        parts: impl Iterator<Item = (PackURI, Surface)>,
    ) -> Result<Option<String>> {
        let tabs = &catalog.sheets;
        // PackURI's Hash and Eq retain the spelling. Use the same ASCII
        // case folding as PackURI::is_equivalent_to for graph keys.
        let part_key = |uri: &PackURI| uri.as_str().to_ascii_lowercase();
        let mut owners = std::collections::HashMap::new();
        let index = |name: &str| {
            tabs.iter()
                .position(|s| s.name.to_lowercase() == name.to_lowercase())
        };
        let changed = |from: NameScope, to: NameScope, formula: &str| {
            if let Some(columns) = self.columns {
                columns.note(formula);
                return false;
            }
            if !self.table_names.is_empty() {
                return formula
                    .split(|c: char| {
                        !(c.is_alphanumeric()
                            || matches!(c, '_' | '.' | '\\' | '?')
                            || unicode_normalization::char::is_combining_mark(c))
                    })
                    .any(|word| !word.is_empty() && self.changed_name(from, word));
            }
            self.before
                .changes_formula(&self.after, formula, from, to, index)
        };
        for (i, tab) in tabs.iter().enumerate() {
            let rel = rels
                .get(&tab.relationship_id)
                .ok_or_else(|| invalid("missing worksheet relationship"))?;
            let uri = rel.target_partname()?;
            for link in related(&uri)?.iter().filter(|link| !link.is_external()) {
                let target = link.target_partname()?;
                // A shared drawing can resolve the same operand differently
                // for each worksheet. Gather each scope once in tab order.
                let scopes = owners.entry(part_key(&target)).or_insert_with(Vec::new);
                let scope = NameScope::Sheet(i);
                if scopes.last() != Some(&scope) {
                    scopes.push(scope);
                }
            }
            if !matches!(
                rel.reltype(),
                rt::WORKSHEET | rt::STRICT_WORKSHEET | MACROSHEET_REL | INTL_MACROSHEET_REL
            ) {
                continue;
            }
            let Some(payload) = read(&uri, true)? else {
                continue;
            };
            let xml = payload.as_bytes();
            let scope = NameScope::Sheet(i);
            let used = |f: &str| changed(scope, scope, f);
            if let Some(address) = cell_search::first_formula(xml, used)? {
                return Ok(Some(format!("/sheet[{}]/{address}", i + 1)));
            }
            for (n, rule) in
                crate::conditional_formatting::parse_conditional_formattings(xml, usize::MAX)?
                    .iter()
                    .flat_map(|g| &g.rules)
                    .enumerate()
            {
                if rule_formulas(rule).any(used) {
                    return Ok(Some(format!("/sheet[{}]/cf[{}]", i + 1, n + 1)));
                }
            }
            for (n, v) in crate::data_validation::parse_data_validation_collections(xml)?
                .iter()
                .flat_map(|g| g.validations())
                .enumerate()
            {
                if matches!(v.formula1(),Some(ListSource::Formula(f)) if used(f.as_str()))
                    || v.formula2().is_some_and(|f| used(f.as_str()))
                {
                    return Ok(Some(format!("/sheet[{}]/validation[{}]", i + 1, n + 1)));
                }
            }
            // Sparkline, control and internal hyperlink operands can live
            // outside the grid and the ordinary CF/DV collections.
            if parts::changed(self, Surface::Xml, xml, index, used)? {
                return Ok(Some(format!("/sheet[{}]", i + 1)));
            }
        }
        let mut visited = std::collections::HashSet::new();
        // Use workbook order for the public cache path, including when
        // relationship IDs and cache IDs are sparse or out of order.
        let caches = catalog
            .pivot_caches
            .iter()
            .filter_map(|c| rels.get(&c.relationship_id))
            .chain(rels.iter().filter(|rel| {
                matches!(
                    rel.reltype(),
                    rt::PIVOT_CACHE_DEFINITION | rt::STRICT_PIVOT_CACHE_DEFINITION
                )
            }));
        for rel in caches {
            let uri = rel.target_partname()?;
            if !visited.insert(part_key(&uri)) {
                continue;
            }
            if let Some(payload) = read(&uri, false)?
                && parts::changed(self, Surface::Cache, payload.as_bytes(), index, |f| {
                    changed(NameScope::Workbook, NameScope::Workbook, f)
                })?
            {
                return Ok(Some(format!("/pivotcache[{}]", visited.len())));
            }
        }
        // Table display names are workbook-wide, even for a declaration
        // whose localSheetId confines its formula references to one sheet.
        let introduced: std::collections::HashSet<_> = self
            .after
            .entries()
            .iter()
            .filter(|entry| self.before.declaration(entry).is_none())
            .map(|entry| entry.formula_spelling().to_lowercase())
            .collect();
        for (uri, surface) in parts {
            let key = part_key(&uri);
            if visited.contains(&key) {
                continue;
            }
            if surface == Surface::Opaque {
                if let Some(columns) = self.columns {
                    if let Some(payload) = read(&uri, false)? {
                        columns.slicer(payload.as_bytes());
                    }
                    continue;
                }
                return Err(refused(
                    "the workbook has opaque data model, query table, slicer or timeline bindings",
                ));
            }
            let Some(payload) = read(&uri, false)? else {
                continue;
            };
            if surface == Surface::Table && !introduced.is_empty() {
                let display = parts::table_display_name(payload.as_bytes())?;
                if introduced.contains(&display.to_lowercase()) {
                    return Ok(Some(uri.to_string()));
                }
            }
            let scopes = owners
                .get(&key)
                .map_or(&[NameScope::Workbook][..], Vec::as_slice);
            let used = |formula: &str| scopes.iter().any(|&scope| changed(scope, scope, formula));
            let found = if surface == Surface::Chart {
                any_formula(payload.as_bytes(), used)?
            } else {
                parts::changed(self, surface, payload.as_bytes(), index, used)?
            };
            if found {
                return Ok(Some(uri.to_string()));
            }
        }
        for (i, name) in self.old.iter().enumerate() {
            let entry = &self.before.entries()[i];
            // Follow retained aliases across insertion, removal or reordering.
            // A moved declaration also gets a new lexical formula sheet.
            let dest = self.after.equivalent(entry, entry.scope).or_else(|| {
                (self.old.len() == self.new.len())
                    .then(|| self.after.indexed(i))
                    .flatten()
            });
            let Some(dest) = dest else { continue };
            if name.reference == self.new[dest.ordinal].reference
                && changed(
                    NameScope::Sheet(entry.scope.formula_sheet()),
                    NameScope::Sheet(dest.scope.formula_sheet()),
                    &name.reference,
                )
            {
                return Ok(Some(format!("/namedrange[{}]", i + 1)));
            }
        }
        Ok(None)
    }
}

fn refused(reason: &'static str) -> crate::Error {
    crate::Error::refused(
        litchi_core::edit::RefusalKind::UnsupportedContent,
        "replace_defined_names",
        reason,
    )
}

fn check(path: Option<String>) -> Result<()> {
    if path.is_some() {
        return Err(refused(
            "the proposed name catalog changes an existing formula binding",
        ));
    }
    Ok(())
}

fn rule_formulas(rule: &Rule) -> impl Iterator<Item = &str> {
    let thresholds = match rule.payload.as_ref() {
        Some(Payload::ColorScale(c)) => c.thresholds.as_slice(),
        Some(Payload::DataBar(c)) => &c.thresholds,
        Some(Payload::IconSet(c)) => &c.thresholds,
        Some(Payload::IconSet14(c)) => &c.thresholds,
        None => &[],
    };
    rule.formulas.iter().map(String::as_str).chain(
        thresholds
            .iter()
            .filter(|v| v.kind == ValueKind::Formula)
            .filter_map(|v| v.formula.as_deref().or(v.value.as_deref())),
    )
}

/// A positional edit can verify a part with no formula-bearing elements
/// without caching it. Track tag starts across chunk boundaries, including
/// qualified f, formula, cfvo, control and hyperlink elements.
#[derive(Default)]
struct FormulaMarkup {
    previous: [u8; 2],
    found: bool,
}
impl std::io::Write for FormulaMarkup {
    fn write(&mut self, bytes: &[u8]) -> std::io::Result<usize> {
        if !self.found {
            for &byte in bytes {
                if byte == 0
                    || (matches!(self.previous[1], b'<' | b':') && matches!(byte, b'f' | b'h'))
                    || (matches!(self.previous[0], b'<' | b':')
                        && matches!((self.previous[1], byte), (b'c', b'f' | b'o') | (b'd', b'a')))
                {
                    self.found = true;
                    break;
                }
                self.previous = [self.previous[1], byte];
            }
        }
        Ok(bytes.len())
    }
    fn flush(&mut self) -> std::io::Result<()> {
        Ok(())
    }
}
