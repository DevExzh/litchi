//! Compare the bindings of unchanged formula text across a proposed catalog edit.

use super::{Workbook, cell_search};
use crate::conditional_formatting::{Payload, Rule, ValueKind};
use crate::data_validation::ListSource;
use crate::error::{Result, invalid, malformed};
use crate::raw::{self, DefinedName};
use crate::source_payload::SourcePayload;
use litchi_opc::{
    OpcPackage, PackURI, Relationships, SourceBackedPackage,
    constants::{content_type as ct, relationship_type as rt},
};
use litchi_sheet::formula::text::parse;
use litchi_sheet::names::{NameScope, NameTable};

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
        CatalogChange::new(before, &after).in_package(self.opc_package())
    }
}

pub(crate) struct CatalogChange<'a> {
    before: NameTable,
    after: NameTable,
    old: &'a [DefinedName],
    new: &'a [DefinedName],
}
impl<'a> CatalogChange<'a> {
    pub(crate) fn new(old: &'a [DefinedName], new: &'a [DefinedName]) -> Self {
        Self {
            before: table(old),
            after: table(new),
            old,
            new,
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
            &catalog.sheets,
            book.rels(),
            |uri| {
                Ok(Some(SourcePayload::Owned(
                    package.get_part(uri)?.blob_arc(),
                )))
            },
            package
                .iter_parts()
                .filter(|p| is_chart(p.content_type()))
                .map(|p| p.partname().clone()),
        )
    }

    pub(crate) fn guard_source(&self, package: &SourceBackedPackage, xml: &[u8]) -> Result<()> {
        if !self.needs_scan()? {
            return Ok(());
        }
        let book = package.main_document_part()?;
        let catalog = raw::parse_catalog(xml, &package.read_limits())?;
        check(
            self.first_change(
                &catalog.sheets,
                book.rels(),
                |uri| {
                    let part = package.part(uri)?;
                    let mut probe = FormulaMarkup::default();
                    part.stream_to(&mut probe)?;
                    if !probe.found {
                        return Ok(None);
                    }
                    SourcePayload::from_part_data(package, part.data()?).map(Some)
                },
                package
                    .iter_parts()
                    .filter(|p| is_chart(p.content_type()))
                    .map(|p| p.partname().clone()),
            )?,
        )
    }

    fn first_change(
        &self,
        tabs: &[raw::Sheet],
        rels: &Relationships,
        read: impl Fn(&PackURI) -> Result<Option<SourcePayload>>,
        charts: impl Iterator<Item = PackURI>,
    ) -> Result<Option<String>> {
        let index = |name: &str| {
            tabs.iter()
                .position(|s| s.name.to_lowercase() == name.to_lowercase())
        };
        let changed = |from: NameScope, to: NameScope, formula: &str| {
            let Ok(expr) = parse(formula) else {
                // An opaque formula may still contain an operand whose
                // identity is being changed.
                return self
                    .old
                    .iter()
                    .chain(self.new)
                    .any(|name| mentions(formula, &name.name));
            };
            let mut differs = false;
            expr.walk(&mut |node| {
                let a = self.before.node_binding(node, from, index);
                let b = self.after.node_binding(node, to, index);
                differs |= match (a, b) {
                    (Some(a), Some(b)) => !a.same_identity(b) || a.kind != b.kind,
                    (None, None) => false,
                    _ => true,
                };
            });
            differs
        };
        for (i, tab) in tabs.iter().enumerate() {
            let rel = rels
                .get(&tab.relationship_id)
                .ok_or_else(|| invalid("missing worksheet relationship"))?;
            if !matches!(rel.reltype(), rt::WORKSHEET | rt::STRICT_WORKSHEET) {
                continue;
            }
            let Some(payload) = read(&rel.target_partname()?)? else {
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
        }
        for uri in charts {
            // Unqualified chart formulas use the workbook directory,
            // independently of the sheet that owns the drawing.
            if let Some(payload) = read(&uri)?
                && chart_changed(payload.as_bytes(), |f| {
                    changed(NameScope::Workbook, NameScope::Workbook, f)
                })?
            {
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

fn is_chart(content_type: &str) -> bool {
    matches!(
        content_type,
        ct::DML_CHART | "application/vnd.ms-office.chartex+xml"
    )
}

fn chart_changed(xml: &[u8], used: impl Fn(&str) -> bool) -> Result<bool> {
    use quick_xml::events::Event;
    let mut reader = quick_xml::Reader::from_reader(xml);
    let mut text = String::new();
    let mut inside = false;
    loop {
        match reader.read_event().map_err(malformed)? {
            Event::Start(e) if e.local_name().as_ref() == b"f" => {
                inside = true;
                text.clear();
            },
            Event::Text(e) if inside => text.push_str(&e.decode().map_err(malformed)?),
            Event::CData(e) if inside => text.push_str(&e.decode().map_err(malformed)?),
            Event::GeneralRef(e) if inside => {
                text.push_str(&litchi_ooxml_common::xml::decode_xml_reference(&e)?)
            },
            Event::End(e) if inside && e.local_name().as_ref() == b"f" => {
                if used(&text) {
                    return Ok(true);
                }
                inside = false;
            },
            Event::Eof => return Ok(false),
            _ => {},
        }
    }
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

fn mentions(text: &str, name: &str) -> bool {
    if name.is_empty() {
        return false;
    }
    if text.is_ascii() && name.is_ascii() {
        text.as_bytes()
            .windows(name.len())
            .any(|s| s.eq_ignore_ascii_case(name.as_bytes()))
    } else {
        text.to_lowercase().contains(&name.to_lowercase())
    }
}

/// A positional edit can verify a part with no formula-bearing elements
/// without caching it. All formula elements start with f (including xm:f).
/// Classic cfvo also holds a formula in its val attribute. Retain the last
/// byte so a namespace delimiter or element name may cross a chunk boundary.
#[derive(Default)]
struct FormulaMarkup {
    previous: u8,
    found: bool,
}
impl std::io::Write for FormulaMarkup {
    fn write(&mut self, bytes: &[u8]) -> std::io::Result<usize> {
        if !self.found {
            for &byte in bytes {
                if byte == 0 || (byte == b'f' && matches!(self.previous, b'<' | b':' | b'c')) {
                    self.found = true;
                    break;
                }
                self.previous = byte;
            }
        }
        Ok(bytes.len())
    }
    fn flush(&mut self) -> std::io::Result<()> {
        Ok(())
    }
}
