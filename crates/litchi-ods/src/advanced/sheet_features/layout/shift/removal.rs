//! What still names a worksheet that is about to go.
//! Rules keep their base cell on a remaining sheet. Everything else that
//! names the sheet stops the removal, and nothing else does.

use super::{Change, Grid, Origin, Result, Span, Splice, database::replace, invalid, put, sf};
use crate::advanced::{OFFICE, TABLE, children, escape_xml, invalid_error, resolved_attribute};
use litchi_odf_common::{core::OwnedPackage, package::edit};
use sf::{address_cell, attribute, is_element, tag_parts};

const CHART: &str = "urn:oasis:names:tc:opendocument:xmlns:chart:1.0";

/// Parts of the names of attributes that hold addresses or formulas.
static REFERENCES: [&str; 7] = [
    "address",
    "range",
    "formula",
    "condition",
    "expression",
    "linked-cell",
    "buttons",
];

impl Grid<'_> {
    /// The sheet that takes the place of the removed one.
    pub(super) fn neighbour(&self) -> Result<String> {
        let owner = self.spans[self.table]
            .parent
            .ok_or_else(|| invalid_error("missing spreadsheet"))?;
        let tabs = children(self.spans, owner, TABLE, "table");
        let next = tabs
            .iter()
            .find(|&&tab| tab > self.table)
            .or_else(|| tabs.iter().rev().find(|&&tab| tab < self.table));
        let Some(&next) = next else {
            return invalid("no remaining sheet");
        };
        resolved_attribute(self.xml, self.spans, next, TABLE, "name")?
            .ok_or_else(|| invalid_error("missing next sheet name"))
    }

    /// Check the document and its members before the sheet goes.
    pub(super) fn removal(&self, edits: &mut Vec<Splice>) -> Result<()> {
        self.allow(self.leftovers(self.xml, self.spans, true, edits)?)?;
        let package = self.package.package();
        for path in package.files()? {
            let lower = path.to_ascii_lowercase();
            let macros = ["basic/", "scripts/", "dialogs/", "scripts.xml"]
                .iter()
                .any(|start| lower.starts_with(start));
            let object = path
                .strip_suffix("/content.xml")
                .filter(|object| !object.contains('/') && self.remains(object, false));
            // The lists of libraries and modules name no sheet.
            let index = ["-lc.xml", "-lb.xml"]
                .iter()
                .any(|end| lower.ends_with(end));
            if path.ends_with('/') || macros && index || !macros && object.is_none() {
                continue;
            }
            let bytes = package.get_file(&path)?;
            let Ok(xml) = std::str::from_utf8(&bytes) else {
                continue;
            };
            if !macros {
                self.check_chart(xml, &format!("'{path}'"))?;
            } else if lower.starts_with("basic/") && self.in_code(xml)
                || !lower.starts_with("basic/") && self.mentioned(xml)
            {
                self.allow(Some(format!("a macro in '{path}'")))?;
            }
        }
        Ok(())
    }

    /// Refuse the removal if a chart beside the sheet reads its cells.
    pub(in crate::advanced) fn check_chart(&self, xml: &str, place: &str) -> Result<()> {
        if !xml.contains(CHART) {
            return Ok(());
        }
        let found = self.leftovers(xml, &sf::scan(xml)?, false, &mut Vec::new())?;
        self.allow(found.map(|what| format!("{what} in {place}")))
    }

    /// Drop the chart objects that only the removed sheet showed. An object
    /// without a frame would stop later edits of rows, columns and sheets.
    pub(in crate::advanced) fn drop_charts(&self, bytes: Vec<u8>) -> Result<Vec<u8>> {
        let package = self.package.package().package()?;
        let charts: Vec<_> = sf::charts::objects(self.xml, self.spans, self.table)?
            .into_iter()
            .filter(|(object, _)| edit::is_chart(package.manifest(), object))
            .map(|(object, preview)| (format!("{object}/content.xml"), preview))
            .collect();
        if charts.is_empty() {
            return Ok(bytes);
        }
        let source = OwnedPackage::from_bytes(bytes)?;
        match edit::remove_chart_parts(&source, &charts) {
            // The sheet can go even where its objects have to stay.
            Err(litchi_core::Error::Unsupported(_)) => Ok(source.as_bytes().to_vec()),
            result => result,
        }
    }

    /// Refuse the removal if something still names the sheet.
    pub(super) fn allow(&self, found: Option<String>) -> Result<()> {
        match found {
            Some(what) => invalid(format!(
                "cannot remove the sheet '{}', which {what} still names",
                self.sheet
            )),
            None => Ok(()),
        }
    }

    /// Whether the text without the removed sheet contains a name.
    fn remains(&self, name: &str, quoted: bool) -> bool {
        let sheet = &self.spans[self.table];
        [&self.xml[..sheet.start], &self.xml[sheet.end..]]
            .iter()
            .any(|text| contains(text, name, quoted, &[]))
    }

    fn mentioned(&self, text: &str) -> bool {
        self.mentioned_except(text, &[])
    }

    /// Whether the code of Basic modules names the sheet. The names of
    /// libraries and procedures are other names.
    fn in_code(&self, xml: &str) -> bool {
        self.mentioned_except(
            xml,
            &[
                "Sub ",
                "Function ",
                "sub ",
                "function ",
                "library-embedded ooo:name=\"",
                "library-linked ooo:name=\"",
            ],
        )
    }

    /// Whether the text names the sheet other than right after one of
    /// `others`.
    #[inline(never)]
    fn mentioned_except(&self, text: &str, others: &[&str]) -> bool {
        contains(text, &escape_xml(self.sheet), false, others)
            || contains(text, self.sheet, false, others)
    }

    /// Follow the references outside the removed sheet, or tell which one
    /// cannot be followed. In a chart (`calc` is false) only the elements of
    /// the chart refer to it.
    pub(super) fn leftovers(
        &self,
        xml: &str,
        spans: &[Span],
        calc: bool,
        edits: &mut Vec<Splice>,
    ) -> Result<Option<String>> {
        let sheet = &self.spans[self.table];
        let content = std::ptr::eq(xml, self.xml);
        let name = self.sheet.to_lowercase().replace('\'', "''");
        let mut skipped = 0;
        let mut changes = 0;
        for (index, s) in spans.iter().enumerate() {
            if content && index == self.table
                || content && is_element(s, TABLE, "database-ranges") && s.parent == sheet.parent
            {
                skipped = s.end;
            }
            if s.start < skipped {
                continue;
            }
            if !calc && s.namespace.as_deref() != Some(CHART) {
                continue;
            }
            // An event names a library, a module and a procedure.
            if is_element(s, OFFICE, "scripts") && self.in_code(&xml[s.start..s.end])
                || is_element(s, OFFICE, "event-listeners")
                    && xml[s.start..s.end].contains(&format!(".{}.", escape_xml(self.sheet)))
            {
                return Ok(Some("a macro".to_owned()));
            }
            if is_element(s, TABLE, "tracked-changes") {
                changes = s.end;
            }
            let original = &xml[s.start..s.tag_end];
            let tracked = s.start < changes;
            if !tracked
                && !original.contains("calcext:value")
                && !REFERENCES.iter().any(|part| original.contains(part))
            {
                continue;
            }
            let mut tag = None;
            for (key, value) in tag_parts(original)?.1 {
                let local = key.rsplit(':').next().unwrap_or(&key);
                // Recorded changes count the sheets.
                if tracked
                    && (matches!(local, "table" | "start-table" | "end-table")
                        || local == "position" && original.contains("\"table\""))
                    && value.parse::<usize>().is_ok_and(|at| {
                        let owner = sheet.parent.unwrap_or(0);
                        let tabs = children(self.spans, owner, TABLE, "table");
                        tabs.get(at).is_none_or(|&tab| tab >= self.table)
                    })
                {
                    return Ok(Some("a recorded change".to_owned()));
                }
                if !(key == "calcext:value" || REFERENCES.iter().any(|part| local.contains(part)))
                    || !value.to_lowercase().contains(&name)
                {
                    continue;
                }
                if local == "base-cell-address" {
                    if address_cell(&value)
                        .and_then(|(owner, _)| owner)
                        .is_some_and(|owner| self.is_sheet(&owner))
                    {
                        let new = self.addresses(
                            &value,
                            Change::Rename(&self.neighbour()?),
                            Origin::default(),
                            true,
                        )?;
                        tag = Some(replace(tag.as_deref().unwrap_or(original), &key, &new)?);
                    }
                    continue;
                }
                if self
                    .formula(&value, Change::Drop, Origin::default())
                    .is_ok()
                {
                    continue;
                }
                if content && self.unused(index)? {
                    tag = None;
                    break;
                }
                let mut owner = Some(index);
                let mut what = String::new();
                while let Some(i) = owner {
                    let s = &spans[i];
                    for key in [b"table:name".as_slice(), b"draw:name", b"style:name"] {
                        if let Some(name) = attribute(xml, s, key)? {
                            what = format!(" of {} '{name}'", s.local);
                            break;
                        }
                    }
                    owner = s.parent.filter(|_| what.is_empty());
                }
                let value: String = value.chars().take(120).collect();
                return Ok(Some(format!("{key}=\"{value}\"{what}")));
            }
            if let Some(tag) = tag {
                put(edits, s.start..s.tag_end, tag);
            }
        }
        Ok(None)
    }

    /// Whether only the removed sheet used a validation or an automatic
    /// conditional style.
    fn unused(&self, index: usize) -> Result<bool> {
        let s = &self.spans[index];
        let (s, key) = if is_element(s, TABLE, "content-validation") {
            (s, b"table:name".as_slice())
        } else if let Some(parent) = s.parent.filter(|_| is_element(s, sf::STYLE, "map")) {
            (&self.spans[parent], b"style:name".as_slice())
        } else {
            return Ok(false);
        };
        // An escaped name can be spelled in several ways.
        Ok(attribute(self.xml, s, key)?
            .filter(|name| escape_xml(name) == *name)
            .is_some_and(|name| {
                let own = s.start..s.tag_end;
                let elsewhere = |text: &str| contains(text, &name, true, &[]);
                let sheet = &self.spans[self.table];
                !elsewhere(&self.xml[..own.start])
                    && !elsewhere(&self.xml[own.end..sheet.start.max(own.end)])
                    && !elsewhere(&self.xml[sheet.end..])
            }))
    }
}

/// Whether text contains a name that is not part of a longer word, or, if
/// `quoted`, a whole attribute value.
#[inline(never)]
fn contains(text: &str, name: &str, quoted: bool, others: &[&str]) -> bool {
    let (text, name) = (text.as_bytes(), name.as_bytes());
    !name.is_empty()
        && text.windows(name.len()).enumerate().any(|(at, found)| {
            found == name
                && [at.checked_sub(1), Some(at + name.len())].iter().all(|at| {
                    let near = at.and_then(|at| text.get(at)).copied().unwrap_or(b' ');
                    if quoted {
                        matches!(near, b'"' | b'\'')
                    } else {
                        !(near.is_ascii_alphanumeric() || near == b'_' || !near.is_ascii())
                    }
                })
                && !others
                    .iter()
                    .any(|other| text[..at].ends_with(other.as_bytes()))
        })
}
