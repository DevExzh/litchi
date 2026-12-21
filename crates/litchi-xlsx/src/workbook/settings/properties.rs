//! Direct attributes of workbookPr, workbookProtection and calcPr.

use super::{Commit, OP, guard, splice, unsupported};
use crate::{EditOptions, Package, Result, part_edit::Staged, workbook::SourceBackedWorkbook};
use quick_xml::events::BytesStart;
use std::ops::Range;

/// How embedded objects are displayed (ECMA-376 §18.18.48).
#[derive(Clone, Copy, Debug, PartialEq, Eq)]
pub enum ShowObjects {
    /// Display each embedded object.
    All,
    /// Display a placeholder for each object.
    Placeholders,
    /// Hide all objects.
    None,
}

impl ShowObjects {
    /// The `SpreadsheetML` attribute value.
    pub fn as_str(self) -> &'static str {
        match self {
            Self::All => "all",
            Self::Placeholders => "placeholders",
            Self::None => "none",
        }
    }
}

/// Explicit workbook flags. Absent fields leave existing attributes alone.
#[derive(Clone, Copy, Debug, Default, PartialEq, Eq)]
pub struct Flags {
    /// Date compatibility flag, independent of the stored date1904 attribute.
    pub date_compatibility: Option<bool>,
    /// Filter personal information when saving in Excel.
    pub filter_privacy: Option<bool>,
    /// Visibility of embedded objects.
    pub show_objects: Option<ShowObjects>,
    /// Restrict changes to the sheet catalog.
    pub lock_structure: Option<bool>,
    /// Restrict changes to window geometry.
    pub lock_windows: Option<bool>,
}

/// Directly stored workbook properties, without inferred defaults.
#[derive(Debug, Default)]
#[non_exhaustive]
pub struct Properties {
    /// Workbook display, privacy and lock flags.
    pub flags: Flags,
    /// Keep a backup on save.
    pub backup_file: Option<bool>,
    /// Workbook code name.
    pub code_name: Option<String>,
    /// Recalculate the workbook on load.
    pub full_calc_on_load: Option<bool>,
    /// Formula reference notation, A1 or R1C1.
    pub ref_mode: Option<&'static str>,
}

static KEYS: [&str; 5] = [
    "dateCompatibility",
    "filterPrivacy",
    "showObjects",
    "lockStructure",
    "lockWindows",
];

impl Flags {
    // ECMA-376 §18.2.29 gives both advisory locks a default of false.
    // Compare those defaults without materializing them in the source.
    fn effective(self) -> [Option<&'static str>; 5] {
        Self {
            lock_structure: Some(self.lock_structure.unwrap_or(false)),
            lock_windows: Some(self.lock_windows.unwrap_or(false)),
            ..self
        }
        .lexical()
    }

    fn lexical(self) -> [Option<&'static str>; 5] {
        let bit = |b| if b { "1" } else { "0" };
        [
            self.date_compatibility.map(bit),
            self.filter_privacy.map(bit),
            self.show_objects.map(ShowObjects::as_str),
            self.lock_structure.map(bit),
            self.lock_windows.map(bit),
        ]
    }
}

#[derive(Default)]
pub(super) struct Attributes {
    pub(super) editing: bool,
    data: Properties,
    spans: [Range<usize>; 5],
}

impl Attributes {
    pub(super) fn collect(&mut self, xml: &[u8], at: usize, tag: &BytesStart<'_>) -> Result<()> {
        let invalid = || unsupported("ambiguous workbook property");
        let editing = self.editing;
        let read = |key: &str, span: Option<&mut Range<usize>>| {
            let range = guard::attribute(xml, at, tag, key.as_bytes())?;
            if let Some(span) = span {
                *span = range.clone();
            }
            if range.is_empty() {
                return Ok(None);
            }
            let raw = std::str::from_utf8(&xml[range]).map_err(|_| invalid())?;
            quick_xml::escape::unescape(raw)
                .map(Some)
                .map_err(|_| invalid())
        };
        // Invalid scalar values are local to their field on read. Editing
        // still requires an unambiguous span and a valid original value.
        let mut field = |i: usize| {
            let result = read(KEYS[i], Some(&mut self.spans[i]));
            if editing {
                result
            } else {
                Ok(result.unwrap_or_default())
            }
        };
        let optional = |key: &str| read(key, None).ok().flatten();
        let flag = |v: Option<std::borrow::Cow<'_, str>>| {
            let parsed = v
                .as_deref()
                .and_then(|s| super::calculation::boolean(s.trim_matches([' ', '\t', '\r', '\n'])));
            if editing && v.is_some() && parsed.is_none() {
                Err(invalid())
            } else {
                Ok(parsed)
            }
        };
        let f = &mut self.data.flags;
        match tag.local_name().as_ref() {
            b"workbookPr" => {
                f.date_compatibility = flag(field(0)?)?;
                f.filter_privacy = flag(field(1)?)?;
                f.show_objects = match field(2)?.as_deref() {
                    Some("all") => Some(ShowObjects::All),
                    Some("placeholders") => Some(ShowObjects::Placeholders),
                    Some("none") => Some(ShowObjects::None),
                    Some(_) if editing => return Err(invalid()),
                    _ => None,
                };
                if !editing {
                    self.data.backup_file = flag(optional("backupFile"))?;
                    self.data.code_name = optional("codeName").map(|s| s.into_owned());
                }
            },
            b"workbookProtection" => {
                f.lock_structure = flag(field(3)?)?;
                f.lock_windows = flag(field(4)?)?;
            },
            b"calcPr" if !editing => {
                self.data.full_calc_on_load = flag(optional("fullCalcOnLoad"))?;
                self.data.ref_mode = match optional("refMode").as_deref() {
                    Some("A1") => Some("A1"),
                    Some("R1C1") => Some("R1C1"),
                    _ => None,
                };
            },
            _ => {},
        }
        Ok(())
    }
}

impl Properties {
    fn read(xml: &[u8], sheets: usize) -> Self {
        let mut attrs = Attributes::default();
        if guard::properties(xml, sheets, &mut attrs).is_ok() {
            attrs.data
        } else {
            Self::default()
        }
    }
}

impl SourceBackedWorkbook {
    /// Explicit settings of a workbook with unambiguous direct properties.
    pub fn workbook_properties(&self) -> Result<Properties> {
        let data = self.source_backed_package()?.main_document_part()?.data()?;
        Ok(Properties::read(data.as_bytes(), self.len()))
    }
}

impl Package {
    /// Explicit settings of a workbook with unambiguous direct properties.
    pub fn workbook_properties(&self) -> Result<Properties> {
        Ok(Properties::read(
            self.opc().main_document_part()?.blob(),
            self.workbook_ref().len(),
        ))
    }

    /// Set direct workbook flags without changing cell data or password metadata.
    ///
    /// # Errors
    /// Refuses shared or ambiguous owners, password-protected workbooks and signed changes.
    pub fn set_workbook_flags(&self, flags: Flags, options: EditOptions) -> Result<Commit> {
        let mut staged = Staged::new_with_options(self, OP, options)?;
        let main = guard::owner(self.opc())?;
        let xml = main.blob();
        let mut attrs = Attributes {
            editing: true,
            ..Default::default()
        };
        let layout = guard::properties(xml, self.workbook_ref().len(), &mut attrs)?;
        let mut edits = Vec::new();
        let old = attrs.data.flags.effective();
        let new = flags.lexical();
        // ECMA-376 §18.2.27–29. Both missing elements can share an insertion point.
        for (name, keys) in [("workbookPr", 0..3), ("workbookProtection", 3..5)] {
            let mut added = String::new();
            let mut insert = 0;
            for i in keys {
                let Some(v) = new[i].filter(|_| new[i] != old[i]) else {
                    continue;
                };
                let span = attrs.spans[i].clone();
                if span.is_empty() {
                    insert = span.start;
                    added.push_str(&format!(" {}=\"{v}\"", KEYS[i]));
                } else {
                    edits.push((span, v.to_owned()));
                }
            }
            if !added.is_empty() {
                if insert == 0 {
                    let at = layout.insert_at(name.as_bytes())?;
                    edits.push((at..at, format!("<{}{name}{added}/>", layout.prefix)));
                } else {
                    edits.push((insert..insert, added));
                }
            }
        }
        if !edits.is_empty() {
            staged.replace_blob(main.partname(), splice(xml, edits)?)?;
        }
        let commit = Commit::new(staged.commit()?);
        let after = commit.package().workbook_properties()?.flags.effective();
        if new.iter().zip(after).any(|(n, a)| n.is_some() && *n != a) {
            return Err(unsupported("workbook flags did not survive publication"));
        }
        Ok(commit)
    }
}
