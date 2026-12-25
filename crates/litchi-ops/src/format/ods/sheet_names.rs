//! The worksheet names of one snapshot, for finding a sheet by the name a
//! formula writes.

use std::collections::HashMap;
use std::sync::{Mutex, PoisonError};

use litchi_ods::Sheet;
use litchi_ods::model::names::Definition;

use crate::path::vocabulary::caseless_key;

/// The most other spellings that are kept.
const MAX_SPELLINGS: usize = 1024;
/// The position that stands for no sheet in the kept spellings.
const NONE: usize = usize::MAX;

/// The sheet names, and the named ranges that share one. Each snapshot has
/// its own index, so an added, renamed or removed sheet or named range never
/// meets an old one.
///
/// `Straße` and `strasse` can be two sheets of one workbook, although their
/// folded names are equal. The exact name therefore comes first, then the
/// name that differs only in the case of its letters, which is how
/// LibreOffice compares, and the folded name last.
pub(super) struct SheetNames {
    exact: HashMap<String, usize>,
    /// Positions by the lower-case and by the folded name.
    caseless: HashMap<String, usize>,
    /// The answers for names in other spellings, because a batch asks for
    /// the same few again and folding costs more than finding.
    spellings: Mutex<HashMap<String, usize>>,
    ranges: Vec<Range>,
}

/// A named range whose folded name is that of a sheet.
struct Range {
    lowercase: String,
    folded: String,
    /// The sheet that the range is local to.
    scope: Option<String>,
}

impl SheetNames {
    #[cold]
    pub(super) fn new(sheets: &[Sheet], definitions: &[Definition]) -> Self {
        let mut exact = HashMap::with_capacity(sheets.len());
        let mut caseless = HashMap::with_capacity(sheets.len());
        // An insertion replaces an equal name: lower-case names replace
        // folded ones, and the first sheet replaces the next ones.
        for (position, sheet) in sheets.iter().enumerate().rev() {
            exact.insert(sheet.name.clone(), position);
            caseless.insert(caseless_key(&sheet.name), position);
        }
        for (position, sheet) in sheets.iter().enumerate().rev() {
            caseless.insert(lowercase(&sheet.name), position);
        }
        let ranges = definitions
            .iter()
            .filter_map(|definition| {
                let folded = caseless_key(definition.name());
                caseless.contains_key(&folded).then(|| Range {
                    lowercase: lowercase(definition.name()),
                    folded,
                    scope: definition.scope().sheet_name().map(str::to_owned),
                })
            })
            .collect();
        Self {
            exact,
            caseless,
            spellings: Mutex::default(),
            ranges,
        }
    }

    /// The position of the sheet that this name means.
    pub(super) fn find(&self, name: &str) -> Option<usize> {
        if let Some(position) = self.exact.get(name) {
            return Some(*position);
        }
        let mut spellings = self
            .spellings
            .lock()
            .unwrap_or_else(PoisonError::into_inner);
        if let Some(position) = spellings.get(name) {
            return Some(*position).filter(|position| *position != NONE);
        }
        let position = [lowercase, caseless_key]
            .iter()
            .find_map(|form| self.caseless.get(&form(name)).copied());
        if spellings.len() < MAX_SPELLINGS {
            spellings.insert(name.to_owned(), position.unwrap_or(NONE));
        }
        position
    }

    /// Whether `word`, which finds `sheet`, means a named range that a
    /// formula on the sheet `on` can use. A range that only the folded name
    /// finds gives way to a sheet that differs only in case.
    pub(super) fn is_range(&self, word: &str, sheet: &str, on: Option<&str>) -> bool {
        if self.ranges.is_empty() {
            return false;
        }
        let (lower, folded) = (lowercase(word), caseless_key(word));
        let near = lowercase(sheet) == lower;
        self.ranges.iter().any(|range| {
            range.folded == folded
                && (range.lowercase == lower || !near)
                && (range.scope.is_none() || range.scope.as_deref() == on)
        })
    }
}

/// The name with each letter in lower case, whatever stands next to it.
#[inline(never)]
fn lowercase(name: &str) -> String {
    name.chars().flat_map(char::to_lowercase).collect()
}
