//! The worksheet names of one snapshot, for finding a sheet by the name a
//! formula writes.

use std::collections::HashMap;

use caseless::Caseless as _;
use litchi_ods::Sheet;
use litchi_ods::model::names::Definition;
use unicode_normalization::UnicodeNormalization as _;

/// Sheet names by their folded form. Each snapshot has its own index, so an
/// added, renamed or removed sheet or named range never meets an old one.
pub(super) struct SheetNames {
    /// Positions by folded name, and by the exact name beyond ASCII, which
    /// is costly to fold.
    positions: HashMap<String, usize>,
    /// Sheets whose name a named range has too, with the sheet that the
    /// range is local to.
    ranges: Vec<(usize, Option<String>)>,
}

impl SheetNames {
    #[cold]
    pub(super) fn new(sheets: &[Sheet], definitions: &[Definition]) -> Self {
        let mut names = Self {
            positions: HashMap::with_capacity(sheets.len()),
            ranges: Vec::new(),
        };
        for (position, sheet) in sheets.iter().enumerate() {
            names.insert(folded(&sheet.name), position);
            if !sheet.name.is_ascii() {
                names.insert(sheet.name.clone(), position);
            }
        }
        for definition in definitions {
            if let Some(position) = names.find(definition.name()) {
                let scope = definition.scope().sheet_name();
                names.ranges.push((position, scope.map(str::to_owned)));
            }
        }
        names
    }

    #[inline(never)]
    fn insert(&mut self, name: String, position: usize) {
        self.positions.entry(name).or_insert(position);
    }

    /// The position of the sheet with this name, compared without case.
    pub(super) fn find(&self, name: &str) -> Option<usize> {
        if !name.is_ascii()
            && let Some(position) = self.positions.get(name)
        {
            return Some(*position);
        }
        self.positions.get(&folded(name)).copied()
    }

    /// Whether a named range that the sheet `on` can use has the name of the
    /// sheet at `position`.
    pub(super) fn is_range(&self, position: usize, on: Option<&str>) -> bool {
        self.ranges
            .iter()
            .any(|(sheet, scope)| *sheet == position && (scope.is_none() || scope.as_deref() == on))
    }
}

/// The name in the form that `Case::Caseless` compares.
#[inline(never)]
fn folded(name: &str) -> String {
    if name.is_ascii() {
        name.to_ascii_lowercase()
    } else {
        name.nfd().default_case_fold().nfd().collect()
    }
}
