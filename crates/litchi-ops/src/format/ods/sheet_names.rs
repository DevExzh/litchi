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

/// Sheet names by their exact and their folded form. Each snapshot has its
/// own index, so an added, renamed or removed sheet or named range never
/// meets an old one.
pub(super) struct SheetNames {
    positions: HashMap<String, usize>,
    /// The answers for names in other spellings, because a batch asks for
    /// the same few again and folding costs more than finding.
    spellings: Mutex<HashMap<String, usize>>,
    /// Sheets whose name a named range has too, with the sheet that the
    /// range is local to.
    ranges: Vec<(usize, Option<String>)>,
}

impl SheetNames {
    #[cold]
    pub(super) fn new(sheets: &[Sheet], definitions: &[Definition]) -> Self {
        let mut names = Self {
            positions: HashMap::with_capacity(sheets.len()),
            spellings: Mutex::default(),
            ranges: Vec::new(),
        };
        // The first of equal names stays.
        for (position, sheet) in sheets.iter().enumerate().rev() {
            for name in [caseless_key(&sheet.name), sheet.name.clone()] {
                names.positions.insert(name, position);
            }
        }
        for definition in definitions {
            let position = names.positions.get(&caseless_key(definition.name()));
            if let Some(&position) = position {
                let scope = definition.scope().sheet_name();
                names.ranges.push((position, scope.map(str::to_owned)));
            }
        }
        names
    }

    /// The position of the sheet with this name, compared without case.
    pub(super) fn find(&self, name: &str) -> Option<usize> {
        if let Some(position) = self.positions.get(name) {
            return Some(*position);
        }
        let mut spellings = self
            .spellings
            .lock()
            .unwrap_or_else(PoisonError::into_inner);
        if let Some(position) = spellings.get(name) {
            return Some(*position).filter(|position| *position != NONE);
        }
        let position = self.positions.get(&caseless_key(name)).copied();
        if spellings.len() < MAX_SPELLINGS {
            spellings.insert(name.to_owned(), position.unwrap_or(NONE));
        }
        position
    }

    /// Whether a named range that the sheet `on` can use has the name of the
    /// sheet at `position`.
    pub(super) fn is_range(&self, position: usize, on: Option<&str>) -> bool {
        self.ranges
            .iter()
            .any(|(sheet, scope)| *sheet == position && (scope.is_none() || scope.as_deref() == on))
    }
}
