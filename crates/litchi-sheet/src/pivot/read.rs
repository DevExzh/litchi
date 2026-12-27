//! Selection and label accounting shared by Excel pivot readers.

use std::sync::atomic::{AtomicUsize, Ordering};
use std::sync::{Arc, OnceLock};

/// A navigation or worksheet read owns one allowance. A view that cannot
/// fit keeps its binding and leaves the allowance for smaller views.
#[derive(Debug)]
pub struct LabelBudget(OnceLock<Arc<AtomicUsize>>);

impl Default for LabelBudget {
    fn default() -> Self {
        Self::new()
    }
}

impl LabelBudget {
    pub const fn new() -> Self {
        Self(OnceLock::new())
    }

    // Only pivot reads allocate a shared counter. The query and all
    // worksheet iterators it starts draw from this same counter.
    fn counter(&self) -> &Arc<AtomicUsize> {
        self.0
            .get_or_init(|| Arc::new(AtomicUsize::new(32 * 1024 * 1024)))
    }

    /// Count every referenced name before making any copies. Charge at
    /// least a string slot even for empty labels and synthetic field names.
    pub fn admit(
        &self,
        names: &[String],
        indexes: &mut dyn Iterator<Item = u32>,
        captions: &mut dyn Iterator<Item = usize>,
    ) -> bool {
        let mut bytes = 0usize;
        let mut add = |len: usize| {
            bytes = bytes.saturating_add(len.max(size_of::<String>()));
        };
        for name in names {
            add(name.len());
        }
        for i in indexes {
            add(names.get(i as usize).map_or(0, String::len));
        }
        for len in captions {
            add(len);
        }
        self.counter()
            .fetch_update(Ordering::Relaxed, Ordering::Relaxed, |n| {
                n.checked_sub(bytes)
            })
            .is_ok()
    }
}

impl Clone for LabelBudget {
    fn clone(&self) -> Self {
        Self(OnceLock::from(Arc::clone(self.counter())))
    }
}

/// Select positions before opening parts, including for a direct lookup
/// of the last view. A mapped iterator can run the decoder on skipped items.
pub struct Reports<'a, E, T = super::Report> {
    positions: std::ops::Range<usize>,
    load: Box<dyn Fn(usize) -> Result<T, E> + Send + Sync + 'a>,
}

impl<'a, E, T> Reports<'a, E, T> {
    pub fn new(count: usize, load: impl Fn(usize) -> Result<T, E> + Send + Sync + 'a) -> Self {
        Self {
            positions: 0..count,
            load: Box::new(load),
        }
    }

    pub fn project<U: 'a, F: From<E>>(self, project: fn(usize, T) -> U) -> Reports<'a, F, U>
    where
        E: 'a,
        T: 'a,
    {
        Reports {
            positions: self.positions,
            load: Box::new(move |i| Ok(project(i, (self.load)(i)?))),
        }
    }
}

impl<E, T> Iterator for Reports<'_, E, T> {
    type Item = Result<T, E>;
    fn next(&mut self) -> Option<Self::Item> {
        self.nth(0)
    }
    fn nth(&mut self, n: usize) -> Option<Self::Item> {
        self.positions.nth(n).map(|i| (self.load)(i))
    }
    fn size_hint(&self) -> (usize, Option<usize>) {
        self.positions.size_hint()
    }
}

impl<E, T> ExactSizeIterator for Reports<'_, E, T> {}

/// The workbook, the sheet and the rest of a reference such as
/// `'[Book.xlsx]My sheet'!Name`. The quotes may also start after the workbook.
#[inline(never)]
pub fn split_source(text: &str) -> (Option<&str>, Option<String>, &str) {
    let Some((owner, rest)) = text.rsplit_once('!') else {
        return (None, None, text);
    };
    let owner = owner.trim();
    // A sheet name has no brackets.
    let (book, sheet) = match owner.rsplit_once(']') {
        Some((book, sheet)) => (book.rsplit_once('[').map(|(_, book)| book), sheet),
        None => (None, owner),
    };
    let sheet = match sheet.strip_suffix('\'') {
        Some(sheet) => sheet.strip_prefix('\'').unwrap_or(sheet).replace("''", "'"),
        None => sheet.to_owned(),
    };
    (book, Some(sheet), rest)
}

/// The second argument in the text after an opening parenthesis.
#[inline(never)]
pub fn second_argument(text: &str) -> Option<&str> {
    let mut quote = None;
    let mut depth = 0u32;
    let mut start = None;
    for (at, c) in text.char_indices() {
        if quote.is_some() {
            if quote == Some(c) {
                quote = None;
            }
            continue;
        }
        match c {
            '"' | '\'' => quote = Some(c),
            '(' | '{' | '[' => depth += 1,
            '}' | ']' => depth = depth.checked_sub(1)?,
            ')' if depth > 0 => depth -= 1,
            ',' | ')' if depth == 0 => {
                if let Some(start) = start {
                    return Some(text[start..at].trim());
                }
                if c == ')' {
                    return None;
                }
                start = Some(at + 1);
            },
            _ => {},
        }
    }
    None
}
