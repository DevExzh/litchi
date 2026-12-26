//! An estimate of what replaying a DOCX dump charges to the history limit.
//!
//! A step of the replay keeps the main part before and after it, so its
//! charge grows with the content that the items before it have created.
use super::super::BatchItem;
use crate::format::docx::stories::LIMIT;

/// The main part of a new document.
const BLANK: usize = 8192;

/// The bytes an item adds to the main part, never too few.
fn added(item: &BatchItem<'_>) -> usize {
    let (mut bytes, mut rows, mut cols) = (256, 0, 0);
    for (key, value) in item.props.iter().flat_map(|props| props.iter()) {
        let count = |n: &mut usize| *n = value.to_string().parse().unwrap_or(0);
        match (key.as_str(), value.as_text()) {
            ("text", Some(text)) => {
                // An entity, or an element between two runs of text.
                let marks = text.bytes().filter(|b| b"&<>\"'\t\n\r".contains(b));
                bytes += text.len() + marks.count() * 64;
            },
            ("rows", _) => count(&mut rows),
            ("cols", _) => count(&mut cols),
            // A font or a border names its value once per script or side.
            (_, text) => bytes += 128 + text.map_or(0, str::len) * 6,
        }
    }
    bytes + rows.saturating_mul(cols).saturating_mul(160)
}

/// The history of these items, the setting of even pages and the import.
pub(super) fn estimate(items: &[BatchItem<'_>], even: usize) -> usize {
    let (mut main, mut spent) = (BLANK, 0_usize);
    let mut appending = false;
    for item in items {
        // A style or a list grows its own part, which no step keeps.
        let place = item.parent.as_deref().or(item.path.as_deref());
        let outside =
            place.is_some_and(|at| at.starts_with("/styles") || at.starts_with("/numbering"));
        let new = if outside { 0 } else { added(item) };
        main += new;
        let content =
            item.command == "add" && matches!(item.kind.as_deref(), Some("paragraph" | "run"));
        let body = item
            .parent
            .as_deref()
            .is_some_and(|parent| !parent.starts_with("/body/tbl["));
        // Additions at the end of the body share one step until another
        // command follows. One in a cell keeps only the bytes it inserts.
        let step = if content && (appending || !body) {
            new
        } else {
            2 * main
        };
        appending = content && body;
        spent = spent.saturating_add(step);
    }
    // The import keeps its own text beside both states of the main part.
    spent.saturating_add((1 + even) * 2 * main + 2 * LIMIT)
}
