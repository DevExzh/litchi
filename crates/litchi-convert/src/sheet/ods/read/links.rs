//! Resolve internal locations only after all sheet and workbook names are known.

use super::*;
use litchi_sheet::formula::{CellRef, Reference, SheetScope, text};
use std::collections::{HashMap, HashSet};

pub(super) fn resolve(book: &mut Workbook, rec: &mut Recorder<'_>) -> Result<()> {
    if !book
        .sheets
        .iter()
        .any(|s| s.hyperlinks.iter().any(|l| l.location.is_some()))
    {
        return Ok(());
    }
    let names: HashSet<_> = book
        .names
        .iter()
        .map(|n| (n.scope, n.name.to_ascii_uppercase()))
        .collect();
    let tabs: HashMap<_, _> = book
        .sheets
        .iter()
        .map(|s| (s.name.clone(), s.name.clone()))
        .collect();
    for (i, sheet) in book.sheets.iter_mut().enumerate() {
        for link in &mut sheet.hyperlinks {
            let Some(fragment) = link.location.as_mut() else {
                continue;
            };
            let key = fragment.to_ascii_uppercase();
            if names.contains(&(NameScope::Sheet(i), key.clone()))
                || names.contains(&(NameScope::Workbook, key))
            {
                continue;
            }
            if let Some(location) = location(fragment, &tabs) {
                *fragment = location;
            } else {
                rec.degraded(
                    Category::Hyperlinks,
                    Location::Cell {
                        sheet: i,
                        row: link.range.first_row,
                        column: link.range.first_column,
                    },
                    Reason::ReferenceNotTranslatable,
                )?;
            }
        }
    }
    Ok(())
}

fn location(fragment: &str, tabs: &HashMap<String, String>) -> Option<String> {
    // A sheet-only link jumps to its first cell. Quoted sheet names use
    // doubled apostrophes, like sheet qualifiers in formula references.
    let sheet = fragment
        .strip_prefix('\'')
        .and_then(|s| s.strip_suffix('\''))
        .map(|s| s.replace("''", "'"));
    let refer = if let Some(name) = tabs.get(sheet.as_deref().unwrap_or(fragment)) {
        Reference {
            scope: SheetScope::Sheet(name.clone()),
            target: Target::Cell(CellRef::new(0, 0, false, false)),
        }
    } else {
        let mut refer = formula::address(fragment)
            .or_else(|e| {
                // Some producers omit the second endpoint's local-sheet dot.
                let (a, b) = fragment.rsplit_once(':').ok_or(e)?;
                formula::address(&format!("{a}:.{b}"))
            })
            .ok()
            .or_else(|| {
                let Expr::Reference(r) = text::parse(fragment).ok()? else {
                    return None;
                };
                Some(r)
            })?;
        if let SheetScope::Sheet(name) = &mut refer.scope {
            name.clone_from(tabs.get(name)?);
        } else if refer.scope != SheetScope::Local {
            return None;
        }
        refer
    };
    if matches!(refer.target, Target::Error) {
        return None;
    }
    Some(text::print(&Expr::Reference(refer)))
}
