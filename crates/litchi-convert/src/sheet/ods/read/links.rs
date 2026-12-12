//! Resolve internal locations only after all sheet and workbook names are known.

use super::*;
use litchi_sheet::formula::{CellRef, Function, Reference, SheetScope, text};
use std::collections::{HashMap, HashSet};

pub(super) fn resolve(book: &mut Workbook, rec: &mut Recorder<'_>) -> Result<()> {
    let renames = sheet_names(book, rec)?;
    if !renames.is_empty() {
        rewrite_references(book, &renames);
    }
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
    // Generated destinations are never valid source identities.
    let generated: HashSet<_> = renames.values().collect();
    let mut tabs: HashMap<_, _> = book
        .sheets
        .iter()
        .filter(|s| !generated.contains(&s.name))
        .map(|s| (s.name.clone(), s.name.clone()))
        .collect();
    tabs.extend(renames);
    for (i, sheet) in book.sheets.iter_mut().enumerate() {
        for mut link in std::mem::take(&mut sheet.hyperlinks) {
            if let Some(fragment) = link.location.as_mut() {
                let key = fragment.to_ascii_uppercase();
                if names.contains(&(NameScope::Sheet(i), key.clone()))
                    || names.contains(&(NameScope::Workbook, key))
                {
                    sheet.hyperlinks.push(link);
                    continue;
                }
                if let Some(location) = location(fragment, &tabs) {
                    *fragment = location;
                } else {
                    rec.dropped(
                        Category::Hyperlinks,
                        Location::Cell {
                            sheet: i,
                            row: link.range.first_row,
                            column: link.range.first_column,
                        },
                        Reason::ReferenceNotTranslatable,
                    )?;
                    continue;
                }
            }
            sheet.hyperlinks.push(link);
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

/// Reserve all valid names first, including names of later worksheets. The
/// source is case-sensitive, so resolve references by exact source spelling.
fn sheet_names(book: &mut Workbook, rec: &mut Recorder<'_>) -> Result<HashMap<String, String>> {
    use litchi_xlsx::sheet::Name;
    let mut used = HashSet::new();
    let mut invalid = Vec::new();
    for (i, s) in book.sheets.iter().enumerate() {
        // XML normalizes literal tab and line endings in attributes, but
        // formulas and names in text nodes would retain them. Reserve only
        // spellings that survive serialization on all Excel routes.
        if s.name.chars().any(char::is_control)
            || s.name.encode_utf16().count() > 31
            || !Name::new(&s.name).is_ok_and(|name| used.insert(name))
        {
            rec.degraded(
                Category::SheetViews,
                Location::Sheet { sheet: i },
                Reason::Approximated,
            )?;
            invalid.push(i);
        }
    }
    let mut renames = HashMap::new();
    let mut next = 1;
    for i in invalid {
        let new = loop {
            let name = format!("Sheet{next}");
            next += 1;
            if used.insert(Name::new(&name).expect("generated worksheet name is valid")) {
                break name;
            }
        };
        let old = std::mem::replace(&mut book.sheets[i].name, new.clone());
        renames.insert(old, new);
    }
    Ok(renames)
}

fn rewrite_references(book: &mut Workbook, renames: &HashMap<String, String>) {
    let rename = |name: &mut String| {
        if let Some(new) = renames.get(name) {
            name.clone_from(new);
        }
    };
    let rewrite = |expr: &mut Expr| {
        expr.walk_mut(&mut |node| {
            let scope = match node {
                Expr::Reference(r) => &mut r.scope,
                Expr::Name(n) | Expr::Call(Function::Custom(n), _) => &mut n.scope,
                _ => return,
            };
            match scope {
                SheetScope::Sheet(name) => rename(name),
                SheetScope::Span(a, b) => {
                    rename(a);
                    rename(b);
                },
                _ => {},
            }
        })
    };
    for name in &mut book.names {
        if let Some(expr) = &mut name.formula {
            rewrite(expr);
        }
    }
    for sheet in &mut book.sheets {
        for cell in &mut sheet.cells {
            if let Some(f) = &mut cell.formula {
                rewrite(&mut f.expr);
            }
        }
        for cf in &mut sheet.conditional_formats {
            match &mut cf.rule {
                CfRule::Expression(e) => rewrite(e),
                CfRule::CellIs { formulas, .. } => formulas.iter_mut().for_each(rewrite),
                CfRule::Top { .. } => {},
            }
        }
    }
}
