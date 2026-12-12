//! Resolve internal locations only after all sheet and workbook names are known.

use super::*;
use litchi_sheet::formula::{CellRef, Function, Reference, SheetScope, text};
use std::collections::{HashMap, HashSet};

pub(super) fn resolve(
    book: &mut Workbook,
    cell_destinations: bool,
    target: FileFormat,
    rec: &mut Recorder<'_>,
) -> Result<()> {
    let renames = sheet_names(book, target, rec)?;
    let bind_cells = cell_destinations || !renames.is_empty();
    if !bind_cells
        && book.names.is_empty()
        && book
            .sheets
            .iter()
            .all(|sheet| sheet.conditional_formats.is_empty() && sheet.hyperlinks.is_empty())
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
    tabs.extend(renames.clone());
    rewrite_references(book, bind_cells, &renames, &tabs, &names, rec)?;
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
fn sheet_names(
    book: &mut Workbook,
    target: FileFormat,
    rec: &mut Recorder<'_>,
) -> Result<HashMap<String, String>> {
    use litchi_xlsx::sheet::Name;
    let mut used = HashSet::new();
    let mut invalid = Vec::new();
    for (i, s) in book.sheets.iter().enumerate() {
        // XML normalizes literal tab and line endings in attributes, but
        // formulas and names in text nodes would retain them. Reserve only
        // spellings that survive serialization on all Excel routes.
        // The native workbook catalogue reads the XML spelling of a
        // tab name, while Excel decodes Xstring escapes. Give ambiguous
        // names a single identity for both readers and their formulas.
        let escaped = target == FileFormat::Xlsx
            && s.name.as_bytes().windows(7).any(|v| {
                v.starts_with(b"_x") && v[6] == b'_' && v[2..6].iter().all(u8::is_ascii_hexdigit)
            });
        if escaped
            || s.name.chars().any(char::is_control)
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

fn rewrite_references(
    book: &mut Workbook,
    bind_cells: bool,
    renames: &HashMap<String, String>,
    tabs: &HashMap<String, String>,
    names: &HashSet<(NameScope, String)>,
    rec: &mut Recorder<'_>,
) -> Result<()> {
    let rename = |name: &mut String| {
        if let Some(new) = renames.get(name) {
            name.clone_from(new);
        }
    };
    let mut rewrite = |expr: &mut Expr, scope: NameScope, loc: Location| -> Result<()> {
        let mut formula_loss = false;
        let mut link_loss = false;
        expr.walk_mut(&mut |node| {
            if let Expr::Call(Function::Named(function), args) = node {
                let named = |key: &str| {
                    let key = key.to_ascii_uppercase();
                    names.contains(&(scope, key.clone()))
                        || names.contains(&(NameScope::Workbook, key))
                };
                match function.as_str() {
                    "ADDRESS" => match args.get_mut(4) {
                        Some(Expr::Text(name)) => {
                            if let Some(new) = tabs.get(name) {
                                name.clone_from(new);
                            } else {
                                formula_loss = true;
                            }
                        },
                        Some(_) => formula_loss = true,
                        None => {},
                    },
                    "INDIRECT" => match args.first_mut() {
                        // INDIRECT interprets text in the caller's formula
                        // dialect. Rewriting it as a hyperlink can turn an
                        // invalid expression into a reference to a real cell.
                        Some(Expr::Text(_)) => formula_loss = true,
                        // walk_mut visits the nested ADDRESS first.
                        Some(Expr::Call(Function::Named(inner), _)) if inner == "ADDRESS" => {},
                        _ => formula_loss = true,
                    },
                    "HYPERLINK" => match args.first_mut() {
                        Some(Expr::Text(uri)) => {
                            if let Some(key) = uri.strip_prefix('#')
                                && !named(key)
                            {
                                if let Some(new) = location(key, tabs) {
                                    *uri = format!("#{new}");
                                } else {
                                    link_loss = true;
                                }
                            }
                        },
                        _ => link_loss = true,
                    },
                    _ => {},
                }
            }
            if renames.is_empty() {
                return;
            }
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
        });
        if formula_loss {
            rec.degraded(Category::Formulas, loc, Reason::ReferenceNotTranslatable)?;
        }
        if link_loss {
            rec.degraded(Category::Hyperlinks, loc, Reason::ReferenceNotTranslatable)?;
        }
        Ok(())
    };
    for name in &mut book.names {
        if let Some(expr) = &mut name.formula {
            rewrite(expr, name.scope, Location::Document)?;
        }
    }
    for (i, sheet) in book.sheets.iter_mut().enumerate() {
        let scope = NameScope::Sheet(i);
        if bind_cells {
            for cell in &mut sheet.cells {
                if let Some(f) = &mut cell.formula {
                    rewrite(
                        &mut f.expr,
                        scope,
                        Location::Cell {
                            sheet: i,
                            row: cell.row,
                            column: cell.column,
                        },
                    )?;
                }
            }
        }
        for cf in &mut sheet.conditional_formats {
            let loc = Location::Sheet { sheet: i };
            match &mut cf.rule {
                CfRule::Expression(e) => rewrite(e, scope, loc)?,
                CfRule::CellIs { formulas, .. } => {
                    for e in formulas {
                        rewrite(e, scope, loc)?;
                    }
                },
                CfRule::Top { .. } => {},
            }
        }
    }
    Ok(())
}
