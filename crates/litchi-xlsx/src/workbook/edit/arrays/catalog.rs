//! Resolve worksheet, defined-name and table identities at the old coordinates.

use super::presence::Binding;
use super::{Action, Address, Edits, Rect, Staged, Workbook, WorksheetKind, writes};
use crate::raw::{DefinedName, reference_edit::SheetOrder};
use crate::workbook::{SourceBackedWorkbook, name_use, worksheet::TablePart};
use litchi_sheet::formula::results::Sources;
use litchi_sheet::names::{NameScope, NameTable};
use std::cell::OnceCell;
use std::collections::BTreeMap;

pub(super) enum Source<'a> {
    Package(&'a Workbook, &'a Edits),
    Stream(
        &'a SourceBackedWorkbook,
        &'a BTreeMap<usize, BTreeMap<Address, Action>>,
    ),
}

pub(super) struct Catalog<'a> {
    book: Source<'a>,
    names: OnceCell<NameTable>,
    replacement: Option<&'a [DefinedName]>,
    revised: OnceCell<NameTable>,
    tables: OnceCell<Option<Vec<(usize, TablePart)>>>,
    staged: Option<&'a Staged>,
    order: Option<&'a SheetOrder<'a>>,
}

impl<'a> Catalog<'a> {
    pub(super) fn new(
        book: Source<'a>,
        replacement: Option<&'a [DefinedName]>,
        staged: Option<&'a Staged>,
        order: Option<&'a SheetOrder<'a>>,
    ) -> Self {
        Self {
            book,
            replacement,
            staged,
            order,
            names: OnceCell::new(),
            revised: OnceCell::new(),
            tables: OnceCell::new(),
        }
    }

    // A scalar input on another sheet is independent if no edit targets
    // that sheet and there is no formula there to propagate a change.
    pub(super) fn unchanged(&self, owner: usize, word: &str, binding: Binding) -> bool {
        let Source::Package(book, edits) = self.book else {
            return false;
        };
        if self.staged.is_some() || self.replacement.is_some() {
            return false;
        }
        let quiet = |name: &str| {
            book.sheet(name).is_ok_and(|sheet| {
                sheet.is_some_and(|s| {
                    s.position() == owner
                        || (!edits.contains_key(&s.position()) && !super::has_formulas(&s, book))
                })
            })
        };
        match binding {
            Binding::Sheet => return quiet(word),
            Binding::Function => {
                return self
                    .definition(NameScope::Sheet(owner), word, true)
                    .is_none();
            },
            Binding::Name => {},
        }
        let Some((_, body)) = self.definition(NameScope::Sheet(owner), word, true) else {
            return false;
        };
        use litchi_sheet::formula::{Expr, SheetScope, text};
        matches!(&text::parse(body),Ok(Expr::Reference(r)) if matches!(&r.scope,SheetScope::Sheet(name) if quiet(name)))
    }

    fn tables(&self) -> Option<&[(usize, TablePart)]> {
        self.tables
            .get_or_init(|| {
                let mut found = Vec::new();
                match self.book {
                    Source::Package(book, _) => {
                        for sheet in book
                            .sheets()
                            .filter(|s| s.kind() == WorksheetKind::Worksheet)
                        {
                            for part in sheet.tables().ok()? {
                                found.push((sheet.position(), part));
                            }
                        }
                    },
                    Source::Stream(book, _) => {
                        for sheet in book
                            .sheets()
                            .ok()?
                            .filter(|s| s.kind() == WorksheetKind::Worksheet)
                        {
                            for part in sheet.tables().ok()? {
                                found.push((sheet.position(), part));
                            }
                        }
                    },
                }
                Some(found)
            })
            .as_deref()
    }
}

impl Sources for Catalog<'_> {
    fn sheet(&self, name: &str) -> Option<usize> {
        match self.book {
            Source::Package(b, _) => b.sheet(name).ok().flatten().map(|s| s.position()),
            Source::Stream(b, _) => b.sheet_names().position(|s| same(s, name)),
        }
    }

    fn definition(&self, scope: NameScope, name: &str, global: bool) -> Option<(NameScope, &str)> {
        let old = match self.book {
            Source::Package(b, _) => b.defined_names(),
            Source::Stream(b, _) => b.defined_names(),
        };
        if old.is_empty() {
            return None;
        }
        let binding = self
            .names
            .get_or_init(|| name_use::table(old))
            .lookup(name, scope, global)?;
        let body = &old[binding.ordinal].reference;
        if let Some(new) = self.replacement {
            let after = self
                .revised
                .get_or_init(|| name_use::table(new))
                .lookup(name, scope, global)?;
            if after.scope != binding.scope || new[after.ordinal].reference != *body {
                return None;
            }
        }
        Some((binding.scope, body))
    }

    fn table(&self, owner: (usize, Address), reference: &str) -> Option<(usize, Rect)> {
        let (name, selector) = reference.split_at(reference.find('[').unwrap_or(reference.len()));
        let mut matching = self.tables()?.iter().filter(|(sheet, part)| {
            let t = part.table();
            if name.is_empty() {
                *sheet == owner.0 && t.range().is_ok_and(|r| r.contains(owner.1))
            } else {
                same(&t.display_name, name) || same(&t.name, name)
            }
        });
        let (tab, part) = matching.next()?;
        if matching.next().is_some() {
            return None;
        }
        let table = part.table();
        if let (Some(stage), Source::Package(book, _)) = (self.staged, &self.book) {
            let uri = litchi_opc::PackURI::new(part.part_name()).ok()?;
            if stage.blob(&uri).ok()? != book.inner.package.get_part(&uri).ok()?.blob() {
                return None;
            }
        }
        let area = table.range().ok()?;
        Some((*tab, select(table, owner.1, selector).unwrap_or(area)))
    }

    fn span_changed(&self, first: usize, last: usize) -> bool {
        self.order.is_some_and(|order| order.affects(first, last))
    }

    fn text_changed(&self, sheet: usize, area: Rect) -> bool {
        // Adding a tab inside a span changes the sum but leaves its
        // expression intact. Only inspect formulas whose text is read.
        if let (Some(order), Source::Package(book, _)) = (self.order, &self.book) {
            let Ok(Some(tab)) = book.sheet(sheet) else {
                return true;
            };
            let Ok(store) = tab.store() else { return true };
            for entry in store.entries_in(area) {
                use litchi_sheet::formula::{Expr, SheetScope, text};
                let super::Cell::Formula(f) = &entry.cell else {
                    continue;
                };
                if !f.text().contains(':') || !f.text().contains('!') {
                    continue;
                }
                let Ok(expr) = text::parse(f.text()) else {
                    return true;
                };
                let mut changed = false;
                expr.walk(&mut |node| {
                    if let Expr::Reference(r) = node
                        && let SheetScope::Span(first, last) = &r.scope
                    {
                        changed |= self
                            .sheet(first)
                            .zip(self.sheet(last))
                            .is_none_or(|(a, b)| order.rewrites(a, b));
                    }
                });
                if changed {
                    return true;
                }
            }
        }
        let changes = match self.book {
            Source::Package(_, edits) => edits.get(&sheet).map(|actions| &actions.cells),
            Source::Stream(_, plans) => plans.get(&sheet),
        };
        changes.is_some_and(|cells| {
            cells
                .range(area.start()..)
                .take_while(|(at, _)| at.row().get() < area.end().0)
                .any(|(at, action)| area.contains(*at) && writes(action))
        })
    }
}

// Parse innermost bracket fields. The apostrophe quotes a literal special
// character, and spaces inside a column caption are significant.
fn select(table: &crate::table::Table, owner: Address, selector: &str) -> Option<Rect> {
    let mut columns = None;
    let mut flags = 0;
    let mut chars = selector.char_indices();
    while let Some((i, ch)) = chars.next() {
        if ch != '[' {
            continue;
        }
        let field = &selector[i + 1..];
        if field.starts_with('[') {
            continue;
        }
        if field.starts_with('@') {
            flags |= 8;
        }
        if field.starts_with("@[") {
            continue;
        }
        let mut end = None;
        while let Some((j, c)) = chars.next() {
            match c {
                '\'' => {
                    chars.next()?;
                },
                ']' => {
                    end = Some(j);
                    break;
                },
                _ => {},
            }
        }
        let raw = &selector[i + 1..end?];
        if raw.eq_ignore_ascii_case("#All") {
            flags |= 7;
        } else if raw.eq_ignore_ascii_case("#Data") {
            flags |= 2;
        } else if raw.eq_ignore_ascii_case("#Headers") {
            flags |= 1;
        } else if raw.eq_ignore_ascii_case("#Totals") {
            flags |= 4;
        } else if raw.eq_ignore_ascii_case("#This Row") {
            flags |= 8;
        } else if !raw.is_empty() {
            let raw = raw.strip_prefix('@').unwrap_or(raw);
            let unescaped;
            let name = if raw.contains('\'') {
                let mut chars = raw.chars();
                let mut value = String::new();
                while let Some(c) = chars.next() {
                    value.push(if c == '\'' { chars.next()? } else { c });
                }
                unescaped = value;
                &unescaped
            } else {
                raw
            };
            let col = table.columns.iter().position(|c| same(&c.name, name))? as u32;
            let (lo, hi) = columns.unwrap_or((col, col));
            columns = Some((lo.min(col), hi.max(col)));
        }
    }
    let full = table.range().ok()?;
    let rows = match flags {
        0 | 2 => table.data_range().ok()??,
        1 => table.header_range().ok()??,
        4 => table.totals_range().ok()??,
        8 if (full.start().row().get()..full.end().0).contains(&owner.row().get()) => {
            Rect::single(owner)
        },
        _ => full,
    };
    let first = full.start().column().get();
    let (lo, hi) = columns.unwrap_or((0, full.columns() - 1));
    Rect::at(
        rows.start().row().get(),
        first + lo,
        rows.end().0,
        first + hi + 1,
    )
    .ok()
}

fn same(a: &str, b: &str) -> bool {
    if a.is_ascii() && b.is_ascii() {
        a.eq_ignore_ascii_case(b)
    } else {
        a == b || crate::sheet::equivalent(a, b)
    }
}
