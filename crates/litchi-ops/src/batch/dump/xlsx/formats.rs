//! Optional column number formats share the width command. Layout and
//! cell formatting have priority, even when a width spans several formats.
use super::{Band, Out, SemanticLimits, history};
use std::collections::HashMap;

#[derive(Default)]
pub(in crate::batch::dump) struct Formats {
    omitted: super::Omissions,
    replacements: HashMap<String, Vec<Band>>,
}

impl Formats {
    pub(super) fn record(&mut self, layout: &Band, bands: Vec<Band>) {
        let mut kept = false;
        for part in &bands {
            if part.format.is_some() {
                kept = true;
                self.omitted.count(
                    layout.sheet,
                    "column number formats at the replay limit",
                    (part.last.get() - part.first.get() + 1) as usize,
                    &|| part.path(),
                );
            }
        }
        if kept {
            self.replacements.insert(layout.path(), bands);
        }
    }

    pub(super) fn discard(&mut self) {
        self.replacements.clear();
    }

    /// Price the complete plan, including charts and controls. Leave the
    /// original commands intact if the final additions cannot be certified.
    pub(in crate::batch::dump) fn apply(mut self, out: &mut Out, growth: usize) {
        if self.replacements.is_empty() {
            self.omitted.emit(out);
            return;
        }
        let extra: usize = self
            .replacements
            .values()
            .map(|parts| parts.len() - 1)
            .sum();
        if out.items.len() + extra > SemanticLimits::default().max_operations() {
            self.omitted.emit(out);
            return;
        }
        let mut old = Vec::new();
        let mut result = Vec::with_capacity(out.items.len() + extra);
        for item in std::mem::take(&mut out.items) {
            if let Some(parts) = item
                .path
                .as_deref()
                .and_then(|path| self.replacements.remove(path))
            {
                old.push((result.len(), parts.len(), item));
                result.extend(parts.into_iter().map(Band::command));
            } else {
                result.push(item);
            }
        }
        if !history::with_reports(&result, growth).fits() {
            self.omitted.emit(out);
            // Restore whole bands without splicing the grid once per column.
            let mut index = 0;
            let mut until = 0;
            let mut old = old.into_iter().peekable();
            result.retain_mut(|item| {
                let at = index;
                index += 1;
                if old.peek().is_some_and(|(start, _, _)| *start == at) {
                    let (_, size, original) = old.next().unwrap();
                    *item = original;
                    until = at + size;
                    true
                } else {
                    at >= until
                }
            });
        }
        out.items = result;
    }
}

impl Band {
    pub(super) fn new(
        sheet: usize,
        col: litchi_xlsx::Column<'_>,
        last: litchi_sheet::Column,
        format: Option<String>,
    ) -> Self {
        Self {
            sheet,
            first: col.index(),
            last,
            width: col.width(),
            format,
            level: col.outline().get(),
            hidden: col.hidden(),
            collapsed: col.collapsed(),
        }
    }
}

// Split only the optional version of a width band at changes of format.
pub(super) fn push(
    groups: &mut Vec<Band>,
    sheet: usize,
    column: litchi_xlsx::Column<'_>,
    code: Option<String>,
) {
    if let Some(last) = groups.last_mut()
        && last.format == code
    {
        last.last = column.index();
        return;
    }
    groups.push(Band::new(sheet, column, column.index(), code));
}
