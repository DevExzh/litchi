//! Optional column number formats share the width command. Layout and
//! cell formatting have priority, even when a width spans several formats.
use super::{Band, BatchItem, Key, Out, Props, SemanticLimits, history, sheet_number, trial};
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

    /// The array command writes results after the individual cell commands.
    /// Their General assignments cannot override a column default at that
    /// point. Keep the exact plan whose calculated results were verified.
    pub(in crate::batch::dump) fn keep_array_results(self, out: &mut Out) {
        if self.replacements.is_empty() {
            self.omitted.emit(out);
        } else {
            let mut sheets = self
                .replacements
                .values()
                .map(|parts| parts[0].sheet)
                .collect::<Vec<_>>();
            sheets.sort_unstable();
            sheets.dedup();
            for sheet in sheets {
                out.skip_sheet_format(
                    sheet,
                    "XLSX column number formats to preserve array results",
                );
            }
        }
    }

    pub(super) fn discard(&mut self) {
        self.replacements.clear();
    }

    /// Price the complete plan, including charts and controls. Leave the
    /// original commands intact if the final additions cannot be certified.
    pub(in crate::batch::dump) fn apply(
        mut self,
        out: &mut Out,
        growth: usize,
        verify: bool,
    ) -> bool {
        if self.replacements.is_empty() {
            self.omitted.emit(out);
            return false;
        }
        let extra: usize = self
            .replacements
            .values()
            .map(|parts| parts.len() - 1)
            .sum();
        if out.items.len() + extra > SemanticLimits::default().max_operations() {
            self.omitted.emit(out);
            return false;
        }
        // A packed import already has its own staging budget. Never
        // change its defaults without room for all cell overrides.
        if out
            .items
            .iter()
            .any(|item| item.kind.as_deref() == Some("cells"))
        {
            self.omitted.emit(out);
            return false;
        }
        let mut selected = HashMap::<usize, Vec<bool>>::new();
        let mut old = Vec::new();
        let mut result = Vec::with_capacity(out.items.len() + extra);
        for item in std::mem::take(&mut out.items) {
            if let Some(parts) = item
                .path
                .as_deref()
                .and_then(|path| self.replacements.remove(path))
            {
                for part in &parts {
                    if part.format.is_some() {
                        let mask = selected.entry(part.sheet).or_default();
                        let end = part.last.get() as usize + 1;
                        mask.resize(mask.len().max(end), false);
                        mask[part.first.get() as usize..end].fill(true);
                    }
                }
                old.push((result.len(), parts.len(), item));
                result.extend(parts.into_iter().map(Band::command));
            } else {
                result.push(item);
            }
        }
        let explicit = protect_cells(&mut result, &selected);
        out.items = result;
        let bound = history::with_reports(&out.items, growth);
        if bound.fits() || (verify && bound.check(out) == Some(trial::Modes::Both)) {
            return true;
        }
        self.omitted.emit(out);
        for at in explicit {
            out.items[at]
                .props
                .as_mut()
                .unwrap()
                .retain(&mut |k, _| k != "numberformat");
        }
        // Restore whole bands without splicing the grid once per column.
        let mut index = 0;
        let mut until = 0;
        let mut old = old.into_iter().peekable();
        out.items.retain_mut(|item| {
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
        false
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

/// A missing numberformat on a stored cell denotes General. Replaying
/// the same omission on a newly created cell would inherit the column.
/// Keep the payload last for the history estimate and block writer.
fn protect_cells(
    items: &mut [BatchItem<'static>],
    selected: &HashMap<usize, Vec<bool>>,
) -> Vec<usize> {
    let mut explicit = Vec::new();
    for (i, item) in items.iter_mut().enumerate() {
        if item.kind.is_some() {
            continue;
        }
        let Some((sheet, at)) = item.path.as_deref().and_then(|path| path.rsplit_once('/')) else {
            continue;
        };
        let (Some(sheet), Ok(at)) = (sheet_number(sheet), litchi_sheet::Cell::from_a1(at)) else {
            continue;
        };
        if selected
            .get(&sheet)
            .and_then(|mask| mask.get(at.column().get() as usize))
            == Some(&true)
            && let Some(props) = &mut item.props
            && props.get(Key::wire("numberformat")).is_none()
        {
            let fields = std::mem::take(props);
            *props =
                Props::with_capacity(fields.len() + 1).with(Key::wire("numberformat"), "General");
            props.extend(fields);
            explicit.push(i);
        }
    }
    explicit
}
