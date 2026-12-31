//! Optional column number formats share the width command. Layout and
//! cell formatting have priority, even when a width spans several formats.
use super::{BatchItem, Key, Out, Props, SemanticLimits, history, sheet_number, trial};
use litchi_sheet::Column;
use std::collections::HashMap;

// A span of columns needs no path and property list before the whole dump
// is known.
pub(super) struct Band {
    pub(super) sheet: usize,
    first: Column,
    last: Column,
    width: Option<litchi_xlsx::Width>,
    format: Option<std::sync::Arc<str>>,
    level: u8,
    hidden: bool,
    collapsed: bool,
}

impl Band {
    #[cold]
    fn path(&self) -> String {
        #[cfg(test)]
        PATHS.set(PATHS.get() + 1);
        use crate::format::workbook::Label;
        let sheet = self.sheet;
        let first = Label::column(self.first.get());
        if self.first == self.last {
            format!("/sheet[{sheet}]/col[{}]", first.as_str())
        } else {
            let last = Label::column(self.last.get());
            format!("/sheet[{sheet}]/{}:{}", first.as_str(), last.as_str())
        }
    }

    #[cold]
    pub(super) fn command(self) -> BatchItem<'static> {
        #[cfg(test)]
        if self.format.is_some() {
            COMMANDS.set(COMMANDS.get() + 1);
        }
        let path = self.path();
        let mut props = Props::with_capacity(1 + usize::from(self.format.is_some()));
        if let Some(w) = self.width {
            props.push(Key::wire("width"), w.get());
        }
        if let Some(code) = self.format {
            props.push(Key::wire("numberformat"), code.to_string());
        }
        if self.hidden {
            props.push(Key::wire("hidden"), true);
        }
        if self.level > 0 {
            props.push(Key::wire("outlineLevel"), i64::from(self.level));
        }
        if self.collapsed {
            props.push(Key::wire("collapsed"), true);
        }
        let mut item = BatchItem::new("set");
        item.path = Some(path.into());
        item.props = Some(props);
        item
    }
}

#[derive(Default)]
pub(in crate::batch::dump) struct Formats {
    omitted: super::Omissions,
    replacements: HashMap<(usize, Column), Vec<Band>>,
    // A standard width has no layout command to replace. Insert these
    // formats only in the optional plan, immediately after sheet creation.
    standalone: Vec<(usize, Column)>,
}

// Column commands keep their original first column after ordering.
// Resolve only column paths, never a row band or a cell in that column.
fn first_column(path: &str) -> Option<(usize, Column)> {
    let (sheet, step) = path.rsplit_once('/')?;
    let letters = if let Some(col) = step.strip_prefix("col[") {
        col.strip_suffix(']')?
    } else {
        step.split_once(':')?.0
    };
    Some((sheet_number(sheet)?, Column::from_a1(letters).ok()?))
}

impl Formats {
    pub(super) fn record(&mut self, layout: &Band, mut bands: Vec<Band>) {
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
            if layout.is_empty() {
                bands.retain(|band| band.format.is_some());
                self.standalone.push((layout.sheet, layout.first));
            }
            self.replacements
                .insert((layout.sheet, layout.first), bands);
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

    /// Count only short XML records and the endpoints of separate edits.
    /// The full estimate charges every column in a span, even when the
    /// replay can store it as one element. Here each span costs one.
    fn too_large(&self, items: &[BatchItem<'_>], extra: usize, selected: &[Vec<bool>]) -> bool {
        const COLUMN: usize = r#"<col min="1" max="1" width="1" style="1" customWidth="1"/>"#.len();
        const WIDTH: usize = r#"<col min="1" max="1" width="1" customWidth="1"/>"#.len();
        const CELL: usize = r#"<c r="A1"><v/></c>"#.len();
        const START: usize = 5 * 1024;
        let limit = SemanticLimits::default().max_snapshot_bytes();
        // Even if every command were a styled column on the same sheet,
        // the cheap count could not reach the limit on a small dump.
        let n = items.len() + extra;
        if n.saturating_mul(2 * START + 2 * COLUMN * n) <= limit {
            return false;
        }
        let mut pages = vec![0; selected.len()];
        let mut book = START;
        let mut history = 0usize;
        #[derive(Clone, Copy, PartialEq)]
        enum Group {
            Grid,
            Rules,
        }
        let mut previous = None;
        for item in items {
            let Some(props) = &item.props else { continue };
            // A sheet can contribute to later snapshots even when none
            // of its own columns have a number format.
            let path = item
                .path
                .as_deref()
                .or(item.parent.as_deref())
                .unwrap_or_default();
            let sheet = sheet_number(path).unwrap_or_default();
            if sheet >= pages.len() {
                pages.resize(sheet + 1, 0);
            }
            let page = &mut pages[sheet];
            // Consecutive plain cells and rows can share one edit, as
            // can consecutive classic rules on the same sheet.
            let mut add = |size: usize, group: Option<Group>| {
                let current = group.map(|g| (sheet, g));
                if current.is_none() || current != previous {
                    history = history.saturating_add(2 * (book + *page));
                }
                previous = current;
                *page += size;
                book += size;
            };
            // For settings and added objects, count the snapshots but
            // leave their markup to the full estimate.
            if let Some(kind) = item.kind.as_deref() {
                let rule =
                    kind == "conditionalFormatting" && props.get(Key::wire("type")).is_some();
                add(0, rule.then_some(Group::Rules));
            } else if let Some((_, at)) = path.rsplit_once('/')
                && let Ok(cell) = litchi_sheet::Cell::from_a1(at)
            {
                let payload = props
                    .as_slice()
                    .last()
                    .is_some_and(|(k, _)| matches!(k.as_str(), "value" | "formula"));
                let plain = payload
                    && props.len() == 1
                    && selected
                        .get(sheet)
                        .and_then(|mask| mask.get(cell.column().get() as usize))
                        != Some(&true);
                add(if payload { CELL } else { 0 }, plain.then_some(Group::Grid));
            } else if let Some(key) = first_column(path) {
                if let Some(parts) = self.replacements.get(&key) {
                    for part in parts {
                        add(if part.format.is_some() { COLUMN } else { WIDTH }, None);
                    }
                } else {
                    add(
                        if props.get(Key::wire("width")).is_some() {
                            WIDTH
                        } else {
                            0
                        },
                        None,
                    );
                }
            } else {
                add(0, super::row_sheet(path).map(|_| Group::Grid));
            }
            if history > limit {
                return true;
            }
        }
        false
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
        // Every split costs len - 1 extra slots. A standalone group also
        // needs its first slot because there is no width command to replace.
        let extra = self.standalone.len()
            + self
                .replacements
                .values()
                .map(|parts| parts.len() - 1)
                .sum::<usize>();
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
        let mut selected = Vec::<Vec<bool>>::new();
        for part in self
            .replacements
            .values()
            .flatten()
            .filter(|p| p.format.is_some())
        {
            if part.sheet >= selected.len() {
                selected.resize_with(part.sheet + 1, Vec::new);
            }
            let mask = &mut selected[part.sheet];
            let end = part.last.get() as usize + 1;
            mask.resize(mask.len().max(end), false);
            mask[part.first.get() as usize..end].fill(true);
        }
        if self.too_large(&out.items, extra, &selected) {
            self.omitted.emit(out);
            return false;
        }
        // Append only the extra bands and permute their indices. A second
        // command buffer would duplicate every cell for even one column.
        let mut old = Vec::new();
        let mut order = Vec::with_capacity(out.items.len() + extra);
        out.items.reserve_exact(extra);
        let mut standalone = self.standalone.into_iter().peekable();
        // The blank replay workbook already has sheet 1. Each sheet add
        // opens the next tab, even when the first tab needs no rename.
        let mut sheet = 0;
        for i in 0..out.items.len() {
            let item = &out.items[i];
            order.push(i);
            if standalone.peek().is_some()
                && (item.dump_version.is_some() || item.kind.as_deref() == Some("sheet"))
            {
                sheet += 1;
                while let Some(key) = standalone.next_if(|key| key.0 == sheet) {
                    if let Some(parts) = self.replacements.remove(&key) {
                        old.push((order.len(), parts.len(), None));
                        order.extend(out.items.len()..out.items.len() + parts.len());
                        out.items.extend(parts.into_iter().map(Band::command));
                    }
                }
            } else if let Some(parts) = item
                .path
                .as_deref()
                .and_then(first_column)
                .and_then(|key| self.replacements.remove(&key))
            {
                let mut parts = parts.into_iter().map(Band::command);
                if let Some(first) = parts.next() {
                    let original = std::mem::replace(&mut out.items[i], first);
                    old.push((order.len() - 1, 1 + parts.len(), Some(original)));
                    order.extend(out.items.len()..out.items.len() + parts.len());
                    out.items.extend(parts);
                }
            }
        }
        if extra != 0 {
            super::order::permute(&mut out.items, &mut vec![0; order.len()], order);
        }
        let explicit = protect_cells(&mut out.items, &selected);
        let bound = history::with_reports(&out.items, growth);
        if bound.fits() || (verify && verify_formats(out, bound)) {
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
        // Count every visited command, including those already discarded.
        let mut index = 0;
        let mut until = 0;
        let mut old = old.into_iter().peekable();
        out.items.retain_mut(|item| {
            let at = index;
            index += 1;
            if old.peek().is_some_and(|(start, _, _)| *start == at) {
                let (_, size, original) = old.next().unwrap();
                until = at + size;
                if let Some(original) = original {
                    *item = original;
                    true
                } else {
                    false
                }
            } else {
                at >= until
            }
        });
        false
    }
}

/// Both modes commit sheet creation, renames and number-formatted
/// assignments individually. Only atomic replay also checks publication.
/// Keep both checks for plain cells, rows, typed dates and other commands
/// whose grouping or replay can depend on the mode.
fn verify_formats(out: &Out, bound: history::Bound) -> bool {
    let independent = out.items.iter().all(|item| {
        if item.dump_version.is_some() || item.kind.as_deref() == Some("sheet") {
            return true;
        }
        let Some(props) = &item.props else {
            return false;
        };
        item.command == "set"
            && ((item.path.as_deref() == Some("/sheet[1]")
                && props.len() == 1
                && props.get(Key::wire("name")).is_some())
                || (props.get(Key::wire("numberformat")).is_some()
                    && props.get(Key::wire("type")).is_none()))
    });
    if independent {
        trial::Modes::Atomic.accepts(out.format, &out.items)
    } else {
        bound.check(out) == Some(trial::Modes::Both)
    }
}

impl Band {
    pub(super) fn is_empty(&self) -> bool {
        self.width.is_none() && !self.hidden && !self.collapsed && self.level == 0
    }

    pub(super) fn new(
        sheet: usize,
        col: litchi_xlsx::Column<'_>,
        last: Column,
        format: Option<std::sync::Arc<str>>,
    ) -> Self {
        Self {
            sheet,
            first: col.index(),
            last,
            // Styling an implicit column requires its width in the same edit.
            width: if format.is_some() {
                col.width()
            } else {
                col.own_width()
            },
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
    end: Column,
    code: Option<std::sync::Arc<str>>,
) {
    if let Some(last) = groups.last_mut()
        && last.format == code
    {
        last.last = end;
        return;
    }
    groups.push(Band::new(sheet, column, end, code));
}

/// A missing numberformat on a stored cell denotes General. Replaying
/// the same omission on a newly created cell would inherit the column.
/// Keep the payload last for the history estimate and block writer.
fn protect_cells(items: &mut [BatchItem<'static>], selected: &[Vec<bool>]) -> Vec<usize> {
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
            .get(sheet)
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

#[cfg(test)]
#[test]
fn oversized_grid_does_not_try_column_formats_before_the_layout() {
    let mut out = Out::new(litchi_core::FileFormat::Xlsx);
    out.items.push(super::super::meta());
    let mut formats = Formats::default();
    let band = |format| Band {
        sheet: 1,
        first: Column::FIRST,
        last: Column::FIRST,
        width: Some(litchi_xlsx::Width::new(10.0).unwrap()),
        format,
        level: 0,
        hidden: false,
        collapsed: false,
    };
    let layout = band(None);
    formats.record(&layout, vec![band(Some("0.0%".into()))]);
    out.items.push(layout.command());
    for row in 1..=5000 {
        out.set(
            &format!("/sheet[1]/A{row}"),
            Props::new()
                .with(Key::wire("font.bold"), true)
                .with(Key::wire("value"), row),
        );
    }
    trial::REPLAYS.set(0);
    assert!(!formats.apply(&mut out, 0, true));
    assert_eq!(trial::REPLAYS.get(), 0);
    assert!(
        out.warnings
            .iter()
            .any(|w| w.message().contains("column number formats"))
    );
    assert_eq!(out.items[1].path.as_deref(), Some("/sheet[1]/col[A]"));
    assert!(
        out.items
            .iter()
            .filter_map(|i| i.props.as_ref())
            .all(|p| p.get(Key::wire("numberformat")).is_none())
    );
}

#[cfg(test)]
thread_local! {
    pub(super) static PATHS: std::cell::Cell<usize> = const {std::cell::Cell::new(0)};
    pub(super) static COMMANDS: std::cell::Cell<usize> = const {std::cell::Cell::new(0)};
}

#[cfg(test)]
#[test]
fn a_wide_layout_keeps_one_width_without_building_unaffordable_splits() {
    let mut out = Out::new(litchi_core::FileFormat::Xlsx);
    let mut formats = Formats::default();
    let layout = Band {
        sheet: 1,
        first: Column::FIRST,
        last: Column::new(1499).unwrap(),
        width: Some(litchi_xlsx::Width::new(12.0).unwrap()),
        format: None,
        level: 0,
        hidden: false,
        collapsed: false,
    };
    let splits = (0..1500)
        .map(|i| {
            let at = Column::new(i).unwrap();
            Band {
                first: at,
                last: at,
                format: Some(if i % 2 == 0 { "0%" } else { "0.0%" }.into()),
                ..layout
            }
        })
        .collect();
    formats.record(&layout, splits);
    out.items.push(layout.command());
    COMMANDS.set(0);
    assert!(!formats.apply(&mut out, 0, false));
    assert_eq!(out.items.len(), 1);
    assert_eq!(COMMANDS.get(), 0);
}

#[cfg(test)]
#[test]
fn collecting_column_formats_only_renders_the_first_warning_path() {
    let mut formats = Formats::default();
    PATHS.set(0);
    for i in 0..60 {
        let at = Column::new(i).unwrap();
        let layout = Band {
            sheet: 1,
            first: at,
            last: at,
            width: Some(litchi_xlsx::Width::new(8.0 + f64::from(i % 7)).unwrap()),
            format: None,
            level: 0,
            hidden: false,
            collapsed: false,
        };
        let part = Band {
            format: Some("0%".into()),
            ..layout
        };
        formats.record(&layout, vec![part]);
    }
    assert_eq!(PATHS.get(), 1);
}

#[cfg(test)]
#[test]
fn column_budget_counts_layout_and_the_edits_between_rule_groups() {
    let mut out = Out::new(litchi_core::FileFormat::Xlsx);
    let formats = Formats::default();
    // An early sheet has a column default. Later tabs without one still
    // contribute to the history of the same batch.
    let selected = [Vec::new(), vec![true]];
    for n in 0..1300 {
        let at = Column::new(n).unwrap().a1();
        out.set(
            &format!("/sheet[2]/col[{at}]"),
            Props::new().with(Key::wire("width"), 10 + n % 2),
        );
    }
    let mut rule = BatchItem::new("add");
    rule.kind = Some("conditionalFormatting".into());
    rule.parent = Some("/sheet[2]".into());
    rule.props = Some(Props::from_wire([
        ("type", "formula"),
        ("ref", "A1"),
        ("formula", "A1>0"),
    ]));
    let widths = out.items.len();
    out.items.extend(std::iter::repeat_n(rule.clone(), 800));
    assert!(!formats.too_large(&out.items, 0, &selected));
    out.items.truncate(widths);
    for row in 1..=400 {
        let mut table = BatchItem::new("add");
        table.kind = Some("table".into());
        table.parent = Some("/sheet[2]".into());
        table.props =
            Some(Props::new().with(Key::wire("ref"), format!("B{}:C{}", 2 * row - 1, 2 * row)));
        out.items.push(table);
        out.items.push(rule.clone());
    }
    assert!(formats.too_large(&out.items, 0, &selected));
}

#[cfg(test)]
#[test]
fn independent_format_assignments_share_one_verification() {
    use crate::BatchMode;
    let mut out = Out::new(litchi_core::FileFormat::Xlsx);
    out.items.push(super::super::meta());
    out.set("/sheet[1]", Props::from_wire([("name", "Costs")]));
    // The estimate allows for an expanded width. The writer keeps it
    // in one span, so the actual plan fits comfortably.
    let layout = Band {
        sheet: 1,
        first: Column::FIRST,
        last: Column::LAST,
        width: Some(litchi_xlsx::Width::new(12.0).unwrap()),
        format: None,
        level: 0,
        hidden: false,
        collapsed: false,
    };
    let mut formats = Formats::default();
    let band = Band {
        format: Some("0%".into()),
        ..layout
    };
    formats.record(&layout, vec![band]);
    out.items.push(layout.command());
    for row in 1..=125 {
        out.set(
            &format!("/sheet[1]/A{row}"),
            Props::new().with(Key::wire("value"), row),
        );
    }
    out.add(
        "/",
        crate::ElementKind::Sheet,
        Props::from_wire([("name", "Other")]),
    );
    trial::REPLAYS.set(0);
    assert!(formats.apply(&mut out, 0, true));
    assert_eq!(trial::REPLAYS.get(), 1);
    let blank = crate::create(out.format).unwrap();
    let replay = |mode| {
        let commit = blank.batch(&out.items, mode).unwrap();
        let diagnostics = commit.diagnostics();
        (
            diagnostics.commits(),
            diagnostics.snapshot_bytes(),
            commit.file().to_bytes().unwrap(),
        )
    };
    assert!(replay(BatchMode::Atomic) == replay(BatchMode::BestEffort));

    // Plain cells can stream or share a staged row edit. Verify them in
    // both modes even when the two estimates happen to be equal.
    out.set("/sheet[2]/A1", Props::new().with(Key::wire("value"), 7));
    out.set("/sheet[2]/A2", Props::new().with(Key::wire("value"), 8));
    trial::REPLAYS.set(0);
    assert!(verify_formats(&out, history::estimate(&out.items)));
    assert_eq!(trial::REPLAYS.get(), 2);
}

#[cfg(test)]
#[test]
fn rollback_drops_standalone_formats_and_restores_a_later_split_band() {
    let mut out = Out::new(litchi_core::FileFormat::Xlsx);
    out.items.push(super::super::meta());
    let mut formats = Formats::default();
    let band = |first, last, width: Option<f64>, code: Option<&str>| Band {
        sheet: 1,
        first: Column::new(first).unwrap(),
        last: Column::new(last).unwrap(),
        width: width.map(|w| litchi_xlsx::Width::new(w).unwrap()),
        format: code.map(Into::into),
        level: 0,
        hidden: false,
        collapsed: false,
    };
    let end = Column::LAST.get();
    for (first, last, width) in [(0, 1, None), (2, end, Some(12.0))] {
        let layout = band(first, last, width, None);
        let stored = width.or(Some(9.140625));
        formats.record(
            &layout,
            vec![
                band(first, first, stored, Some("0%")),
                band(first + 1, last, stored, Some("0.0%")),
            ],
        );
        if !layout.is_empty() {
            out.items.push(layout.command());
        }
    }
    for row in 1..=125 {
        out.set(
            &format!("/sheet[1]/A{row}"),
            Props::new().with(Key::wire("value"), row),
        );
    }
    let before = out.items.clone();
    COMMANDS.set(0);
    assert!(!formats.apply(&mut out, 0, false));
    assert_eq!(COMMANDS.get(), 4);
    assert_eq!(out.items, before);
}
