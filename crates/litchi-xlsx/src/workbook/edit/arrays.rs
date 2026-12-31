//! Discard stored formula results that no longer describe their inputs.
//! Plan once from the normalized transaction and original coordinates.

use super::{
    Action, Address, Cell, Payload, Rect, Result, SheetActions, Workbook, Worksheet, WorksheetKind,
};
use crate::cell::{Store, Value};
use crate::formula::{Cache, Kind};
use crate::part_edit::Staged;
use crate::raw::reference_edit::SheetOrder;
use litchi_sheet::formula::results::Dependencies;
use std::collections::BTreeMap;

mod catalog;
mod keys;
mod undo;
use catalog::{Catalog, Source};
pub(crate) use keys::BatchKeys;
pub(super) use undo::Cleared;
mod presence;
pub(crate) use litchi_sheet::formula::results::Event;
pub(crate) use presence::{candidate, has_formula};

type Edits = BTreeMap<usize, SheetActions>;

pub(super) fn writes(action: &Action) -> bool {
    matches!(action, Action::Remove)
        || action
            .payload()
            .is_some_and(|p| !matches!(p, Payload::Cache(_)))
}

fn input(action: &Action) -> bool {
    matches!(action, Action::Remove) || action.payload().is_some()
}

pub(super) fn invalidate(
    book: &Workbook,
    keys: &mut BatchKeys,
    edits: &mut Edits,
    catalog: bool,
    order: Option<&SheetOrder<'_>>,
    names: Option<&[crate::raw::DefinedName]>,
) -> Result<bool> {
    let mut hidden = Vec::new();
    for (&position, actions) in edits.iter() {
        for (&row, action) in &actions.rows {
            if let Some(value) = action.hidden
                && let Some(sheet) = book.sheet(position)?
                && sheet.row(row)?.hidden() != value
            {
                hidden.push((position, row.get()));
            }
        }
    }
    if !catalog
        && names.is_none()
        && hidden.is_empty()
        && !edits.values().any(|s| s.cells.values().any(input))
    {
        return Ok(false);
    }
    let event = if catalog {
        Event::Sheets {
            rewrites: edits.values().any(|s| s.rename.is_some()),
        }
    } else {
        Event::Values
    };
    let stale = stale(book, edits, event, &hidden, names, None, order)?;
    keys.update(book, &stale, edits, event, None)?;
    let mut changed = false;
    for (position, cells) in stale.sheets {
        let targets = &mut edits.entry(position).or_default().cells;
        for at in cells {
            let action = targets.entry(at).or_insert(Action::Update {
                payload: None,
                style: None,
            });
            // An explicit refresh result belongs to the new state.
            if !input(action) {
                action.set_payload(Payload::Cache(None));
                changed = true;
            }
        }
    }
    Ok(changed)
}

#[derive(Default)]
struct Stale {
    sheets: BTreeMap<usize, Vec<Address>>,
    removes_shared_strings: bool,
}

fn has_formulas(sheet: &Worksheet, book: &Workbook) -> bool {
    sheet.kind() == WorksheetKind::Worksheet
        && *sheet.data.has_formulas.get_or_init(|| {
            if let Some(store) = sheet.data.cells.get() {
                return store
                    .entries()
                    .iter()
                    .any(|e| matches!(e.cell, Cell::Formula(_)));
            }
            if matches!(sheet.data.scalar_rows.get(), Some(Some(_))) {
                return false;
            }
            book.inner
                .package
                .get_part(sheet.part_uri())
                .is_ok_and(|part| has_formula(part.blob()))
        })
}

fn stale(
    book: &Workbook,
    edits: &Edits,
    event: Event<'_>,
    hidden: &[(usize, u32)],
    names: Option<&[crate::raw::DefinedName]>,
    staged: Option<&Staged>,
    order: Option<&SheetOrder<'_>>,
) -> Result<Stale> {
    let mut graph = Dependencies::default();
    let mut found = false;
    let resolve = Catalog::new(Source::Package(book, edits), names, staged, order);
    for sheet in book.sheets() {
        if sheet.kind() != WorksheetKind::Worksheet || sheet.data.has_formulas.get() == Some(&false)
        {
            continue;
        }
        let position = sheet.position();
        let mut scan = Scan {
            graph: &mut graph,
            event,
            position,
            resolve: &resolve,
            hidden,
        };
        let Ok(part) = book.inner.package.get_part(sheet.part_uri()) else {
            continue;
        };
        let Ok(decoded) = crate::raw::worksheet::encoding::utf8(part.blob()) else {
            continue;
        };
        let xml = decoded.as_ref();
        if crate::raw::worksheet::encoding::unsupported(xml) {
            sheet.data.has_formulas.get_or_init(|| false);
            continue;
        }
        if let Some(store) = sheet.data.cells.get() {
            if !has_formulas(&sheet, book) {
                continue;
            }
            scan.store(store, xml);
        } else {
            let local_change = match event {
                Event::Sort(tab, ..) | Event::Region(tab, ..) | Event::Shift { sheet: tab, .. } => {
                    tab == position
                },
                _ => edits.get(&position).is_some_and(|actions| {
                    actions.array_edit.is_some() || actions.cells.values().any(input)
                }),
            };
            if (!local_change
                && presence::local_only(xml, &sheet.data.has_formulas, &|name, binding| {
                    matches!(event, Event::Values) && resolve.unchanged(position, name, binding)
                }))
                || !has_formulas(&sheet, book)
            {
                continue;
            }
            if !scan.stream(xml) {
                let Ok(store) = sheet.store() else { continue };
                scan.store(store, xml);
            }
        }
        found = true;
    }
    let mut result = Stale::default();
    if !found {
        return Ok(result);
    }
    for (&position, actions) in edits {
        for (&at, action) in &actions.cells {
            if input(action) {
                graph.change((position, at));
            }
        }
        if let Some(area) = actions.array_edit {
            graph.array(position, area);
            graph.change((position, area.start()));
        }
    }
    for (position, at) in graph.affected() {
        if edits.get(&position).is_some_and(|s| {
            s.cells.get(&at).is_some_and(input) || s.array_edit.is_some_and(|a| a.contains(at))
        }) {
            continue;
        }
        if let Some(sheet) = book.sheet(position)? {
            result.collect(position, sheet.store()?, at);
        }
    }
    Ok(result)
}

struct Scan<'a> {
    graph: &'a mut Dependencies,
    event: Event<'a>,
    position: usize,
    resolve: &'a Catalog<'a>,
    hidden: &'a [(usize, u32)],
}

fn two_input_tables(xml: &[u8]) -> std::collections::BTreeSet<Address> {
    let mut tables = std::collections::BTreeSet::new();
    if let Ok(processed) = litchi_ooxml_common::mce::process_ooxml(xml) {
        let read = crate::workbook::cell_search::inputs(&processed, &mut |at, _, attrs| {
            if attrs.two_inputs {
                tables.insert(at);
            }
            false
        });
        if !matches!(read, Ok(true)) {
            tables.clear();
        }
    }
    tables
}

impl Scan<'_> {
    fn store(&mut self, store: &Store, xml: &[u8]) {
        // The public formula kind retains only the result rectangle. Recover
        // the input count once if a loaded sheet has what-if tables.
        let tables = std::cell::OnceCell::new();
        for entry in store.entries() {
            if let Cell::Formula(formula) = &entry.cell {
                let two_inputs = matches!(formula.kind(), Kind::DataTable { .. })
                    && matches!(self.event, Event::Sheets { .. } | Event::DateSystem)
                    && tables
                        .get_or_init(|| two_input_tables(xml))
                        .contains(&entry.address);
                self.record(entry.address, formula.text(), formula.kind(), two_inputs);
            }
        }
    }

    // Visit just the formulas of unopened worksheets. Fall back to the
    // typed reader for out-of-order shared masters and compatibility XML.
    fn stream(&mut self, xml: &[u8]) -> bool {
        if memchr::memmem::find(xml, b"AlternateContent").is_some() {
            return false;
        }
        let mut masters = std::collections::HashMap::<String, (Address, String)>::new();
        crate::workbook::cell_search::inputs(xml, &mut |at, text, attrs| {
            use crate::cell::Text;
            let translated;
            let mut body = text;
            let kind = match attrs.kind.as_deref() {
                None | Some("normal") => Kind::Scalar,
                Some("array") => Kind::Array {
                    range: attrs.range.map(Text::new),
                },
                Some("dataTable") => Kind::DataTable {
                    range: attrs.range.map(Text::new),
                },
                Some("shared") => {
                    let Some(group) = attrs.group else {
                        return true;
                    };
                    if text.is_empty() {
                        let Some((from, master)) = masters.get(&group) else {
                            return true;
                        };
                        translated = crate::formula::shared::translate_formula(
                            master,
                            from.row().get(),
                            from.column().get(),
                            at.row().get(),
                            at.column().get(),
                        );
                        body = &translated;
                    } else {
                        masters.insert(group, (at, text.to_owned()));
                    }
                    Kind::Scalar
                },
                _ => return true,
            };
            // Empty scalar or array markers on spill followers read as
            // values in the worksheet codec. Their anchor owns the result.
            if !body.is_empty() || matches!(kind, Kind::DataTable { .. }) {
                self.record(at, body, &kind, attrs.two_inputs);
            }
            false
        })
        .unwrap_or(false)
    }

    fn record(&mut self, address: Address, text: &str, kind: &Kind, two_inputs: bool) {
        let position = self.position;
        let graph = &mut *self.graph;
        let event = self.event;
        let resolve = self.resolve;
        let hidden = self.hidden;
        if let Some(area) = kind.result_range() {
            graph.array(position, area);
        }
        if matches!(kind, Kind::DataTable { .. })
            && (matches!(event, Event::Values)
                || two_inputs && matches!(event, Event::Sheets { .. } | Event::DateSystem))
        {
            // The top and left edges contain the trial values and the
            // formulas under test, including the corner for two inputs.
            // Follow those formulas through the ordinary graph.
            let inputs = kind.result_range().and_then(|range| {
                let start = range.start();
                if start != address {
                    return None;
                }
                Rect::at(
                    start.row().get().checked_sub(1)?,
                    start.column().get().checked_sub(1)?,
                    range.end().0,
                    range.end().1,
                )
                .ok()
            });
            if inputs.is_none() && !matches!(event, Event::Values) {
                graph.change((position, address));
            } else {
                graph.reads((position, address), position, inputs.unwrap_or(Rect::ALL));
            }
            return;
        }
        if matches!(kind, Kind::Unknown(_) | Kind::DataTable { .. }) {
            graph.change((position, address));
            return;
        }
        event.trace(graph, (position, address), text, resolve, hidden);
    }
}

impl Stale {
    fn collect(&mut self, position: usize, store: &Store, at: Address) {
        let Some(entry) = store.entry(at) else { return };
        let Cell::Formula(formula) = &entry.cell else {
            return;
        };
        if formula.cached().is_some() {
            self.removes_shared_strings |=
                matches!(formula.cached().map(Cache::value), Some(Value::Text(_)));
            self.sheets.entry(position).or_default().push(at);
        }
        if matches!(formula.kind(), Kind::Array { .. } | Kind::DataTable { .. })
            && let Some(area) = formula.kind().result_range()
            && area.start() == at
        {
            for cell in store.entries_in(area) {
                if matches!(cell.cell, Cell::Value(_)) {
                    self.removes_shared_strings |= cell.shared_string.is_some();
                    self.sheets.entry(position).or_default().push(cell.address);
                }
            }
        }
    }
}

pub(crate) fn invalidate_region(
    book: &Workbook,
    staged: &mut Staged,
    position: usize,
    moved: &[Rect],
) -> Result<bool> {
    invalidate_parts(book, staged, Event::Region(position, moved))
}

pub(crate) fn invalidate_parts(
    book: &Workbook,
    staged: &mut Staged,
    event: Event<'_>,
) -> Result<bool> {
    let names = if matches!(event, Event::Values) {
        let xml = staged.opc().main_document_part()?.blob();
        Some(crate::raw::parse_catalog(xml, &staged.opc().read_limits())?.defined_names)
    } else {
        None
    };
    let stale = stale(
        book,
        &Edits::new(),
        event,
        &[],
        names.as_deref(),
        Some(staged),
        None,
    )?;
    staged
        .sort_keys
        .update(book, &stale, &Edits::new(), event, None)?;
    if stale.removes_shared_strings {
        staged.request_string_census();
    }
    let changed = !stale.sheets.is_empty();
    for (position, cells) in stale.sheets {
        let Some(sheet) = book.sheet(position)? else {
            continue;
        };
        let uri = sheet.part_uri();
        let mut changes = BTreeMap::new();
        for mut at in cells {
            if let Event::Sort(tab, area, destination) = event
                && tab == position
                && area.contains(at)
            {
                at = Address::at(destination(at.row().get()), at.column().get())?;
            }
            changes.insert(at, clear());
        }
        let xml = crate::raw::worksheet::edit::rewrite(staged.blob(uri)?, sheet.name(), changes)?;
        staged.replace_blob(uri, xml)?;
    }
    Ok(changed)
}

pub(crate) fn invalidate_settings(
    book: &Workbook,
    staged: &mut Staged,
    event: Event<'_>,
) -> Result<()> {
    if invalidate_parts(book, staged, event)? {
        let uri = &book.inner.workbook_uri;
        staged.replace_blob(uri, crate::raw::recalc::invalidate(staged.blob(uri)?)?)?;
        super::drop_chain(book, staged)?;
    }
    Ok(())
}

fn clear() -> Action {
    Action::Update {
        payload: Some(Payload::Cache(None)),
        style: None,
    }
}

// A source-backed transaction owns only its selected worksheet snapshots.
pub(crate) fn source_edits(
    book: &crate::SourceBackedWorkbook,
    snapshots: &[crate::cell_values::Snapshot],
    plans: &mut BTreeMap<usize, BTreeMap<Address, Action>>,
) {
    let mut graph = Dependencies::default();
    let resolve = Catalog::new(Source::Stream(book, plans), None, None, None);
    for sheet in snapshots {
        if has_formula(sheet.source_xml()) {
            Scan {
                graph: &mut graph,
                event: Event::Values,
                position: sheet.sheet_position(),
                resolve: &resolve,
                hidden: &[],
            }
            .store(&sheet.cells, sheet.source_xml());
        }
    }
    for (&sheet, actions) in plans.iter() {
        for &at in actions.keys() {
            graph.change((sheet, at));
        }
    }
    let mut stale = Stale::default();
    for (sheet, at) in graph.affected() {
        if let Some(snapshot) = snapshots.iter().find(|s| s.sheet_position() == sheet) {
            stale.collect(sheet, &snapshot.cells, at);
        }
    }
    for (sheet, cells) in stale.sheets {
        let actions = plans.entry(sheet).or_default();
        for at in cells {
            actions.entry(at).or_insert_with(clear);
        }
    }
}

pub(super) fn remove_tabs(
    book: &Workbook,
    removed: &std::collections::BTreeSet<usize>,
    parts: &mut Vec<super::PartChange>,
    strings: &mut super::strings::SharedStrings<'_>,
    keys: &mut BatchKeys,
    order: Option<&SheetOrder<'_>>,
) -> Result<()> {
    let event = Event::Sheets { rewrites: false };
    let stale = stale(book, &Edits::new(), event, &[], None, None, order)?;
    keys.update(book, &stale, &Edits::new(), event, Some(removed))?;
    for (position, cells) in stale.sheets {
        if removed.contains(&position) {
            continue;
        }
        let sheet = &book.inner.sheets[position];
        let actions: BTreeMap<_, _> = cells.into_iter().map(|at| (at, clear())).collect();
        super::codec::compose_part(parts, book, &sheet.part_uri, |before| {
            let after = crate::raw::worksheet::edit::rewrite(before, &sheet.name, actions)?;
            if stale.removes_shared_strings {
                strings.worksheet(Some(before), Some(&after))?;
            }
            Ok(after)
        })?;
    }
    Ok(())
}
