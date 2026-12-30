//! Group only compatible worksheet commands. Keep scalar cell tails on
//! the ordinary streaming path, including when a formatted cell follows.

use super::{
    Applied, BatchItem, BatchMode, Edit, ItemResult, Options, Result, TransactionError, Verb,
    apply_item, fatal,
};
use crate::format::xlsx;
use litchi_core::FileFormat;
use std::collections::VecDeque;
use std::iter::Peekable;

// Bound the text held for a retry even when the input is a lazy iterator.
// An oversized item still goes through normal single-command admission.
fn input_bytes(item: &BatchItem<'_>) -> usize {
    let base = size_of::<BatchItem<'_>>()
        + item.path.as_deref().map_or(0, str::len)
        + item.parent.as_deref().map_or(0, str::len);
    item.props.as_ref().map_or(base, |props| {
        props.iter().fold(base, |bytes, (key, value)| {
            bytes
                .saturating_add(key.as_str().len())
                .saturating_add(value.as_text().map_or(0, str::len))
        })
    })
}

type Indexed<'i> = (usize, BatchItem<'i>);

pub(super) struct Input<'a, 'i> {
    source: Peekable<&'a mut dyn Iterator<Item = Indexed<'i>>>,
    cells: VecDeque<Indexed<'i>>,
}

impl<'a, 'i> Input<'a, 'i> {
    pub(super) fn new(source: &'a mut dyn Iterator<Item = Indexed<'i>>) -> Self {
        Self {
            source: source.peekable(),
            cells: VecDeque::new(),
        }
    }

    pub(super) fn next(&mut self) -> Option<Indexed<'i>> {
        self.cells.pop_front().or_else(|| self.source.next())
    }

    pub(super) fn peek(&mut self) -> Option<&Indexed<'i>> {
        self.cells.front().or_else(|| self.source.peek())
    }

    #[allow(
        dead_code,
        reason = "unused where XLSX is built without a format that groups commands"
    )]
    pub(super) fn next_if(
        &mut self,
        predicate: impl FnOnce(&Indexed<'i>) -> bool,
    ) -> Option<Indexed<'i>> {
        if self.peek().is_some_and(predicate) {
            self.next()
        } else {
            None
        }
    }

    /// Inspect a bounded tail of direct cell and array assignments.
    /// Leave calculation to Excel when the tail is unknown.
    #[cfg(feature = "eval")]
    pub(super) fn array_budget(
        &mut self,
        formula: &str,
        limits: crate::transaction::SemanticLimits,
    ) -> usize {
        let mut bytes = 0usize;
        while let Some((i, item)) = self.source.peek() {
            bytes = bytes.saturating_add(input_bytes(item));
            if *i >= limits.max_operations()
                || self.cells.len() >= 32
                || bytes > limits.max_staged_bytes()
                || assignment_target(item).is_none()
            {
                return 0;
            }
            self.cells
                .push_back(self.source.next().expect("peeked assignment"));
        }
        if self.cells.is_empty() {
            return usize::MAX;
        }
        let Some(inputs) = crate::calc::array::inputs(formula) else {
            return 0;
        };
        for (_, item) in &self.cells {
            let Some(target) = assignment_target(item) else {
                return 0;
            };
            if inputs
                .iter()
                .any(|r| crate::calc::array::overlap(*r, target))
            {
                return 0;
            }
        }
        // Each remaining edit retains the earlier caches on both sides
        // of its snapshot and patch. Divide the available room among
        // the edits as well as the snapshots that retain each result.
        let steps = self.cells.len() + 1;
        limits.max_snapshot_bytes() / steps / steps / 8
    }

    #[inline(never)]
    pub(super) fn try_group(
        &mut self,
        first: &mut BatchItem<'i>,
        edit: &mut Edit,
        history: &mut crate::transaction::ReadHistory,
        options: &Options,
        results: &mut Vec<ItemResult>,
    ) -> Result<bool> {
        // Do not pull commands past a buffered tail into an earlier group.
        if !self.cells.is_empty() {
            return Ok(false);
        }
        let Some((run, sheet)) = candidate(first) else {
            return Ok(false);
        };
        // Styles and column layouts can change the same coordinate many
        // times. Release superseded endpoints at these publication boundaries.
        if matches!(run, Run::Formats | Run::Columns) && results.len() > 1 {
            edit.batch_revision(history)?;
        }
        // An atomic batch streams plain cells. Best effort would keep a
        // snapshot for each of them.
        let cells = options.mode == BatchMode::BestEffort;
        let run = match run {
            Run::Cell if !cells => return Ok(false),
            Run::Cell => Run::Rows,
            run => run,
        };
        let limits = options.edit.semantic_limits_value();
        let mut remaining = limits.max_staged_bytes().saturating_sub(input_bytes(first));
        let mut group = Vec::new();
        // Only cells *between* row commands belong to this run. A wider
        // stretch streams as a normal cell run, without a history split.
        const LOOKAHEAD: usize = 32;
        while self.cells.len() < LOOKAHEAD
            && let Some((i, next)) = self.source.peek()
        {
            if *i >= limits.max_operations() {
                break;
            }
            let Some((kind, parent)) = candidate(next) else {
                break;
            };
            if parent != sheet || !(kind == run || (kind == Run::Cell && run == Run::Rows)) {
                break;
            }
            let Some(left) = remaining.checked_sub(input_bytes(next)) else {
                break;
            };
            remaining = left;
            let next = self.source.next().expect("peeked command");
            if kind == Run::Cell && !cells {
                self.cells.push_back(next);
            } else {
                group
                    .try_reserve(self.cells.len() + 2)
                    .map_err(|source| TransactionError::Allocation { source })?;
                if group.is_empty() {
                    group.push(BatchItem::default());
                }
                group.extend(self.cells.drain(..).map(|(_, item)| item));
                group.push(next.1);
            }
        }
        if group.is_empty() {
            return Ok(false);
        }
        group[0] = std::mem::take(first);
        edit.flush_pending()?;
        results
            .try_reserve(group.len())
            .map_err(|source| TransactionError::Allocation { source })?;
        apply(run, edit, history, &group, options, results)?;
        Ok(true)
    }
}

#[derive(Clone, Copy, PartialEq, Eq)]
enum Run {
    Rows,
    Columns,
    Formats,
    Insert,
    DeleteRow,
    DeleteColumn,
    RemoveCell,
    Shift(bool, u32),
    Drawing,
    Conditions,
    Cell,
}

pub(super) fn scalar(props: &crate::Props<'_>) -> bool {
    matches!(props.as_slice(), [(key, _)] if matches!(key.as_str(), "value" | "formula" | "clear"))
}

fn candidate<'a>(item: &'a BatchItem<'_>) -> Option<(Run, &'a str)> {
    let verb = Verb::of(item);
    let add = verb == Verb::Add;
    let (sheet, name) = if add {
        (
            item.parent.as_deref().or(item.path.as_deref())?,
            item.kind.as_deref()?,
        )
    } else {
        let (sheet, last) = item.path.as_deref()?.rsplit_once('/')?;
        if verb == Verb::Remove
            && !sheet.is_empty()
            && let Some(props) = &item.props
            && let [(key, value)] = props.as_slice()
            && key.eq_ignore_ascii_case("shift")
            && let Ok(cell) = litchi_sheet::Cell::from_a1(last)
            && item.validate().is_ok()
            && super::fields(item, &["path", "props"]).is_ok()
        {
            let dir = value.as_text()?;
            if dir.eq_ignore_ascii_case("up") {
                return Some((Run::Shift(true, cell.column().get()), sheet));
            }
            if dir.eq_ignore_ascii_case("left") {
                return Some((Run::Shift(false, cell.row().get()), sheet));
            }
        }
        if verb == Verb::Remove && item.props.is_none() && !sheet.is_empty() {
            if litchi_sheet::Cell::from_a1(last).is_ok() {
                return Some((Run::RemoveCell, sheet));
            }
            if let Some((kind, slot)) = last.split_once('[')
                && let Some(n) = slot.strip_suffix(']')
            {
                if kind.eq_ignore_ascii_case("row") && n.parse::<u32>().is_ok() {
                    return Some((Run::DeleteRow, sheet));
                }
                if (kind.eq_ignore_ascii_case("col") || kind.eq_ignore_ascii_case("column"))
                    && (litchi_sheet::Column::from_a1(n).is_ok() || n.parse::<u32>().is_ok())
                {
                    return Some((Run::DeleteColumn, sheet));
                }
            }
        }
        if verb == Verb::Set
            && last
                .split_once(':')
                .is_some_and(|(a, b)| a.parse::<u32>().is_ok() && b.parse::<u32>().is_ok())
        {
            return Some((Run::Rows, sheet));
        }
        let Some((name, ordinal)) = last.split_once('[') else {
            if verb == Verb::Set && litchi_sheet::Cell::from_a1(last).is_ok() {
                let props = item.props.as_ref()?;
                if scalar(props) {
                    return Some((Run::Cell, sheet));
                }
                if !sheet.strip_prefix('/')?.contains('/')
                    && xlsx::write::styles::only(props)
                    && super::set_fields(item).is_ok()
                {
                    return Some((Run::Formats, sheet));
                }
            }
            return None;
        };
        let n = ordinal.strip_suffix(']')?;
        if verb == Verb::Set
            && (name.eq_ignore_ascii_case("col") || name.eq_ignore_ascii_case("column"))
            && (litchi_sheet::Column::from_a1(n).is_ok() || n.parse::<u32>().is_ok())
            && super::set_fields(item).is_ok_and(|(_, props)| {
                props.iter().all(|(key, value)| {
                    !matches!(value, crate::PropValue::List(_))
                        && xlsx::COLUMN_WRITE_TABLE.lookup(key.as_str()).is_some()
                })
            })
        {
            return Some((Run::Columns, sheet));
        }
        if n.is_empty() || !n.bytes().all(|b| b.is_ascii_digit()) {
            return None;
        }
        if verb == Verb::Set
            && name == "cf"
            && item.props.as_ref().is_some_and(|p| matches!(p.as_slice(), [(k,crate::PropValue::Int(_))] if k.as_str()=="priority"))
        {
            return Some((Run::Conditions, sheet));
        }
        if verb == Verb::Set
            && name.eq_ignore_ascii_case("row")
            && item.props.as_ref().is_some_and(|props| {
                props
                    .iter()
                    .all(|(key, _)| xlsx::ROW_WRITE_TABLE.lookup(key.as_str()).is_some())
            })
        {
            return Some((Run::Rows, sheet));
        }
        (sheet, name)
    };
    if add
        && name == "conditionalFormatting"
        && item.parent.is_some()
        && item
            .props
            .as_ref()
            .is_some_and(|p| p.get(crate::Key::wire("type")).is_some())
    {
        return Some((Run::Conditions, sheet));
    }
    if add && name.eq_ignore_ascii_case("row") {
        return Some((Run::Insert, sheet));
    }
    if matches!(verb, Verb::Set | Verb::Remove | Verb::Add)
        && !sheet.strip_prefix('/')?.contains('/')
        && xlsx::batch_drawing_keys(name, add, item.props.as_ref())
    {
        Some((Run::Drawing, sheet))
    } else {
        None
    }
}

fn apply(
    run: Run,
    edit: &mut Edit,
    history: &mut crate::transaction::ReadHistory,
    mut items: &[BatchItem<'_>],
    options: &Options,
    results: &mut Vec<ItemResult>,
) -> Result<()> {
    let stage: xlsx::BatchStage = match run {
        Run::Rows | Run::Columns => xlsx::layout_batch,
        Run::Formats => xlsx::write::styles::batch,
        Run::Insert => xlsx::insert_batch,
        Run::RemoveCell | Run::DeleteRow | Run::DeleteColumn => xlsx::remove_batch,
        Run::Shift(..) => xlsx::shift_batch,
        Run::Drawing => xlsx::drawing_batch,
        Run::Conditions => xlsx::rules_batch,
        Run::Cell => unreachable!("cells only join row runs"),
    };
    // How many items to try at once. After a refusal that names no item, the
    // file is probably full: search once, then feel the way with single items.
    let mut most = usize::MAX;
    while !items.is_empty() {
        let mut count = items.len().min(most);
        let mut refused = false;
        while count >= 2 {
            match edit.xlsx_group(&items[..count], stage) {
                Ok(outcomes) => {
                    most = most.saturating_mul(2);
                    items = &items[outcomes.len()..];
                    results.extend(outcomes.into_iter().map(|(changed, path)| {
                        ItemResult::Applied(Applied {
                            changed,
                            path,
                            warnings: Box::default(),
                            found: 0,
                        })
                    }));
                    break;
                },
                Err((at, certain)) => {
                    count = at;
                    refused = true;
                    if !certain {
                        most = 1;
                    }
                },
            }
        }
        // A singleton prefix must commit before reporting the later
        // refusal. Retry the refused command with normal warning handling.
        if count == 1 {
            single(&items[0], edit, options, results)?;
            items = &items[1..];
            if matches!(results.last(), Some(ItemResult::Applied(_))) {
                most = most.saturating_mul(2);
            }
        }
        if refused && let Some((item, rest)) = items.split_first() {
            single(item, edit, options, results)?;
            items = rest;
        }
        if !items.is_empty() && matches!(run, Run::Formats | Run::Columns) {
            edit.batch_revision(history)?;
        }
    }
    Ok(())
}

fn single(
    item: &BatchItem<'_>,
    edit: &mut Edit,
    options: &Options,
    results: &mut Vec<ItemResult>,
) -> Result<()> {
    let index = results.len();
    let result = apply_item(
        Some(FileFormat::Xlsx),
        edit,
        Verb::of(item),
        item,
        options.unsupported,
        index,
    )
    .map_err(|error| error.with_item(index));
    results.push(match result {
        Ok(applied) => ItemResult::Applied(applied),
        Err(error) if options.mode == BatchMode::BestEffort && !fatal(&error) => {
            ItemResult::Failed(error)
        },
        Err(error) => return Err(error),
    });
    Ok(())
}

#[cfg(feature = "eval")]
fn assignment_target(item: &BatchItem<'_>) -> Option<litchi_xlsx::Rect> {
    let props = item.props.as_ref()?;
    if Verb::of(item) != Verb::Set
        || props.len() != 1
        || !props
            .iter()
            .all(|(k, _)| matches!(k.as_str(), "arrayformula" | "value" | "formula" | "clear"))
    {
        return None;
    }
    let (_, at) = item.path.as_deref()?.rsplit_once('/')?;
    litchi_xlsx::Rect::from_a1(at).ok()
}
