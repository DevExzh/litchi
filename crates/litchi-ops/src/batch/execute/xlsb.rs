//! A size command closes a normal cell run. Join consecutive sizes and
//! the cell commands between them on the same sheet. Leave a trailing
//! atomic cell run intact if another command could extend it.

mod reads;

#[cfg(feature = "xlsx")]
use super::xlsx::Input;
use super::{
    Applied, BatchItem, BatchMode, Edit, ItemResult, Options, Result, TransactionError, Verb,
    set_fields,
};
use litchi_sheet::Cell;
use std::collections::HashSet;

#[cfg(not(feature = "xlsx"))]
type Input<'a, 'i> = std::iter::Peekable<&'a mut dyn Iterator<Item = Indexed<'i>>>;

type Indexed<'i> = (usize, BatchItem<'i>);

#[derive(Default)]
pub(super) struct Groups<'i> {
    items: std::vec::IntoIter<Indexed<'i>>,
    // Lengths of remaining intervals in reverse order. A singleton uses
    // normal dispatch, preserving warning policy and failure attribution.
    pending: Vec<usize>,
    // Each item can be in one original attempt and one prefix or suffix
    // retry. A repeatedly failing worksheet must not rescan every suffix.
    retry: bool,
    formats: bool,
}

fn candidate<'a>(
    item: &'a BatchItem<'_>,
    formats: bool,
) -> Option<(&'a str, usize, Option<Cell>, bool)> {
    if Verb::of(item) != Verb::Set {
        return None;
    }
    let (path, props) = set_fields(item).ok()?;
    let (sheet, last) = path.rsplit_once('/')?;
    if props.len() != 1 || sheet.strip_prefix('/')?.contains('/') {
        return None;
    }
    let (key, value) = props.iter().next()?;
    if matches!(value, crate::PropValue::List(_) | crate::PropValue::Null) {
        return None;
    }
    let (kind, number) = last
        .strip_suffix(']')
        .and_then(|s| s.split_once('['))
        .unwrap_or_default();
    let numeric = number.parse::<u32>().ok().filter(|&i| i != 0);
    let mut format = false;
    let address = match key.as_str() {
        "height"
            if kind.eq_ignore_ascii_case("row")
                && numeric.is_some_and(|i| i <= litchi_sheet::ROWS) =>
        {
            None
        },
        "width"
            if (kind.eq_ignore_ascii_case("col") || kind.eq_ignore_ascii_case("column"))
                && (numeric.is_some_and(|i| i <= litchi_sheet::COLUMNS)
                    || litchi_sheet::Column::from_a1(number).is_ok()) =>
        {
            None
        },
        "value" | "formula" => Some(Cell::from_a1(last).ok()?),
        key if formats => {
            let (_, entry) = crate::format::xlsb::CELL_WRITE_TABLE.lookup(key)?;
            if matches!(
                entry.spec.name,
                "value" | "formula" | "clear" | "type" | "runs"
            ) {
                return None;
            }
            format = true;
            Some(Cell::from_a1(last).ok()?)
        },
        _ => return None,
    };
    Some((
        sheet,
        size_of::<Indexed<'_>>() + path.len() + value.as_text().map_or(0, str::len),
        address,
        format,
    ))
}

fn cell(item: &BatchItem<'_>) -> bool {
    item.props.as_ref().is_some_and(|props| {
        props
            .iter()
            .any(|(k, _)| matches!(k.as_str(), "value" | "formula"))
    })
}

impl<'i> Groups<'i> {
    pub(super) fn next(
        &mut self,
        source: &mut Input<'_, 'i>,
        edit: &mut Edit,
        options: &Options,
        results: &mut Vec<ItemResult>,
        read_bytes: &mut usize,
        history: &mut crate::transaction::ReadHistory,
    ) -> Result<Option<Indexed<'i>>> {
        let atomic = options.mode == BatchMode::Atomic;
        let limits = options.edit.semantic_limits_value();
        loop {
            let Some(mut n) = self.pending.pop() else {
                // A worksheet-wide barrier leaves the remaining commands
                // on the ordinary stream without probing the same grid again.
                if let Some(item) = self.items.next() {
                    return Ok(Some(item));
                }
                let Some(first) = source.next() else {
                    return Ok(None);
                };
                if first.0 < limits.max_operations()
                    && matches!(results.last(), Some(ItemResult::Read(_)))
                    && let Some(mut group) = reads::collect(&first, source, limits)
                {
                    group.insert(0, first);
                    self.items = group.into_iter();
                    // Keep any trailing unpaired set for ordinary dispatch.
                    let count = self.items.len() / 2 * 2;
                    if count >= 4 {
                        results.try_reserve(count).map_err(|source| {
                            crate::Error::from(TransactionError::Allocation { source })
                                .with_item(results.len())
                        })?;
                        if reads::publish(
                            edit,
                            &self.items.as_slice()[..count],
                            results,
                            read_bytes,
                        ) {
                            self.items.nth(count - 1);
                            edit.batch_revision(history)?;
                            continue;
                        }
                    }
                    return Ok(self.items.next());
                }
                if first.0 >= limits.max_operations() || (atomic && cell(&first.1)) {
                    return Ok(Some(first));
                }
                if Verb::of(&first.1) == Verb::Add
                    && first.1.kind.as_deref().is_some_and(|k| {
                        matches!(
                            crate::path::vocabulary::WORKBOOK.canonical(k),
                            Some("row" | "col")
                        )
                    })
                {
                    // Validate before consuming lookahead. A bad assignment or
                    // a jump in position leaves the next command on the stream.
                    let mut run = crate::format::xlsb::Insertions::default();
                    if !run.push(&first.1, &limits) {
                        return Ok(Some(first));
                    }
                    let mut group = Vec::new();
                    let mut budget = limits.max_staged_bytes();
                    while let Some((i, item)) = source.peek() {
                        if *i >= limits.max_operations()
                            || Verb::of(item) != Verb::Add
                            || item.kind != first.1.kind
                            || item.parent != first.1.parent
                            || item.path != first.1.path
                            || item.props.as_ref().is_some_and(|p| p.len() > 3)
                        {
                            break;
                        }
                        let bytes = size_of::<Indexed<'_>>()
                            + item.parent.as_deref().map_or(0, str::len)
                            + item.path.as_deref().map_or(0, str::len)
                            + item.props.as_ref().map_or(0, |p| {
                                p.iter()
                                    .map(|(k, v)| {
                                        k.as_str().len() + v.as_text().map_or(0, str::len)
                                    })
                                    .sum()
                            });
                        if bytes > budget || !run.push(item, &limits) {
                            break;
                        }
                        budget -= bytes;
                        group.push(source.next().expect("peeked item"));
                    }
                    if group.is_empty() {
                        return Ok(Some(first));
                    }
                    group.insert(0, first);
                    edit.flush_pending()?;
                    if let Ok((paths, _)) = edit.isolated(|e| e.xlsb_insertions(&group, &mut run)) {
                        if paths.len() < group.len() {
                            self.items = group.into_iter();
                            self.items.nth(paths.len() - 1);
                        }
                        results.extend(paths.into_iter().map(|path| {
                            ItemResult::Applied(Applied {
                                changed: true,
                                path: Some(Box::new(path)),
                                warnings: Box::default(),
                                found: 0,
                            })
                        }));
                        continue;
                    }
                    // Preserve single-command diagnostics and warning handling.
                    self.items = group.into_iter();
                    return Ok(self.items.next());
                }
                let Some((sheet, bytes, first_cell, formats)) = candidate(&first.1, !atomic) else {
                    return Ok(Some(first));
                };
                let mut budget = limits.max_staged_bytes().saturating_sub(bytes);
                let mut group = Vec::new();
                let mut seen = HashSet::new();
                seen.extend(first_cell);
                while let Some((i, item)) = source.peek() {
                    if *i >= limits.max_operations() {
                        break;
                    }
                    let Some((parent, bytes, address, style)) = candidate(item, formats) else {
                        break;
                    };
                    if style != formats || sheet != parent || bytes > budget {
                        break;
                    }
                    // A repeated cell would flush the native edit inside
                    // the group. Keep that boundary on the input stream.
                    if address.is_some_and(|at| !seen.insert(at)) {
                        break;
                    }
                    budget -= bytes;
                    group
                        .try_reserve(2)
                        .map_err(|source| TransactionError::Allocation { source })?;
                    group.push(source.next().expect("peeked item"));
                }
                if group.is_empty() {
                    return Ok(Some(first));
                }
                group.insert(0, first);
                self.retry = false;
                self.formats = formats;
                self.pending.push(group.len());
                self.items = group.into_iter();
                continue;
            };
            let items = &self.items.as_slice()[..n];
            if atomic && cell(&items[0].1) {
                if n > 1 {
                    self.pending.push(n - 1);
                }
                return Ok(self.items.next());
            }
            // At the end of the input no later write or removal can
            // continue this cell run. Keep it in the same native edit.
            if atomic
                && (!self.pending.is_empty() || source.peek().is_some())
                && let Some(last) = items.iter().rposition(|(_, item)| !cell(item))
                && last + 1 < n
            {
                self.pending.push(n - last - 1);
                n = last + 1;
            }
            if n == 1 {
                return Ok(self.items.next());
            }
            edit.flush_pending()?;
            results
                .try_reserve(n)
                .map_err(|source| TransactionError::Allocation { source })?;
            match edit.isolated(|edit| {
                if !self.formats {
                    return edit.xlsb_group(&items[..n], options.mode);
                }
                // Use the atomic format run inside the same rollback and
                // ordered retry boundary as an isolated group of sizes.
                let mut changes = Vec::with_capacity(n);
                for (index, item) in &items[..n] {
                    item.validate()?;
                    let (path, props) = set_fields(item)?;
                    let changed = edit
                        .coalesce_set_with_policy(path, props, *index, options.unsupported)
                        .map_err(|e| e.with_item(*index))?
                        .ok_or_else(|| super::pending("format requires individual execution"))?;
                    changes.push(Ok(changed));
                }
                Ok(changes)
            }) {
                Ok((changes, _)) => {
                    let accepted = changes.len();
                    if accepted < n {
                        // A row insertion needs the preceding cells in place.
                        // Resume streaming from that row in the original order.
                        self.pending.clear();
                    }
                    results.extend(changes.into_iter().map(|result| match result {
                        Ok(changed) => ItemResult::Applied(Applied {
                            changed,
                            path: None,
                            warnings: Box::default(),
                            found: 0,
                        }),
                        Err(error) => ItemResult::Failed(error),
                    }));
                    self.items.nth(accepted - 1);
                },
                Err(error) => {
                    // Retry the accepted prefix, then dispatch the failing
                    // item alone. With no prefix or a group limit, resume
                    // ordinary execution.
                    let at = error.item().and_then(|index| index.checked_sub(items[0].0));
                    if !self.retry
                        && let Some(i) = at.filter(|&i| i > 0 && i < n)
                        && error.code() != crate::Code::LimitExceeded
                    {
                        self.retry = true;
                        if i + 1 < n {
                            self.pending.push(n - i - 1);
                        }
                        self.pending.push(1);
                        self.pending.push(i);
                    } else {
                        self.pending.clear();
                    }
                },
            }
        }
    }
}
