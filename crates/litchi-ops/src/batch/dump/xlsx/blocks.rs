//! Preserve the cells when individual formatted sets would retain a copy
//! of the worksheet for every change, or exhaust the command count.
use super::{BatchItem, Key, Out, Props, SemanticLimits};
use super::{Omissions, order, row_sheet, sheet_number, trial};
use litchi_sheet::Cell;

fn cell(path: Option<&str>) -> Option<(&str, &str)> {
    let (sheet, at) = path?.rsplit_once('/')?;
    Cell::from_a1(at).ok()?;
    Some((sheet, at))
}

/// When plain assignments do not replay, try a single native edit per
/// block instead. Only the transaction's staging and target limits affect
/// block boundaries. The batch trial decides whether the result fits.
pub(super) fn prepare(out: &mut Out, extra: usize, omitted: &mut Omissions) -> Option<usize> {
    let limit = SemanticLimits::default().max_operations();
    let crowded = out.items.len() + extra > limit;
    if (!crowded && !order::near_limit(&out.items))
        || !out.items.iter().any(|i| cell(i.path.as_deref()).is_some())
        || (!crowded && trial::accepts(out.format, &out.items))
    {
        return None;
    }
    pack(out);
    if !order::near_limit(&out.items) || trial::accepts(out.format, &out.items) {
        return None;
    }
    // The values have priority over their formatting. A full worksheet
    // can fit without the styles even when publication of both failed.
    let mut changed = false;
    out.items.retain_mut(|item| {
        if item.kind.as_deref() != Some("cells") {
            return true;
        }
        let Some(fields) = &mut item.props else {
            return false;
        };
        let len = fields.len();
        fields.retain(&mut |k, _| {
            k.ends_with(".value") || k.ends_with(".formula") || k.ends_with(".type")
        });
        if fields.len() != len {
            changed = true;
            let sheet = item.path.as_deref().and_then(sheet_number).unwrap_or(0);
            omitted.note(sheet, "cell formatting");
        }
        !fields.is_empty()
    });
    if changed && trial::accepts(out.format, &out.items) {
        return None;
    }
    // If the cells alone still fail, keep the original scalar command
    // prefix whenever it replays, and let settle rank the remaining blocks.
    Some(prefix(out, limit - 1))
}

/// Split a refused block only between complete cells. Avoid a single
/// all-or-nothing item even for a very large shared string expanded often.
#[cold]
fn prefix(out: &mut Out, limit: usize) -> usize {
    let total = out
        .items
        .iter()
        .filter(|i| i.kind.as_deref() == Some("cells"))
        .map(count)
        .sum::<usize>();
    let mut kept = 0;

    let mut end = 0;
    for item in std::mem::take(&mut out.items) {
        if item.kind.as_deref() != Some("cells") {
            out.items.push(item);
            continue;
        }
        let mut fields = Props::new();
        let flush = |out: &mut Out, fields: &mut Props<'static>| {
            let mut part = BatchItem::new("import");
            part.path = item.path.clone();
            part.kind = Some("cells".into());
            part.props = Some(std::mem::take(fields));
            out.items.push(part);
        };
        let Some(props) = item.props else { continue };
        let step = if total <= limit {
            total.div_ceil(8).max(1)
        } else {
            limit
        };
        let mut n = 0;
        for (key, value) in props {
            let Some((at, _)) = key.as_str().split_once('.') else {
                continue;
            };
            let previous = fields
                .as_slice()
                .last()
                .and_then(|(k, _)| k.as_str().split_once('.'))
                .map(|(addr, _)| addr);
            if previous != Some(at) {
                if n > 0 && (kept == limit || n == step) {
                    flush(out, &mut fields);

                    n = 0;
                }
                if kept == limit {
                    end = out.items.len();
                }
                kept += 1;
                n += 1;
            }
            fields.push(key, value);
        }
        if n > 0 {
            flush(out, &mut fields);
        }
    }
    if end > 0 && trial::accepts(out.format, &out.items[..end]) {
        out.items[..end]
            .iter()
            .filter(|i| i.kind.as_deref() == Some("cells"))
            .count()
    } else {
        0
    }
}

pub(super) fn count(item: &BatchItem<'_>) -> usize {
    item.props
        .iter()
        .flat_map(|p| p.iter())
        .filter(|(k, _)| k.as_str().ends_with(".value") || k.as_str().ends_with(".formula"))
        .count()
}

pub(super) fn empty(item: &BatchItem<'_>) -> bool {
    item.props
        .as_ref()
        .and_then(|p| p.get(Key::wire("value")))
        .and_then(crate::PropValue::as_text)
        == Some("")
}

/// Table names can be implicit arguments or the root of a structured reference.
pub(super) fn tables(items: &[BatchItem<'_>], used: &mut std::collections::HashSet<String>) {
    use litchi_sheet::formula::{Expr, text};
    for item in items {
        let Some(props) = &item.props else { continue };
        for (k, v) in props.iter() {
            if (k.as_str() == "formula" || k.as_str().ends_with(".formula"))
                && let Some(Ok(expr)) = v.as_text().map(text::parse)
            {
                expr.walk(&mut |node| match node {
                    Expr::Structured(s) => {
                        if let Some((name, _)) = s.split_once('[') {
                            used.insert(name.to_uppercase());
                        }
                    },
                    Expr::Name(n) => {
                        used.insert(n.name.to_uppercase());
                    },
                    _ => {},
                });
            }
        }
    }
}

// Keep row settings adjacent so they share the row writer. Never split
// one cell across blocks or move it past a non-row command.
#[cold]
fn pack(out: &mut Out) {
    let mut blocks: Vec<BatchItem<'static>> = Vec::new();
    let limits = SemanticLimits::default();
    let mut remaining = 0;
    let mut targets = 0;
    for item in std::mem::take(&mut out.items) {
        let Some((sheet, at)) = cell(item.path.as_deref()) else {
            if item.path.as_deref().and_then(row_sheet).is_none() {
                out.items.append(&mut blocks);
            }
            out.items.push(item);
            continue;
        };
        let Some(props) = item.props else { continue };
        if props.is_empty() {
            continue;
        }
        // Reserve the native action, fill and border, plus the qualified
        // key and both the wire and native payload for each assignment.
        let base = if matches!(props.as_slice(),[(k,_)] if matches!(k.as_str(),"formula"|"value")) {
            crate::format::xlsx::write::dump::CELL_OVERHEAD + 32
        } else {
            1024
        };
        let cost = props.iter().fold(base, |sum, (k, v)| {
            sum.saturating_add(64 + k.as_str().len() + 2 * v.as_text().map_or(0, str::len))
        });
        if cost > remaining
            || targets == limits.max_expanded_targets()
            || blocks
                .last()
                .is_none_or(|b| b.path.as_deref() != Some(sheet))
        {
            let mut block = BatchItem::new("import");
            block.kind = Some("cells".into());
            block.path = Some(sheet.to_owned().into());
            blocks.push(block);
            remaining = limits.max_staged_bytes();
            targets = 0;
        }
        let block = blocks.last_mut().expect("started a worksheet block");
        let fields = block.props.get_or_insert_with(Props::new);
        for (k, v) in props {
            fields.push(Key::wire(format!("{at}.{}", k.as_str())), v);
        }
        targets += 1;
        remaining = remaining.saturating_sub(cost);
    }
    out.items.append(&mut blocks);
}
