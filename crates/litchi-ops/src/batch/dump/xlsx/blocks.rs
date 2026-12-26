//! Preserve the cells when individual formatted sets would retain a copy
//! of the worksheet for every change, or exhaust the command count.
use super::{BatchItem, Key, Out, Props, SemanticLimits};
use litchi_sheet::Cell;

fn cell(path: Option<&str>) -> Option<(&str, &str)> {
    let (sheet, at) = path?.rsplit_once('/')?;
    Cell::from_a1(at).ok()?;
    Some((sheet, at))
}

pub(in crate::batch::dump) fn compact(out: &mut Out) {
    let limits = SemanticLimits::default();
    if out.items.len() <= limits.max_operations() {
        if out.items.len() < 16 {
            return;
        }
        let mut edits = 0usize;
        let mut bytes = 0usize;
        for item in &out.items {
            if let Some(p) = &item.props
                && cell(item.path.as_deref()).is_some()
            {
                edits += usize::from(
                    !matches!(p.as_slice(), [(k,_)] if matches!(k.as_str(), "value" | "formula")),
                );
                bytes = bytes.saturating_add(
                    128 + p
                        .iter()
                        .map(|(_, v)| v.as_text().map_or(0, str::len))
                        .sum::<usize>(),
                );
            }
        }
        if edits.saturating_mul(bytes).saturating_mul(2) < limits.max_snapshot_bytes() {
            return;
        }
    }
    if out.items.len() > 40_000 {
        fit_styles(out);
    }
    pack(out);
}

// Keep row settings adjacent so they share the row writer. Never split
// one cell across blocks or move it past a non-row command.
#[cold]
fn pack(out: &mut Out) {
    let mut blocks: Vec<BatchItem<'static>> = Vec::new();
    let mut remaining = 0;
    for item in std::mem::take(&mut out.items) {
        let Some((sheet, at)) = cell(item.path.as_deref()) else {
            if super::history::rows(item.path.as_deref().unwrap_or_default()) == 0 {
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
        let cost = props.iter().fold(1024usize, |sum, (k, v)| {
            sum.saturating_add(64 + k.as_str().len() + 2 * v.as_text().map_or(0, str::len))
        });
        if cost > remaining
            || blocks
                .last()
                .is_none_or(|b| b.path.as_deref() != Some(sheet))
        {
            let mut block = BatchItem::new("import");
            block.kind = Some("cells".into());
            block.path = Some(sheet.to_owned().into());
            blocks.push(block);
            remaining = SemanticLimits::default().max_staged_bytes();
        }
        let block = blocks.last_mut().expect("started a worksheet block");
        let fields = block.props.get_or_insert_with(Props::new);
        for (k, v) in props {
            fields.push(Key::wire(format!("{at}.{}", k.as_str())), v);
        }
        remaining = remaining.saturating_sub(cost);
    }
    out.items.append(&mut blocks);
}

// Publication counts XML attributes per part. A styled inline string
// uses r, t, s and xml:space. Reserve the grid first, leaving room for
// worksheet settings and merges before allocating the optional s fields.
#[cold]
fn fit_styles(out: &mut Out) {
    let sheet = |i: &BatchItem<'_>| {
        i.path
            .as_deref()?
            .strip_prefix("/sheet[")?
            .split_once(']')?
            .0
            .parse::<usize>()
            .ok()
    };
    for run in out.items.chunk_by_mut(|a, b| sheet(a) == sheet(b)) {
        let Some(index) = sheet(&run[0]) else {
            continue;
        };
        if run.len() < 40_000 {
            continue;
        }
        let mut room = 240_000usize;
        let mut last = None;
        for item in run.iter() {
            let Some(props) = &item.props else { continue };
            if let Some((_, at)) = cell(item.path.as_deref()) {
                let row = Cell::from_a1(at).ok().map(|c| c.row());
                let text = props
                    .get(Key::wire("value"))
                    .and_then(crate::PropValue::as_text)
                    .is_some();
                room = room.saturating_sub(1 + usize::from(row != last) + 2 * usize::from(text));
                last = row;
            } else {
                let rows = super::history::rows(item.path.as_deref().unwrap_or_default());
                room = room.saturating_sub(2 * props.len() * rows.max(1));
            }
        }
        let mut skipped = false;
        for item in run {
            if let Some(props) = &mut item.props
                && cell(item.path.as_deref()).is_some()
                && props
                    .iter()
                    .any(|(k, _)| !matches!(k.as_str(), "value" | "formula" | "type"))
            {
                if room == 0 {
                    props.retain(&mut |k, _| matches!(k, "value" | "formula" | "type"));
                    skipped = true;
                } else {
                    room -= 1
                }
            }
        }
        if skipped {
            out.warnings.push(crate::Error::new(
                crate::Code::UnsupportedProperty,
                format!("dump skipped XLSX cell formatting at the XML attribute limit on /sheet[{index}]"),
            ));
        }
    }
}
