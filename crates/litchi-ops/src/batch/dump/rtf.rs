//! Build the rectangular grid in one item. Only cells containing the
//! data delimiters need separate text assignments.

use super::{Code, ElementKind, Error, FileFormat, Out, Props};
use crate::{Key, format::rtf::Node, transaction::SemanticLimits};

#[derive(Default)]
pub(super) struct Tables {
    count: usize,
    edits: usize,
    bytes: usize,
    warned: bool,
}

pub(super) fn table(out: &mut Out, node: &Node<'_>, parent: &str) {
    if !emit(out, node, parent) && !out.rtf_tables.warned {
        out.rtf_tables.warned = true;
        out.warnings.push(
            Error::new(
                Code::UnsupportedProperty,
                "dump omitted RTF table formatting, nested content or cells outside replay limits",
            )
            .with_format(FileFormat::Rtf),
        );
    }
}

fn emit(out: &mut Out, node: &Node<'_>, parent: &str) -> bool {
    let Some((table, body)) = node.replay_table() else {
        return false;
    };
    let Some(first) = table.rows().first() else {
        return false;
    };
    let cols = table
        .rows()
        .iter()
        .map(|r| r.cell_count())
        .max()
        .unwrap_or(0);
    let cells = cols.saturating_mul(table.row_count());
    let limits = SemanticLimits::default();
    if cols == 0 || cells > limits.max_staged_bytes() / 512 {
        return false;
    }
    let mut exact = true;
    let mut data = String::new();
    let mut extra = Vec::new();
    let mut props = Props::new();
    let mut widths = String::new();
    let left = first.geometry().left_edge_twips().unwrap_or(0);
    let mut last = left;
    for c in first.cells() {
        let Some(edge) = c
            .right_boundary()
            .filter(|&e| e > last && e.saturating_sub(left) <= 31680)
        else {
            widths.clear();
            break;
        };
        if !widths.is_empty() {
            widths.push(',');
        }
        widths.push_str(&edge.saturating_sub(last).to_string());
        last = edge;
    }
    if !widths.is_empty() && first.cell_count() == cols {
        props.push(Key::wire("colWidths"), widths);
    } else {
        exact = false;
    }
    let borders = first.borders();
    for (key, side) in [
        ("border.top", borders.top),
        ("border.bottom", borders.bottom),
        ("border.left", borders.left),
        ("border.right", borders.right),
        ("border.horizontal", borders.horizontal),
        ("border.vertical", borders.vertical),
    ] {
        if let Some(b) = side {
            if let Some(text) = node.table_border(&b) {
                props.push(Key::wire(key), text);
            } else {
                exact = false;
            }
        }
    }
    let mut size = cells * 512;
    for (r, row) in table.rows().iter().enumerate() {
        exact &= row.cell_count() == cols
            && row.borders() == borders
            && row.table_style().is_none()
            && *row.layout() == Default::default();
        if r != 0 {
            data.push(';');
        }
        for (i, c) in row.cells().iter().enumerate() {
            exact &= c.merge() == Default::default()
                && c.nested_tables().is_empty()
                && c.shading() == Default::default()
                && first
                    .cells()
                    .get(i)
                    .is_some_and(|a| a.right_boundary() == c.right_boundary());
            let text = c.text();
            size = size.saturating_add(text.len().saturating_mul(12));
            if size > limits.max_staged_bytes()
                || text
                    .chars()
                    .any(|ch| ch.is_control() && !matches!(ch, '\t' | '\n'))
            {
                return false;
            }
            if i != 0 {
                data.push(',');
            }
            if text.contains([',', ';']) {
                extra.push((r, i, text));
            } else {
                data.push_str(text);
            }
        }
    }
    let state = &mut out.rtf_tables;
    let edits = state.edits + 1 + usize::from(!extra.is_empty());
    // RTF history retains the two source snapshots and a copy of each
    // endpoint in a structural patch. Include body text (Unicode escapes)
    // and paragraph/run controls in every edit, even for tiny tables.
    let bytes = state.bytes.saturating_add(size);
    let overhead = out.items.len().saturating_mul(512);
    let snapshot = bytes
        .saturating_add(body.saturating_mul(10))
        .saturating_add(overhead);
    let events = bytes / 4 + body + overhead / 4;
    if out.items.len() + 1 + extra.len() > limits.max_operations()
        || snapshot.saturating_mul(edits) > limits.max_snapshot_bytes() / 8
        || events >= litchi_rtf::SourceLimits::default().max_events()
    {
        return false;
    }
    state.count += 1;
    state.edits = edits;
    state.bytes = bytes;
    let t = state.count;
    props.push(Key::wire("rows"), table.row_count());
    props.push(Key::wire("cols"), cols);
    props.push(Key::wire("data"), data);
    out.add(parent, ElementKind::Table, props);
    for (r, i, text) in extra {
        out.set(
            &format!("{parent}/tbl[{t}]/tr[{}]/tc[{}]", r + 1, i + 1),
            Props::new().with(Key::wire("text"), text.to_owned()),
        );
    }
    exact
}
