//! Build the rectangular grid in one item. Only cells containing the
//! data delimiters need separate text assignments.

pub(super) mod objects;
pub(super) mod stories;

use super::{Code, ElementKind, Error, FileFormat, Out, Props};
use crate::{Key, format::rtf::Node, transaction::SemanticLimits};
use litchi_rtf::{TableCellBorders, TableRowBorders, TableRowHeight};

#[derive(Default)]
pub(super) struct Tables {
    pub(super) pending: Vec<(usize, super::BatchItem<'static>)>,
    bytes: usize,
    warned: bool,
    lists: std::collections::HashMap<i32, (&'static str, u8, i32)>,
    warned_numbering: bool,
}

pub(super) fn table(out: &mut Out, node: &Node<'_>, parent: &str) {
    if !emit(out, node, parent) && !out.rtf_tables.warned {
        out.rtf_tables.warned = true;
        out.warnings.push(
            Error::new(
                Code::UnsupportedProperty,
                "dump omitted RTF tables outside the body, unsupported cell content or formatting, or tables beyond replay limits",
            )
            .with_format(FileFormat::Rtf),
        );
    }
}

/// Half the space between cells that `add table` writes, in twips.
const ADDED_HALF_GAP: u16 = 108;

/// The cell borders `add table` writes for a table with these row borders.
fn added_borders(
    row: &TableRowBorders,
    r: usize,
    last_row: usize,
    c: usize,
    last_col: usize,
) -> TableCellBorders {
    let side = |outer: bool, edge, inner| if outer { edge } else { inner };
    TableCellBorders {
        top: side(r == 0, row.top, row.horizontal),
        bottom: side(r == last_row, row.bottom, row.horizontal),
        left: side(c == 0, row.left, row.vertical),
        right: side(c == last_col, row.right, row.vertical),
        ..Default::default()
    }
}

fn emit(out: &mut Out, node: &Node<'_>, parent: &str) -> bool {
    let Some((table, body, position, loss)) = node.replay_table() else {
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
    let mut exact = !loss;
    let mut data = String::new();
    let mut extra = Vec::new();
    let mut props = Props::new();
    let alignment = first.layout().alignment;
    let indent = first.geometry().indent();
    let alignment =
        alignment.filter(|&a| table.rows().iter().all(|r| r.layout().alignment == Some(a)));
    if let Some(align) = alignment {
        use litchi_rtf::TableRowAlignment as Align;
        props.push(
            Key::wire("align"),
            match align {
                Align::Left => "left",
                Align::Center => "center",
                Align::Right => "right",
            },
        );
    }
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
    let width = if !widths.is_empty() && first.cell_count() == cols {
        props.push(Key::wire("colWidths"), widths);
        last - left
    } else {
        exact = false;
        8640
    };
    let mut replay_left = 0;
    if let Some(n) = indent.filter(|n| {
        n.unit() == litchi_rtf::TableIndentUnit::Twips
            && (-31680..=31680).contains(&n.value())
            && table
                .rows()
                .iter()
                .all(|r| r.geometry().indent() == Some(*n))
    }) && let Some(edge) =
        litchi_rtf::edit::TableFormat::added_left_edge(alignment, Some(n.value()), width)
    {
        replay_left = edge;
        props.push(Key::wire("indent"), n.value().to_string());
    } else if indent.is_some() {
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
    let last_row = table.row_count() - 1;
    for (r, row) in table.rows().iter().enumerate() {
        let geometry = row.geometry();
        exact &= row.cell_count() == cols
            && row.borders() == borders
            && row.table_style().is_none()
            && *row.padding() == Default::default()
            && *row.spacing() == Default::default()
            && row.direction().is_none()
            && geometry.height() == TableRowHeight::Automatic
            && geometry.left_edge_twips().unwrap_or(0) == replay_left
            && !geometry.has_unresolved_indent()
            && geometry.indent() == indent
            && geometry.half_gap_twips() == Some(ADDED_HALF_GAP)
            && row.positioning().is_empty()
            && row.shading() == Default::default()
            && !row.layout().header
            && !row.layout().keep_together
            && !row.layout().keep_with_following
            && row.layout().alignment == alignment;
        if r != 0 {
            data.push(';');
        }
        for (i, c) in row.cells().iter().enumerate() {
            exact &= c.merge() == Default::default()
                && c.story_events().is_empty()
                && c.picture_references().is_empty()
                && c.paragraphs().iter().all(|p| {
                    p.alignment() == litchi_rtf::Alignment::Left
                        && !p.has_additional_formatting()
                        && p.frame().is_none()
                })
                && *c.layout() == Default::default()
                && *c.padding() == Default::default()
                && *c.spacing() == Default::default()
                && c.shading() == Default::default()
                && *c.borders() == added_borders(borders, r, last_row, i, cols - 1)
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
    // Tables share one body edit. Charge the complete encoded grid and
    // any later cell text commands against the same replay limits.
    let bytes = state.bytes.saturating_add(size);
    let t = state.pending.len() + 1;
    let operations = out.items.len() + t + extra.len();
    let overhead = operations.saturating_mul(512);
    if operations > limits.max_operations()
        || bytes.saturating_add(body).saturating_add(overhead) > limits.max_staged_bytes()
        || bytes / 4 + body + overhead / 4 >= litchi_rtf::SourceLimits::default().max_events()
    {
        return false;
    }
    state.bytes = bytes;
    props.push(Key::wire("rows"), table.row_count());
    props.push(Key::wire("cols"), cols);
    props.push(Key::wire("data"), data);
    out.add(parent, ElementKind::Table, props);
    if let Some(item) = out.items.pop() {
        out.rtf_tables.pending.push((position, item));
    }
    for (r, i, text) in extra {
        out.set(
            &format!("{parent}/tbl[{t}]/tr[{}]/tc[{}]", r + 1, i + 1),
            Props::new().with(Key::wire("text"), text.to_owned()),
        );
    }
    exact
}

// Body children expose paragraphs first. Merge the two ordered streams,
// keeping delimiter-bearing cell assignments after all the adds.
pub(super) fn order(out: &mut Out, first: usize) {
    let mut pending = std::mem::take(&mut out.rtf_tables.pending)
        .into_iter()
        .peekable();
    let mut paragraphs = 0;
    for item in out.items.split_off(first) {
        let paragraph = item.kind.as_deref() == Some("paragraph");
        if paragraph || item.command.as_str() == "set" {
            while let Some((_, table)) = pending.next_if(|(n, _)| *n <= paragraphs) {
                out.items.push(table);
            }
        }
        paragraphs += usize::from(paragraph);
        out.items.push(item);
    }
    for (_, table) in pending {
        out.items.push(table);
    }
}

/// Replay the first use of each list with a new definition. Later uses
/// refer to that override without restarting the counter.
pub(super) fn number(out: &mut Out, node: &Node<'_>, props: &mut Props<'static>) {
    let Some(p) = node.body_paragraph() else {
        return;
    };
    let p = p.format();
    let Some(id) = p.list_override().filter(|id| *id > 0) else {
        return;
    };
    let level = p.list_level().unwrap_or(0);
    let mut exact = false;
    if let Some((style, start, simple)) = node.file().list_level(p).filter(|(_, s, _)| *s >= 0) {
        if let Some(&(first, l, s)) = out.rtf_tables.lists.get(&id) {
            exact = style == first && start == if level == l { s } else { 1 };
        } else if out.rtf_tables.lists.len() < 512 {
            out.rtf_tables.lists.insert(id, (style, level, start));
            props.push(Key::wire("listStyle"), style);
            props.push(Key::wire("start"), start.to_string());
            exact = true;
        }
        exact &= simple;
        if out.rtf_tables.lists.contains_key(&id) {
            props.push(Key::wire("numId"), id.to_string());
            props.push(Key::wire("numLevel"), level.to_string());
        }
    }
    if !exact && !out.rtf_tables.warned_numbering {
        out.rtf_tables.warned_numbering = true;
        out.warnings.push(
            Error::new(
                Code::UnsupportedProperty,
                "dump omitted unsupported RTF list definitions or levels",
            )
            .with_property_wire("numId"),
        );
    }
}

/// A replayed run needs one Unicode control per UTF-16 unit. A plain
/// body replacement can use literal spans and preserve paragraph breaks.
pub(super) fn needs_plain_text(file: &crate::format::rtf::Rtf) -> bool {
    let package = file.package();
    package.paragraph_count() >= SemanticLimits::default().max_operations()
        || file.near_replay_limit()
            && package
                .text()
                .encode_utf16()
                .count()
                .saturating_add(package.paragraph_count().saturating_mul(160))
                .saturating_add(package.raw().blocks().len().saturating_mul(64))
                >= litchi_rtf::SourceLimits::DEFAULT_MAX_EVENTS
}

/// Keep only the body text when its individual paragraphs and runs
/// would exhaust the limits before the rest of the document can replay.
pub(super) fn plain_text(out: &mut Out, file: &crate::format::rtf::Rtf) {
    out.items.truncate(1);
    let text = file.package().text();
    let mut end = 0;
    let mut events = litchi_rtf::SourceLimits::DEFAULT_MAX_EVENTS - 64;
    // The plain paragraph addition and replacement are separate edits.
    // The latter charges its action and the complete replacement text.
    let budget = SemanticLimits::default().max_staged_bytes()
        - std::mem::size_of::<litchi_rtf::edit::ParagraphTextReplacement>();
    for ch in text.chars() {
        // Escapes and their fallback bytes can split a literal span.
        let cost = match ch {
            '\n' | '\t' | '\\' | '{' | '}' => 2,
            ch if ch.is_control() => break,
            ch if ch.is_ascii() => 0,
            ch => 2 * ch.len_utf16() + 1,
        };
        if cost > events || end + ch.len_utf8() > budget {
            break;
        }
        events -= cost;
        end += ch.len_utf8();
    }
    if let Some(body) = text.get(..end).filter(|s| !s.is_empty()) {
        let props = |s: &str| Props::new().with(Key::wire("text"), s.to_owned());
        // Adding a paragraph rejects embedded breaks. A single literal
        // gives the subsequent multiline replacement an editable span.
        if body.contains(['\n', '\t']) {
            out.add("/body", ElementKind::Paragraph, props(" "));
            out.set("/body/p[1]", props(body));
        } else {
            out.add("/body", ElementKind::Paragraph, props(body));
        }
    }
    let reason = if end == text.len() {
        "RTF replay limits allow only plain body text, omitting formatting and other content"
    } else {
        "RTF replay limits allow only the beginning of the plain body text, omitting the rest"
    };
    out.warnings
        .push(Error::new(Code::UnsupportedProperty, reason).with_format(FileFormat::Rtf));
}
