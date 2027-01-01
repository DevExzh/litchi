//! Build the rectangular grid in one item. Only cells containing the
//! data delimiters need separate text assignments.

pub(super) mod definitions;
pub(super) mod objects;
pub(super) mod stories;

use super::{Code, ElementKind, Error, FileFormat, Out, Props};
use crate::{Key, format::rtf::Node, transaction::SemanticLimits};
use litchi_rtf::{TableCellBorders, TableRowBorders, TableRowHeight};

#[derive(Default)]
pub(super) struct Tables {
    labels: objects::bookmarks::Labels,
    pub(super) pending: Vec<(usize, super::BatchItem<'static>)>,
    bytes: usize,
    warned: bool,
    warned_nested: bool,
    warned_indent: bool,
    lists: std::collections::HashMap<i32, (&'static str, u8, i32)>,
    custom_numbering: bool,
    room_for_info: bool,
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
        if let Some(unit) = geometry.unknown_indent_unit() {
            if !out.rtf_tables.warned_indent {
                out.rtf_tables.warned_indent = true;
                out.warnings.push(Error::new(Code::UnsupportedProperty,
                    format!(r"dump omitted the indent of RTF tables with an unrecognized unit such as \tblindtype{unit}"))
                    .with_format(FileFormat::Rtf).with_property_wire("indent"));
            }
        } else {
            exact &= !geometry.has_unresolved_indent()
                && geometry.left_edge_twips().unwrap_or(0) == replay_left;
        }
        exact &= row.cell_count() == cols
            && row.borders() == borders
            && row.table_style().is_none()
            && *row.padding() == Default::default()
            && *row.spacing() == Default::default()
            && row.direction().is_none()
            && geometry.height() == TableRowHeight::Automatic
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
            if !out.rtf_tables.warned_nested && !c.nested_tables().is_empty() {
                out.rtf_tables.warned_nested = true;
                out.warnings.push(
                    Error::new(
                        Code::UnsupportedElement,
                        "dump omits nested RTF tables and their cell text",
                    )
                    .with_format(FileFormat::Rtf),
                );
            }
            exact &= c.merge() == Default::default()
                && c.story_events().is_empty()
                && c.picture_references().is_empty()
                && c.paragraphs().iter().all(|p| {
                    p.alignment() == litchi_rtf::Alignment::Left
                        && !p.has_additional_formatting()
                        && p.frame().is_none()
                        // The cell text editor writes a newline as \par. A
                        // newline inside the paragraph came from \line.
                        && !c.text().get(p.text_range()).is_some_and(|s| s.contains('\n'))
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

// Keep cells containing delimiters after every body add. A set between
// tables would close the group and cost a new snapshot on each replay.
pub(super) fn order(out: &mut Out, first: usize) {
    let mut pending = std::mem::take(&mut out.rtf_tables.pending)
        .into_iter()
        .peekable();
    let mut paragraphs = 0;
    let mut cells = Vec::new();
    for item in out.items.split_off(first) {
        if item.command.as_str() == "set" {
            cells.push(item);
            continue;
        }
        let paragraph = item.kind.as_deref() == Some("paragraph");
        if paragraph {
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
    out.items.extend(cells);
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
    out.rtf_tables.custom_numbering |= !exact;
}

/// One command per paragraph for bodies whose ordinary run script would
/// exceed the batch limit or emit too many Unicode controls on replay.
/// Keep the replayable prefix so later references never outlive their list.
pub(super) fn compact(out: &mut Out, file: &crate::format::rtf::Rtf) -> bool {
    let limits = SemanticLimits::default();
    let body = file.package().body();
    let max = limits.max_operations();
    let mut events = litchi_rtf::read::SourceLimits::DEFAULT_MAX_EVENTS;
    if out.items.len() <= max {
        if !out.limit_rtf_scripts {
            return false;
        }
        let used = body
            .runs()
            .map(|r| {
                // Long printable ASCII runs use the ordinary span writer.
                let text = r.text();
                if text.len() >= events / 2 && text.is_ascii() {
                    text.bytes()
                        .filter(|b| matches!(*b, b'{' | b'}' | b'\\' | 0..=31))
                        .count()
                } else {
                    text.encode_utf16().count()
                }
            })
            .sum::<usize>()
            .saturating_add(out.items.len().saturating_mul(32));
        if used < events {
            // Long ASCII spans can leave plenty of room. Reserve up to three
            // events per UTF-16 unit for nine text properties plus controls.
            out.rtf_tables.room_for_info = events - used >= 8192;
            return false;
        }
    }
    let mut budget = limits.max_staged_bytes();
    let mut paragraphs = body.paragraphs();
    let mut count = 1;
    out.items.retain_mut(|item| {
        if item.command.as_str() == "meta" {
            return true;
        }
        if count >= max
            || item.kind.as_deref() != Some("paragraph")
            || item.parent.as_deref() != Some("/body")
        {
            return false;
        }
        let Some(p) = paragraphs.next() else {
            return false;
        };
        let props = item.props.get_or_insert_with(Props::new);
        props.retain(&mut |key, _| {
            matches!(key, "align" | "numId" | "listStyle" | "numLevel" | "start")
        });
        let definition = props.get(Key::wire("listStyle")).is_some();
        let text = p.to_text().replace(char::is_control, " ");
        let charge = text.len()
            + size_of::<litchi_rtf::edit::ParagraphAppearance>()
            + size_of::<String>()
            + if definition { 2048 } else { 0 };
        // The text writer emits plain ASCII spans directly. Escaped bytes
        // and UTF-16 units each need a control and possibly a fallback.
        let controls = 32
            + if definition { 256 } else { 0 }
            + 2 * text
                .bytes()
                .filter(|b| !b.is_ascii() || matches!(*b, b'{' | b'}' | b'\\'))
                .count();
        if charge > budget || controls > events {
            count = max;
            return false;
        }
        budget -= charge;
        events -= controls;
        if props.get(Key::wire("numId")).is_none() {
            props.push(Key::wire("listStyle"), "none");
        }
        props.push(Key::wire("text"), text);
        count += 1;
        true
    });
    out.warnings.push(Error::new(Code::UnsupportedElement,
        "dump kept RTF body text and supported list settings within replay limits, flattening inline controls and omitting other formatting, objects, tables, stories and any remaining paragraphs"));
    true
}

/// One final edit leaves the body and object batches intact. Account for
/// both endpoints of that edit before extending a nearly full replay.
pub(super) fn properties(
    out: &mut Out,
    root: &super::Node<'_>,
    file: &crate::format::rtf::Rtf,
) -> crate::Result<()> {
    if !file.document().form_fields().is_empty() {
        out.warnings.push(Error::new(
            Code::UnsupportedElement,
            "dump omits legacy RTF form fields (/formfield) and their settings",
        ));
    }
    if !matches!(file.package().ole_count(), Ok(0)) {
        out.warnings.push(Error::new(
            Code::UnsupportedElement,
            "dump omitted RTF embedded and linked objects (/ole) and their previews",
        ));
    }
    if let Some(warning) = file.equation_warning() {
        out.warnings.push(warning);
    }
    let mut props = out.props(root, ElementKind::Document, super::Command::Set, &[])?;
    let mut omitted = crate::format::rtf::write::metadata::filter_replay(file, &mut props);
    let limits = SemanticLimits::default();
    let package = file.package();
    if !package.raw().protection_ranges().is_empty() || !package.raw().editable_regions().is_empty()
    {
        out.warnings.push(
            Error::new(
                Code::UnsupportedElement,
                "dump omits RTF editing permissions",
            )
            .with_format(FileFormat::Rtf),
        );
    }
    if !package
        .tracked_changes()
        .is_ok_and(|changes| changes.is_empty())
    {
        out.warnings.push(Error::new(Code::UnsupportedElement,"dump omits RTF revision marks. Accept or reject tracked changes before dumping to choose which text to keep").with_format(FileFormat::Rtf));
    }
    let steps = out.items.len();
    let endpoints = package
        .body()
        .len()
        .saturating_add(steps.saturating_mul(256))
        .saturating_mul(2);
    let separate = package
        .notes()
        .len()
        .saturating_add(package.annotations().len())
        .saturating_add(2);
    if steps + props.len() > limits.max_operations()
        || endpoints.saturating_mul(separate) >= limits.max_snapshot_bytes()
        || (out.limit_rtf_scripts && !out.rtf_tables.room_for_info)
    {
        omitted |= !props.is_empty();
    } else {
        out.set("/", props);
    }
    if omitted || package.tolerance_report().skipped_info_text() {
        out.warnings.push(Error::new(Code::UnsupportedProperty,
            "dump omitted RTF document properties outside Word's supported values or replay limits").with_format(FileFormat::Rtf));
    }
    Ok(())
}
