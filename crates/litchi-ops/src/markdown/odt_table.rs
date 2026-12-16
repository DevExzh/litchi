//! Render ordered ODT cells without cloning the row and paragraph trees.

use std::fmt::Write;

use litchi_core::text_output::{DEFAULT_MAX_TEXT_OUTPUT_BYTES, DEFAULT_MAX_TEXT_OUTPUT_CELLS};
use litchi_markdown::{MarkdownOptions, TableStyle};
use litchi_odt::elements::table::Table;

use super::{odt_error, table};
use crate::Result;

/// Bound the *additional* work of expanding repeat attributes across the
/// document. If a table cannot be expanded, retain its physical cells once.
#[derive(Default)]
pub(super) struct Repetitions {
    cells: usize,
    bytes: usize,
}

impl Repetitions {
    fn charge(&mut self, copies: usize, bytes: usize) {
        self.cells = self.cells.saturating_add(copies);
        self.bytes = self.bytes.saturating_add(copies.saturating_mul(bytes));
    }
}

struct Layout {
    merged: bool,
    width: usize,
    expand: bool,
}

impl Layout {
    fn measure(source: &Table, indent: usize, budget: &mut Repetitions) -> Result<Self> {
        let mut merged = false;
        let mut physical = 0;
        let mut logical = 0;
        let mut extra = Repetitions::default();
        for row in source.display_rows() {
            let copies = row.repeat_count();
            extra.charge(copies - 1, 16usize.saturating_add(indent));
            let mut stored = 0;
            let mut width = 0usize;
            for cell in row.cells() {
                merged |= cell.colspan() > 1 || cell.rowspan() > 1;
                stored += 1;
                let repeated = cell.repeat_count();
                width = width.saturating_add(repeated);
                let count = copies.saturating_mul(repeated) - 1;
                if count != 0 {
                    // Include escaping, span attributes, delimiters and indentation.
                    let text = cell.text().map_err(odt_error)?;
                    extra.charge(
                        count,
                        text.len()
                            .saturating_mul(6)
                            .saturating_add(96)
                            .saturating_add(indent.saturating_mul(2)),
                    );
                }
            }
            physical = physical.max(stored);
            logical = logical.max(width);
        }
        let expand = extra.cells <= DEFAULT_MAX_TEXT_OUTPUT_CELLS as usize - budget.cells
            && extra.bytes <= DEFAULT_MAX_TEXT_OUTPUT_BYTES as usize - budget.bytes;
        if expand {
            budget.cells += extra.cells;
            budget.bytes += extra.bytes;
        }
        Ok(Self {
            merged,
            width: if expand { logical } else { physical },
            expand,
        })
    }

    fn copies(&self, count: usize) -> usize {
        if self.expand { count } else { 1 }
    }
}

pub(super) fn write(
    out: &mut String,
    source: &Table,
    options: &MarkdownOptions,
    budget: &mut Repetitions,
) -> Result<()> {
    let layout = Layout::measure(source, options.html_table_indent, budget)?;
    if layout.width == 0 {
        return Ok(());
    }
    let style = table::style(options.table_style, layout.merged);
    let html = style != TableStyle::Markdown;
    let styled = style == TableStyle::StyledHtml;
    let indent = if styled {
        " ".repeat(options.html_table_indent)
    } else {
        String::new()
    };
    if html {
        out.push_str(if styled { "<table>\n" } else { "<table>" });
    }

    let mut header = true;
    for row in source.display_rows() {
        for _ in 0..layout.copies(row.repeat_count()) {
            let tag = if header { "th" } else { "td" };
            if html {
                out.push_str(&indent);
                out.push_str(if styled { "<tr>\n" } else { "<tr>" });
            } else {
                out.push('|');
            }
            let mut width = 0;
            for cell in row.cells() {
                // HTML automatically advances past positions occupied by a
                // preceding colspan or rowspan, including on subsequent rows.
                if layout.merged && cell.is_covered() {
                    continue;
                }
                let text = cell.text().map_err(odt_error)?;
                for _ in 0..layout.copies(cell.repeat_count()) {
                    if html {
                        out.push_str(&indent);
                        out.push_str(&indent);
                        table::html_cell_start(out, tag, cell.colspan(), cell.rowspan())
                            .expect("writing to a string");
                        table::html_text(out, &text).expect("writing to a string");
                        write!(out, "</{tag}>").expect("writing to a string");
                        if styled {
                            out.push('\n');
                        }
                    } else {
                        out.push(' ');
                        inline_text(out, &text);
                        out.push_str(" |");
                        width += 1;
                    }
                }
            }
            if html {
                out.push_str(&indent);
                out.push_str(if styled { "</tr>\n" } else { "</tr>" });
            } else if header {
                // GFM discards body cells beyond the header's logical width.
                for _ in width..layout.width {
                    out.push_str("  |");
                }
                out.push_str("\n|");
                for _ in 0..layout.width {
                    out.push_str("----------|");
                }
                out.push('\n');
            } else {
                out.push('\n');
            }
            header = false;
        }
    }
    if html {
        out.push_str("</table>");
    }
    Ok(())
}

fn inline_text(out: &mut String, mut text: &str) {
    // GFM trims both ends of the cell. A character reference at each
    // significant edge protects the entire adjacent run of whitespace.
    let space = |c: char| c.is_whitespace() && !matches!(c, '\r' | '\n');
    if let Some(first) = text.chars().next().filter(|c| space(*c)) {
        write!(out, "&#{};", u32::from(first)).expect("writing to a string");
        text = &text[first.len_utf8()..];
    }
    let last = text.chars().next_back().filter(|c| space(*c));
    if let Some(c) = last {
        text = &text[..text.len() - c.len_utf8()];
    }
    table::inline_text(out, text, "<br>").expect("writing to a string");
    if let Some(c) = last {
        write!(out, "&#{};", u32::from(c)).expect("writing to a string");
    }
}
