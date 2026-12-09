//! Table syntax shared by document and workbook Markdown.
use std::fmt::{self, Write};

use litchi_markdown::{TableStyle, escape};

pub(super) fn style(requested: TableStyle, merged: bool) -> TableStyle {
    if requested == TableStyle::Markdown && merged {
        TableStyle::MinimalHtml
    } else {
        requested
    }
}

pub(super) fn inline_text(out: &mut impl Write, text: &str, line_break: &str) -> fmt::Result {
    let escaped = escape::text(text);
    let mut parts = escaped.split_inclusive(['\r', '\n']).peekable();
    while let Some(part) = parts.next() {
        if let Some(line) = part.strip_suffix(['\r', '\n']) {
            out.write_str(line)?;
            out.write_str(line_break)?;
            if part.ends_with('\r') && parts.peek() == Some(&"\n") {
                parts.next();
            }
        } else {
            out.write_str(part)?;
        }
    }
    Ok(())
}

pub(super) fn html_cell_start(
    out: &mut impl Write,
    tag: &str,
    cols: usize,
    rows: usize,
) -> fmt::Result {
    write!(out, "<{tag}")?;
    if cols > 1 {
        write!(out, " colspan=\"{cols}\"")?
    }
    if rows > 1 {
        write!(out, " rowspan=\"{rows}\"")?
    }
    out.write_char('>')
}

pub(super) fn html_text(out: &mut impl Write, text: &str) -> fmt::Result {
    let mut from = 0;
    for (at, c) in text.match_indices(['&', '<', '>', '\n']) {
        let literal = &text[from..at];
        out.write_str(if c == "\n" {
            literal.strip_suffix('\r').unwrap_or(literal)
        } else {
            literal
        })?;
        out.write_str(match c {
            "&" => "&amp;",
            "<" => "&lt;",
            ">" => "&gt;",
            _ => "<br>",
        })?;
        from = at + 1;
    }
    out.write_str(&text[from..])
}
