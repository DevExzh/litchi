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
    const BREAKS: [char; 4] = ['\r', '\n', '\x0b', '\u{2028}'];
    let escaped = escape::text(text);
    let mut parts = escaped.split_inclusive(BREAKS).peekable();
    while let Some(part) = parts.next() {
        if let Some(line) = part.strip_suffix(BREAKS) {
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
    for (at, c) in text.match_indices(['&', '<', '>', '\r', '\n', '\x0b', '\u{2028}']) {
        if c == "\n" && text[..at].ends_with('\r') {
            from = at + 1;
            continue;
        }
        out.write_str(&text[from..at])?;
        out.write_str(match c {
            "&" => "&amp;",
            "<" => "&lt;",
            ">" => "&gt;",
            _ => "<br>",
        })?;
        from = at + c.len();
    }
    out.write_str(&text[from..])
}
