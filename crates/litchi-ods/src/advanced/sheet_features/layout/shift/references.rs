//! Cell addresses and formula tokens in ODS structural edits.

use super::{Change, Grid, MAX_COLUMNS, MAX_ROWS, Result, invalid, sf};
use crate::advanced::{TABLE, children, resolved_attribute};

/// A relative component of a named reference or a translated rule describes
/// a distance from its origin, not an absolute position in the sheet.
#[derive(Clone, Copy, Default)]
pub(super) struct Origin {
    pub local: bool,
    pub fixed_offsets: bool,
    /// The result tracker follows ranges across unedited sheet endpoints.
    pub planes: bool,
    /// Replacement for a lost input in a tracked cell formula. Address
    /// attributes and rule origins must still name valid cells.
    pub deleted: Option<&'static str>,
    /// The definition in content.xml, for a refusal about its last input.
    pub owner: Option<usize>,
}

/// One end of a reference as it is spelled: `$'It''s'`, `.` or `!`, `$A$1`.
#[derive(Clone, Copy)]
struct End<'a> {
    sheet: &'a str,
    separator: &'a str,
    cell: &'a str,
}

/// The row and column of an end. A whole line, as in `A:C`, has only one.
#[derive(Clone, Copy)]
struct Cell {
    /// The row first, then the column.
    at: [Option<u32>; 2],
    fixed: [bool; 2],
}

impl Cell {
    fn read(text: &str) -> Option<Self> {
        let rest = text.trim_start_matches('$');
        let n = rest.bytes().take_while(u8::is_ascii_alphabetic).count();
        let (letters, tail) = rest.split_at(n);
        let digits = tail.strip_prefix('$').unwrap_or(tail);
        let lead = text.len() - rest.len();
        let fixed = [
            if n == 0 {
                lead == 1
            } else {
                digits.len() < tail.len()
            },
            n > 0 && lead == 1,
        ];
        if lead > 1 || n > 3 {
            return None;
        }
        let row = if digits.is_empty() && digits.len() == tail.len() {
            None
        } else if digits.bytes().all(|b| b.is_ascii_digit()) {
            let row = digits.parse::<u32>().ok()?;
            Some(row.checked_sub(1).filter(|&row| row < MAX_ROWS)?)
        } else {
            return None;
        };
        let column = if n == 0 {
            None
        } else {
            Some(sf::column_of(letters)?)
        };
        (row.is_some() || column.is_some()).then_some(Self {
            at: [row, column],
            fixed,
        })
    }

    fn shape(self) -> [bool; 2] {
        self.at.map(|n| n.is_some())
    }

    fn write(self, out: &mut String) {
        for (axis, fixed) in [(1, self.fixed[1]), (0, self.fixed[0])] {
            let Some(n) = self.at[axis] else { continue };
            if fixed {
                out.push('$');
            }
            if axis == 1 {
                out.push_str(&sf::column_letters(n));
            } else {
                out.push_str(&(n + 1).to_string());
            }
        }
    }
}

/// Whether the referenced cells can vary with a name's caller or a repeated formula.
pub(super) fn relative(token: &str) -> bool {
    let raw = token.trim_start_matches('[').trim_end_matches(']');
    sf::split_unquoted(raw, ':').iter().any(|part| {
        let cell = part.rsplit_once('.').map_or(part.as_str(), |(_, c)| c);
        Cell::read(cell).is_some_and(|c| c.fixed != [true, true])
    })
}

/// The cells of a reference, or nothing when its ends do not fit together.
fn cells(ends: &[End<'_>]) -> Option<(Cell, Cell)> {
    let (first, last) = match ends {
        [one] => (one, one),
        [first, last] => (first, last),
        _ => return None,
    };
    let (a, b) = (Cell::read(first.cell)?, Cell::read(last.cell)?);
    (a.shape() == b.shape() && (ends.len() == 2 || a.shape() == [true; 2])).then_some((a, b))
}

/// Borrow ordinary local references for both the rewrite and its dependency
/// scan. Leave sheet names, lists and other separators to the address parser.
fn local_ends(raw: &str) -> Option<([End<'_>; 2], usize)> {
    let cell = raw.strip_prefix('.')?;
    let (a, b, n) = match cell.split_once(":.") {
        Some((a, b)) => (a, b, 2),
        None => (cell, cell, 1),
    };
    let end = |cell| End {
        sheet: "",
        separator: ".",
        cell,
    };
    let ends = [end(a), end(b)];
    ends[..n]
        .iter()
        .all(|e| {
            e.cell
                .bytes()
                .all(|b| b.is_ascii_alphanumeric() || b == b'$')
        })
        .then_some((ends, n))
}

pub(super) fn local_rect(raw: &str) -> Option<sf::Rect> {
    let (ends, n) = local_ends(raw)?;
    let (a, b) = cells(&ends[..n])?;
    let [r, c] = a.at;
    let [y, x] = b.at;
    Some((r?.min(y?), c?.min(x?), r?.max(y?), c?.max(x?)))
}

/// The length of a cell at the start of a formula fragment. A function name
/// and a longer identifier are none.
fn cell_length(text: &str) -> Option<usize> {
    let n = text
        .bytes()
        .take_while(|b| b.is_ascii_alphanumeric() || *b == b'$')
        .count();
    let tail = &text[n..];
    if tail.starts_with(word) || tail.trim_start().starts_with('(') {
        return None;
    }
    Cell::read(&text[..n]).map(|_| n)
}

fn word(c: char) -> bool {
    c.is_alphanumeric() || matches!(c, '_' | '.')
}

fn word_length(text: &str) -> usize {
    text.find(|c| !word(c)).unwrap_or(text.len())
}

/// The length of a sheet name at the start, with its quotes.
fn name_length(text: &str) -> usize {
    let Some(mut rest) = text.strip_prefix('\'') else {
        return text
            .find(|c: char| c == '.' || !word(c))
            .unwrap_or(text.len());
    };
    while let Some(end) = rest.find('\'') {
        rest = &rest[end + 1..];
        let Some(tail) = rest.strip_prefix('\'') else {
            return text.len() - rest.len();
        };
        rest = tail;
    }
    0
}

/// Interpret missing coordinates in a whole row or column as the full grid.
pub(super) fn whole_axis(raw: &str) -> Option<(Option<String>, sf::Rect)> {
    let parts = sf::split_unquoted(raw, ':');
    let [first, last] = parts.as_slice() else {
        return None;
    };
    let read = |s: &str| Cell::read(s.rsplit_once('.').map_or(s, |(_, c)| c));
    let (a, b) = (read(first)?, read(last)?);
    if a.shape() != b.shape() || a.shape() == [true, true] {
        return None;
    }
    let sheet = first.rsplit_once('.').and_then(|(s, _)| owner(s));
    let [r, c] = [0, 1].map(|i| a.at[i].min(b.at[i]).unwrap_or(0));
    let [y, x] = [0, 1].map(|i| {
        a.at[i]
            .max(b.at[i])
            .unwrap_or([MAX_ROWS, MAX_COLUMNS][i] - 1)
    });
    Some((sheet, (r, c, y, x)))
}

/// The sheet that a prefix like `$'It''s'` stands for.
pub(super) fn owner(prefix: &str) -> Option<String> {
    let name = prefix.trim_start_matches('$');
    let quoted = name
        .strip_prefix('\'')
        .and_then(|name| name.strip_suffix('\''));
    (!name.is_empty()).then(|| quoted.map_or_else(|| name.to_owned(), |n| n.replace("''", "'")))
}

impl Grid<'_> {
    pub(super) fn is_sheet(&self, name: &str) -> bool {
        name.eq_ignore_ascii_case(self.sheet) || name.to_lowercase() == self.sheet.to_lowercase()
    }

    pub(super) fn addresses(
        &self,
        value: &str,
        change: Change<'_>,
        origin: Origin,
        base: bool,
    ) -> Result<String> {
        let mut out = String::new();
        for addr in sf::split_unquoted(value, ' ') {
            if addr.is_empty() {
                continue;
            }
            if !out.is_empty() {
                out.push(' ');
            }
            let parts = sf::split_unquoted(&addr, ':');
            let ends: Vec<_> = parts
                .iter()
                .map(|part| {
                    let part = part.trim();
                    let dot = part.rfind('.').map_or(0, |dot| dot + 1);
                    End {
                        sheet: &part[..dot.saturating_sub(1)],
                        separator: &part[dot.saturating_sub(1)..dot],
                        cell: &part[dot..],
                    }
                })
                .collect();
            match self.reference(&ends, change, origin, base)? {
                Some(new) => out.push_str(&new),
                None => out.push_str(&addr),
            }
        }
        Ok(out)
    }

    /// The new spelling of a reference, or nothing when it stays as it is.
    fn reference(
        &self,
        ends: &[End<'_>],
        change: Change<'_>,
        origin: Origin,
        base: bool,
    ) -> Result<Option<String>> {
        let text = || {
            let text: Vec<_> = ends
                .iter()
                .map(|e| [e.sheet, e.separator, e.cell].concat())
                .collect();
            text.join(":")
        };
        let Some((mut a, mut b)) = cells(ends) else {
            // A lost or foreign reference stops a sheet edit only if it
            // names the sheet.
            let name = self.sheet.replace('\'', "''").to_lowercase();
            if change.rows().is_none() && !text().to_lowercase().contains(&name) {
                return Ok(None);
            }
            return invalid(format!("unsupported ODS range address '{}'", text()));
        };
        let first = owner(ends[0].sheet);
        let local = first.as_deref().map_or(origin.local, |n| self.is_sheet(n));
        let last = ends.get(1).and_then(|end| owner(end.sheet));
        let last_local = last.as_deref().map_or(local, |n| self.is_sheet(n));
        if change.rows().is_some()
            && last.is_some_and(|last| {
                first.is_none_or(|first| first.to_lowercase() != last.to_lowercase())
            })
        {
            if origin.planes && !local && !last_local && !ends[0].sheet.is_empty() {
                return Ok(None);
            }
            return invalid(format!(
                "unsupported ODS cross-sheet range endpoints '{}'",
                text()
            ));
        }
        if !local && !last_local {
            return Ok(None);
        }
        if matches!(change, Change::Drop) {
            return invalid(format!(
                "the ODS reference '{}' still names the removed sheet",
                text()
            ));
        }
        if let Some(rows) = change.rows() {
            let axis = usize::from(!rows);
            let limit = if rows { MAX_ROWS } else { MAX_COLUMNS };
            let (Some(x), Some(y)) = (a.at[axis], b.at[axis]) else {
                return Ok(None);
            };
            let [keep_a, keep_b] = [a, b].map(|c| origin.fixed_offsets && !c.fixed[axis]);
            let (lo, hi) = (x.min(y), x.max(y));
            // A range over every line keeps covering every line.
            if keep_a && keep_b || (lo, hi) == (0, limit - 1) {
                return Ok(None);
            }
            let Some(pair) = change.range(lo, hi) else {
                // A base cell is an origin for relative addresses. On deletion
                // the next line occupies its coordinate.
                if base {
                    return Ok(None);
                }
                if let Some(error) = origin.deleted {
                    return Ok(Some(error.to_owned()));
                }
                if let Some(i) = origin.owner {
                    let s = &self.spans[i];
                    let owner = sf::attribute(self.xml, s, b"table:name")?
                        .or(sf::attribute(self.xml, s, b"calcext:base-cell-address")?)
                        .or(sf::attribute(self.xml, s, b"style:base-cell-address")?)
                        .unwrap_or_default();
                    return invalid(format!(
                        "ODS {} '{owner}' still references '{}'. Retarget it before deleting the line",
                        s.local,
                        text()
                    ));
                }
                return invalid(format!(
                    "ODS edit would delete the referenced range '{}'",
                    text()
                ));
            };
            if pair.1 >= limit {
                return invalid("ODS range would exceed the grid");
            }
            if pair == (lo, hi) {
                return Ok(None);
            }
            let (new_a, new_b) = if x <= y { pair } else { (pair.1, pair.0) };
            if !keep_a {
                a.at[axis] = Some(new_a);
            }
            if !keep_b {
                b.at[axis] = Some(new_b);
            }
        }
        let mut out = String::new();
        for (i, (end, cell)) in ends.iter().zip([a, b]).enumerate() {
            if i != 0 {
                out.push(':');
            }
            match change {
                Change::Rename(name) if !end.sheet.is_empty() && [local, last_local][i] => {
                    if end.sheet.starts_with('$') {
                        out.push('$');
                    }
                    // Outside brackets `A1` or `2024` could be read as a cell.
                    if name.starts_with(|c: char| c.is_ascii_digit())
                        || Cell::read(name).is_some_and(|c| c.at[0].is_some())
                    {
                        out.push_str(&format!("'{}'", name.replace('\'', "''")));
                    } else {
                        out.push_str(&sf::quoted_sheet(name));
                    }
                },
                _ => out.push_str(end.sheet),
            }
            out.push_str(end.separator);
            if change.rows().is_some() {
                cell.write(&mut out);
            } else {
                out.push_str(end.cell);
            }
        }
        Ok(Some(out))
    }

    /// One end of a reference outside brackets, and its length.
    fn end<'a>(&self, text: &'a str) -> Result<Option<(End<'a>, usize)>> {
        let lead = usize::from(text.starts_with('$'));
        let n = lead + name_length(&text[lead..]);
        let sheet = &text[..n];
        if n > lead && text[n..].starts_with(['.', '!']) {
            let from = n + 1;
            // `A1!B2` is an intersection unless a sheet has the name A1, and
            // `2024.2` is a number.
            if let Some(length) = cell_length(&text[from..])
                && text[..from + length].parse::<f64>().is_err()
                && (text[n..].starts_with('.')
                    || Cell::read(sheet).is_none()
                    || self.has_sheet(&sheet[lead..])?)
            {
                let end = End {
                    sheet,
                    separator: &text[n..from],
                    cell: &text[from..from + length],
                };
                return Ok(Some((end, from + length)));
            }
        }
        Ok(cell_length(text).map(|n| {
            let end = End {
                sheet: "",
                separator: "",
                cell: &text[..n],
            };
            (end, n)
        }))
    }

    fn has_sheet(&self, name: &str) -> Result<bool> {
        let Some(parent) = self.spans[self.table].parent else {
            return Ok(false);
        };
        for i in children(self.spans, parent, TABLE, "table") {
            if resolved_attribute(self.xml, self.spans, i, TABLE, "name")?
                .is_some_and(|other| other.to_lowercase() == name.to_lowercase())
            {
                return Ok(true);
            }
        }
        Ok(false)
    }

    /// Whether unreadable text starts with the name of the edited sheet.
    fn names_sheet(&self, text: &str, length: usize) -> bool {
        let body = text.strip_prefix('$').unwrap_or(text);
        let tail = if body.starts_with('\'') {
            let (name, tail) = body.split_at(name_length(body));
            owner(name)
                .is_some_and(|name| self.is_sheet(&name))
                .then_some(tail)
        } else if text[length..].trim_start().starts_with('(')
            || text[..length].parse::<f64>().is_ok()
        {
            None
        } else {
            body.get(..self.sheet.len())
                .filter(|name| self.is_sheet(name))
                .map(|_| &body[self.sheet.len()..])
        };
        tail.is_some_and(|tail| tail.trim_start().starts_with(['.', '!']))
    }

    pub(super) fn formula(
        &self,
        value: &str,
        change: Change<'_>,
        origin: Origin,
    ) -> Result<String> {
        if matches!(change, Change::Copy(_) | Change::Reorder) {
            return Ok(value.to_owned());
        }
        // The grammar prefix, `of:=` or, in a condition, `of:`.
        let mut at = value
            .find(':')
            .filter(|&n| {
                value[n..].starts_with(":=") || matches!(&value[..n], "of" | "oooc" | "msoxl")
            })
            .map_or(0, |n| n + 1);
        let mut out = value[..at].to_owned();
        // The second operand of `Sheet1.A1 : B2` belongs to the first one's sheet.
        let mut left: Option<bool> = None;
        let mut colon = false;
        while let Some(c) = value[at..].chars().next() {
            let text = &value[at..];
            let mut length = c.len_utf8();
            let mut new = None;
            let chained = |sheet: &str, n: usize| Origin {
                // A colon outside the token may still join it to a surviving endpoint.
                deleted: origin
                    .deleted
                    .filter(|_| !colon && !text[n..].trim_start().starts_with(':')),
                local: left
                    .filter(|_| colon && sheet.is_empty())
                    .unwrap_or(origin.local),
                ..origin
            };
            match c {
                '"' | '[' => {
                    let Some(n) = text[1..].find(if c == '"' { '"' } else { ']' }) else {
                        return invalid("unsupported ODS formula reference");
                    };
                    length = n + 2;
                    if c == '[' {
                        let inner = &text[1..=n];
                        let sheet = inner.rfind('.').map_or("", |dot| &inner[..dot]);
                        let mut origin = chained(sheet, length);
                        // Excel writes [.#REF!] and drops formulas with [#REF!].
                        // Keep errors already present through subsequent edits.
                        origin.deleted = origin.deleted.map(|_| ".#REF!");
                        new = if matches!(inner, ".#REF!" | "#REF!") {
                            None
                        } else if origin.planes
                            && let Some((ends, n)) = local_ends(inner)
                        {
                            self.reference(&ends[..n], change, origin, false)?
                                .map(|address| format!("[{address}]"))
                        } else {
                            Some(format!(
                                "[{}]",
                                self.addresses(inner, change, origin, false)?
                            ))
                        };
                        left = Some(owner(sheet).map_or(origin.local, |n| self.is_sheet(&n)));
                    } else {
                        left = None;
                    }
                    colon = false;
                },
                ':' => colon = true,
                // The sheet of another document: 'file:///a.ods'#$Sheet1.A1
                '#' => {
                    length += usize::from(text[1..].starts_with('$'));
                    length += name_length(&text[length..]);
                    length += word_length(&text[length..]);
                    left = Some(false);
                },
                _ if c.is_whitespace() => {},
                _ if word(c) || matches!(c, '$' | '\'') => {
                    let mut ends = Vec::new();
                    if let Some((first, n)) = self.end(text)? {
                        ends.push(first);
                        length = n;
                        if let Some(tail) = text[n..].strip_prefix(':')
                            && let Some((last, m)) = self.end(tail)?
                            && (last.sheet.is_empty() || !first.sheet.is_empty())
                            && cells(&[first, last]).is_some()
                        {
                            ends.push(last);
                            length += m + 1;
                        }
                    }
                    let known = cells(&ends).is_some();
                    if !known {
                        length = if c == '$' { 1 } else { 0 };
                        length += if text[length..].starts_with('\'') {
                            name_length(&text[length..]).max(1)
                        } else {
                            word_length(&text[length..])
                        };
                    }
                    if ends.first().is_none_or(|end| end.sheet.is_empty())
                        && self.names_sheet(text, length)
                    {
                        let start: String = text.chars().take(80).collect();
                        return invalid(format!(
                            "cannot read the reference to the edited sheet at '{start}' in an ODS formula"
                        ));
                    }
                    if known {
                        let origin = chained(ends[0].sheet, length);
                        new = self.reference(&ends, change, origin, false)?;
                        left =
                            Some(owner(ends[0].sheet).map_or(origin.local, |n| self.is_sheet(&n)));
                    } else if c != '.' {
                        left = None;
                    }
                    colon = false;
                },
                _ => (left, colon) = (None, false),
            }
            match new {
                Some(new) => out.push_str(&new),
                None => out.push_str(&text[..length]),
            }
            at += length;
        }
        Ok(out)
    }
}
