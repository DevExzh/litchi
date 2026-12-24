//! Cell addresses and formula tokens in ODS structural edits.

use super::{Change, Grid, MAX_COLUMNS, MAX_ROWS, Result, invalid, sf};
use crate::advanced::invalid_error;

/// A relative component of a named reference or a translated rule describes
/// a distance from its origin, not an absolute position in the sheet.
#[derive(Clone, Copy, Default)]
pub(super) struct Origin {
    pub local: bool,
    pub fixed_offsets: bool,
}

impl Grid<'_> {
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
            let parse = |part: &str| {
                sf::address_cell(part).ok_or_else(|| invalid_error("unsupported ODS range address"))
            };
            let (owner, mut a) = parse(&parts[0])?;
            let (other, mut b) = match parts.get(1) {
                Some(part) => parse(part)?,
                None => (None, a),
            };
            if parts.len() > 2 || other.is_some() && other != owner {
                return invalid("unsupported ODS cross-sheet range endpoints");
            }
            if !owner
                .as_deref()
                .map_or(origin.local, |n| n.eq_ignore_ascii_case(self.sheet))
            {
                out.push_str(&addr);
                continue;
            }
            if matches!(change, Change::Drop) {
                return invalid("an ODS range or formula still references the removed sheet");
            }
            if let Some(rows) = change.rows() {
                let (x, y) = if rows {
                    (&mut a.0, &mut b.0)
                } else {
                    (&mut a.1, &mut b.1)
                };
                let relative = |part: &str| {
                    let cell = part.rsplit('.').next().unwrap_or_default();
                    origin.fixed_offsets
                        && if rows {
                            !cell.trim_start_matches('$').contains('$')
                        } else {
                            !cell.starts_with('$')
                        }
                };
                let keep_a = relative(&parts[0]);
                let keep_b = relative(parts.last().unwrap_or(&parts[0]));
                if keep_a && keep_b {
                    out.push_str(&addr);
                    continue;
                }
                let original = (*x, *y);
                let (lo, hi) = if x <= y { (x, y) } else { (y, x) };
                let Some(pair) = change.range(*lo, *hi) else {
                    // A base cell is an origin for relative addresses. On deletion
                    // the next line occupies its coordinate.
                    if base {
                        out.push_str(&addr);
                        continue;
                    }
                    return invalid(format!(
                        "ODS edit would delete the referenced range '{addr}'"
                    ));
                };
                if pair.1 >= if rows { MAX_ROWS } else { MAX_COLUMNS } {
                    return invalid("ODS range would exceed the grid");
                }
                if pair == (*lo, *hi) {
                    out.push_str(&addr);
                    continue;
                }
                (*lo, *hi) = pair;
                if keep_a {
                    if rows {
                        a.0 = original.0;
                    } else {
                        a.1 = original.0;
                    }
                }
                if keep_b {
                    if rows {
                        b.0 = original.1;
                    } else {
                        b.1 = original.1;
                    }
                }
            }
            for (i, part) in parts.iter().enumerate() {
                if i != 0 {
                    out.push(':');
                }
                let cell = if let Some((sheet, cell)) = part.rsplit_once('.') {
                    if let Change::Rename(name) = change
                        && !sheet.is_empty()
                    {
                        if sheet.starts_with('$') {
                            out.push('$');
                        }
                        out.push_str(&sf::quoted_sheet(name));
                    } else {
                        out.push_str(sheet);
                    }
                    out.push('.');
                    cell
                } else {
                    part
                };
                if change.rows().is_none() {
                    out.push_str(cell);
                    continue;
                }
                let (row, col) = if i == 0 { a } else { b };
                if cell.starts_with('$') {
                    out.push('$');
                }
                out.push_str(&sf::column_letters(col));
                if cell.trim_start_matches('$').contains('$') {
                    out.push('$');
                }
                out.push_str(&(row + 1).to_string());
            }
        }
        Ok(out)
    }

    pub(super) fn formula(
        &self,
        value: &str,
        change: Change<'_>,
        origin: Origin,
    ) -> Result<String> {
        if change.rows().is_none() && !matches!(change, Change::Rename(_) | Change::Drop) {
            return Ok(value.to_owned());
        }
        let mut out = String::new();
        let mut rest = value;
        while !rest.is_empty() {
            let idx = rest.find(['"', '[']).unwrap_or(rest.len());
            // Direct CLI assignments can also contain unbracketed A1 references.
            // Parse only outside OpenFormula references and string literals.
            let plain = &rest[..idx];
            if plain.bytes().any(|b| b.is_ascii_digit()) {
                let chars: Vec<_> = plain.chars().collect();
                let mut i = 0;
                while i < chars.len() {
                    let c = chars[i];
                    if (c.is_ascii_alphabetic() || matches!(c, '$' | '\''))
                        && (i == 0
                            || !(chars[i - 1].is_alphanumeric()
                                || matches!(chars[i - 1], '.' | '_' | '$')))
                        && let Some((len, token)) = sf::reference_at(&chars[i..])
                        && chars[i + len..].iter().find(|c| !c.is_whitespace()) != Some(&'(')
                    {
                        let old = &token[1..token.len() - 1];
                        let new = self.addresses(old, change, origin, false)?;
                        if new == old {
                            out.extend(&chars[i..i + len]);
                        } else {
                            out.push_str(&sf::odff_reference(&new));
                        }
                        i += len;
                    } else {
                        out.push(c);
                        i += 1;
                    }
                }
            } else {
                out.push_str(plain);
            }
            if idx == rest.len() {
                break;
            }
            out.push(char::from(rest.as_bytes()[idx]));
            let quoted = rest.as_bytes()[idx] == b'"';
            rest = &rest[idx + 1..];
            let end = if quoted { '"' } else { ']' };
            let Some((text, tail)) = rest.split_once(end) else {
                return invalid("unsupported ODS formula reference");
            };
            if quoted {
                out.push_str(text);
            } else {
                out.push_str(&self.addresses(text, change, origin, false)?);
            }
            out.push(end);
            rest = tail;
        }
        Ok(out)
    }
}
