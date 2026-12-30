//! Local tab controls in a paragraph segment.

use super::{Source, Splice, Token, control_name};
use crate::{TabAlignment, TabLeader, TabStop};
use std::ops::Range;

/// The control words of one tab stop: alignment, leader, position.
fn tab_controls(stop: &TabStop) -> String {
    let mut out = String::new();
    match stop.alignment {
        TabAlignment::Center => out.push_str("\\tqc"),
        TabAlignment::Right => out.push_str("\\tqr"),
        TabAlignment::Decimal => out.push_str("\\tqdec"),
        TabAlignment::Left | TabAlignment::Bar => {},
    }
    match stop.leader {
        TabLeader::Dot => out.push_str("\\tldot"),
        TabLeader::MiddleDot => out.push_str("\\tlmdot"),
        TabLeader::Hyphen => out.push_str("\\tlhyph"),
        TabLeader::Underscore => out.push_str("\\tlul"),
        TabLeader::ThickLine => out.push_str("\\tlth"),
        TabLeader::Equal => out.push_str("\\tleq"),
        TabLeader::None => {},
    }
    if stop.alignment == TabAlignment::Bar {
        out.push_str(&format!("\\tb{}", stop.position));
    } else {
        out.push_str(&format!("\\tx{}", stop.position));
    }
    out
}

/// Whether a control word name is one of a tab stop's controls.
pub(super) fn is_tab_control(name: &[u8]) -> bool {
    matches!(
        name,
        b"tx"
            | b"tb"
            | b"tqr"
            | b"tqc"
            | b"tqdec"
            | b"tldot"
            | b"tlmdot"
            | b"tlhyph"
            | b"tlul"
            | b"tlth"
            | b"tleq"
    )
}

/// The splices of a paragraph's tab-stop edit: every tab control at the
/// root level of the paragraph's segment is removed, and the new controls
/// take the place of the first one (or follow the segment's last
/// `\pard`, or open the segment).
pub(super) fn tab_splices(
    source: &Source<'_>,
    range: &Range<usize>,
    stops: &[TabStop],
    out: &mut Vec<Splice>,
) {
    let bytes = source.bytes();
    let mut depth = 0usize;
    let mut first: Option<usize> = None;
    let mut last_pard: Option<usize> = None;
    let mut removed = Vec::new();
    for (token, span) in source.tokens.iter().zip(&source.spans) {
        if span.start < range.start {
            continue;
        }
        if span.start >= range.end {
            break;
        }
        match token {
            Token::OpenBrace => depth += 1,
            Token::CloseBrace => depth = depth.saturating_sub(1),
            Token::Control(_) if depth == 0 => {
                let raw = bytes.get(span.clone()).unwrap_or_default();
                let name = control_name(raw);
                if is_tab_control(name) {
                    first.get_or_insert(span.start);
                    // A control's delimiting space belongs to it.
                    let end = if bytes.get(span.end) == Some(&b' ') && !raw.ends_with(b" ") {
                        span.end + 1
                    } else {
                        span.end
                    };
                    removed.push((span.start..end, end > span.end || raw.ends_with(b" ")));
                } else if name == b"pard" {
                    last_pard = Some(span.end);
                }
            },
            _ => {},
        }
    }
    let mut controls: String = stops.iter().map(tab_controls).collect();
    let anchor = first.or(last_pard).unwrap_or(range.start);
    if first.is_some() {
        // The controls take the first removed control's place; the removed
        // run's delimiter space, if any, follows them.
        if removed.iter().any(|(_, space)| *space) && !controls.is_empty() {
            controls.push(' ');
        }
        for (index, (removal, _)) in removed.into_iter().enumerate() {
            out.push(Splice {
                range: removal,
                bytes: if index == 0 {
                    std::mem::take(&mut controls)
                } else {
                    String::new()
                },
            });
        }
    } else if !controls.is_empty() {
        // A control inserted before text needs a delimiter.
        let next = bytes.get(anchor).copied();
        let delimiter = match next {
            Some(byte) if byte.is_ascii_alphanumeric() || byte == b' ' => " ",
            _ => "",
        };
        out.push(Splice {
            range: anchor..anchor,
            bytes: format!("{controls}{delimiter}"),
        });
    }
}
