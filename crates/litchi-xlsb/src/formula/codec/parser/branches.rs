//! Match conditional jumps to the GoTos and call they enclose.
//! Nested calls consume their own GoTos before the containing branch resumes.

use super::{Error, Result, Token};
use std::ops::Range;

struct Branch<'a> {
    function: u16,
    header: &'a Range<usize>,
    choices: usize,
    call_end: Option<usize>,
    legacy: Option<bool>,
}

/// Return whether any call uses the older offset convention.
pub(super) fn validate(data: &[u8], tokens: &[(Token, Range<usize>)]) -> Result<bool> {
    let word = |at| usize::from(u16::from_le_bytes([data[at], data[at + 1]]));
    let mut stack = Vec::<Branch<'_>>::new();
    let mut legacy = false;
    for (i, (token, span)) in tokens.iter().enumerate() {
        let Token::Attribute(attribute) = token else {
            continue;
        };
        let function = match *attribute {
            0x02 => 1,
            0x04 if span.len() > 6 => 100,
            0x80 => 480,
            0x08 => {
                let Some(branch) = stack.last_mut() else {
                    continue;
                };
                let end = span.end + word(span.start + 2) + 1;
                if *branch.call_end.get_or_insert(end) != end {
                    return Err(Error::InvalidFormula(
                        "branch GoTos disagree on the call end",
                    ));
                }
                let header = branch.header;
                branch.choices += 1;
                match branch.function {
                    100 => {
                        let table = header.start + 4;
                        let entry = table + 2 * branch.choices;
                        if entry >= header.end {
                            return Err(Error::InvalidFormula("extra CHOOSE branch"));
                        }
                        // Excel counts from the start of the offset table. Older
                        // files counted subsequent entries from its end.
                        let offset = word(entry);
                        let old = offset == span.end - header.end;
                        if (!old && offset != span.end - table)
                            || *branch.legacy.get_or_insert(old) != old
                        {
                            return Err(Error::InvalidFormula("inconsistent CHOOSE jump table"));
                        }
                        legacy |= old;
                        if entry + 2 < header.end {
                            continue;
                        }
                    },
                    480 => {
                        let offset = word(header.start + 2);
                        // Excel targets the GoTo. Older files jumped past it.
                        if offset == span.end - header.end {
                            legacy = true;
                        } else if offset != span.start - header.end {
                            return Err(Error::InvalidFormula("invalid IFERROR jump"));
                        }
                    },
                    _ if branch.choices == 1 => {
                        if word(header.start + 2) != span.end - header.end {
                            return Err(Error::InvalidFormula("invalid IF jump"));
                        }
                        if end != span.end + 4 {
                            continue;
                        }
                    },
                    _ => {},
                }
                if !matches!(
                    tokens.get(i + 1),
                    Some((Token::Function { index, arg_count, is_command: false }, call))
                        if *index == branch.function
                            && usize::from(*arg_count) == branch.choices + 1
                            && call.end == end
                ) {
                    return Err(Error::InvalidFormula("branch does not end at its function"));
                }
                stack.pop();
                continue;
            },
            _ => continue,
        };
        stack.push(Branch {
            function,
            header: span,
            choices: 0,
            call_end: None,
            legacy: None,
        });
    }
    if !stack.is_empty() {
        return Err(Error::InvalidFormula("unterminated conditional function"));
    }
    Ok(legacy)
}
