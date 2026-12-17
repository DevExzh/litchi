//! Admit only a field code that round-trips exactly through its operands.

use super::{Error, Group, Source, Splice};
use crate::field::{Field, HyperlinkField};

#[derive(Clone, Copy, Debug, PartialEq, Eq)]
pub(in crate::edit) enum Operand {
    Url,
    Anchor,
    Frame,
    Tip,
}

impl Operand {
    fn switch(self) -> &'static str {
        match self {
            Self::Url => "",
            Self::Anchor => r"\\l",
            Self::Frame => r"\\t",
            Self::Tip => r"\\o",
        }
    }

    fn value<'a>(self, link: &'a HyperlinkField<'_>) -> Option<&'a str> {
        match self {
            Self::Url => link.external_target(),
            Self::Anchor => link.bookmark(),
            Self::Frame => link.target_frame(),
            Self::Tip => link.screen_tip(),
        }
    }
}

const OPERANDS: [Operand; 4] = [Operand::Url, Operand::Anchor, Operand::Frame, Operand::Tip];

pub(super) fn verify(before: &Field<'_>, after: &Field<'_>, edits: &[(Operand, String)]) -> bool {
    let (Some(left), Some(right)) = (before.hyperlink(), after.hyperlink()) else {
        return false;
    };
    left.owner() == right.owner()
        && left.coordinates() == right.coordinates()
        && left.opens_in_new_window() == right.opens_in_new_window()
        && left.unknown_switches() == right.unknown_switches()
        && OPERANDS.into_iter().all(|operand| {
            // Only an explicitly empty replacement clears a switch.
            let expected = match edits.iter().find(|(key, _)| *key == operand) {
                Some((_, value)) => (!value.is_empty()).then_some(value.as_str()),
                None => operand.value(&left),
            };
            expected == operand.value(&right)
        })
}

fn host_name(host: &str) -> bool {
    if host.parse::<std::net::Ipv4Addr>().is_ok() {
        return true;
    }
    host.len() <= 253
        && host
            .rsplit('.')
            .next()
            .is_some_and(|suffix| suffix.bytes().any(|b| b.is_ascii_alphabetic()))
        && host.split('.').all(|label| {
            (1..=63).contains(&label.len())
                && !label.starts_with('-')
                && !label.ends_with('-')
                && label
                    .bytes()
                    .all(|b| b.is_ascii_alphanumeric() || b == b'-')
        })
}

// Restrict the spelling as well as the scheme. In particular, Writer
// resolves relative paths and treats a file query as part of the name.
fn absolute_address(value: &str) -> bool {
    let Some((scheme, rest)) = value.split_once(':') else {
        return false;
    };
    let suffix = if scheme.eq_ignore_ascii_case("mailto") {
        let (address, query) = rest.split_once('?').unwrap_or((rest, ""));
        let Some((mailbox, host)) = address.split_once('@') else {
            return false;
        };
        if mailbox.is_empty()
            || mailbox.starts_with('.')
            || mailbox.ends_with('.')
            || mailbox.contains("..")
            || !mailbox
                .bytes()
                .all(|b| b.is_ascii_alphanumeric() || b".-_+".contains(&b))
            || !host_name(host)
        {
            return false;
        }
        query
    } else {
        if !scheme.eq_ignore_ascii_case("http") && !scheme.eq_ignore_ascii_case("https") {
            return false;
        }
        let Some(rest) = rest.strip_prefix("//") else {
            return false;
        };
        let (authority, suffix) = rest.split_at(rest.find(['/', '?']).unwrap_or(rest.len()));
        let host = match authority.split_once(':') {
            Some((host, port))
                if port.bytes().all(|b| b.is_ascii_digit())
                    && port.parse::<u16>().is_ok_and(|p| p != 0) =>
            {
                host
            },
            Some(_) => return false,
            None => authority,
        };
        if !host_name(host)
            || suffix
                .split('?')
                .next()
                .is_some_and(|path| path.split('/').any(|part| matches!(part, "." | "..")))
        {
            return false;
        }
        suffix
    };
    let mut chars = suffix.bytes();
    while let Some(b) = chars.next() {
        if b == b'%' {
            let (Some(hi), Some(lo)) = (chars.next(), chars.next()) else {
                return false;
            };
            let (Some(hi), Some(lo)) = (char::from(hi).to_digit(16), char::from(lo).to_digit(16))
            else {
                return false;
            };
            // Do not admit encoded control characters, path traversal
            // segments, backslashes or quotes.
            if !matches!(
                hi * 16 + lo,
                0x20 | 0x23..=0x26 | 0x2b | 0x2f | 0x3a | 0x3d | 0x3f | 0x40
            ) {
                return false;
            }
        } else if !b.is_ascii_alphanumeric() && !b"-._~:/?@!$&'()*+,;=".contains(&b) {
            return false;
        }
    }
    true
}

pub(super) fn validate(operand: Operand, value: &str) -> Result<(), Error> {
    if operand == Operand::Url && value.contains('#') {
        return Err(Error::unsupported_source(
            "use the RTF hyperlink anchor property for a URL fragment",
        ));
    }
    if operand == Operand::Url && !value.is_empty() && !absolute_address(value) {
        return Err(Error::unsupported_source(
            "use an absolute HTTP, HTTPS or mailto address for an RTF hyperlink",
        ));
    }
    if (operand == Operand::Anchor && value.len() > 40)
        || value.contains(['\u{fffe}', '\u{ffff}'])
        || value.contains(['"', '\\'])
        || value.trim() != value
        || value.contains("  ")
        || value
            .chars()
            .any(|c| c.is_control() || (c.is_whitespace() && c != ' '))
        || (operand != Operand::Tip && (!value.is_ascii() || value.contains([' ', '{', '}'])))
        || (matches!(operand, Operand::Anchor | Operand::Frame)
            && !value
                .bytes()
                .all(|b| b.is_ascii_alphanumeric() || matches!(b, b'_' | b'-' | b'.')))
    {
        return Err(Error::unsupported_source(
            "RTF hyperlink operands require plain text with unambiguous spacing and quoting",
        ));
    }
    Ok(())
}

fn instruction(link: &HyperlinkField<'_>, edits: &[(Operand, String)]) -> Result<String, Error> {
    let mut code = String::from("HYPERLINK");
    let mut has_target = false;
    let mut has_switch = false;
    for operand in OPERANDS {
        let value = match edits.iter().find(|(key, _)| *key == operand) {
            Some((_, replacement)) if replacement.is_empty() => continue,
            Some((_, replacement)) => replacement.as_str(),
            None => match operand.value(link) {
                Some("") => return Err(Error::unsupported_source("empty RTF hyperlink operand")),
                Some(value) => value,
                None => continue,
            },
        };
        validate(operand, value)?;
        if operand == Operand::Tip && has_switch {
            return Err(Error::unsupported_source(
                "RTF screen tips require an address without an anchor or target frame",
            ));
        }
        if operand != Operand::Url {
            code.push(' ');
            code.push_str(operand.switch());
            has_switch = true;
        }
        has_target |= matches!(operand, Operand::Url | Operand::Anchor);
        code.push_str(" \"");
        code.push_str(&super::escape(value));
        code.push('"');
    }
    if !has_target {
        return Err(Error::invalid_value(
            "an RTF hyperlink needs an address or bookmark",
        ));
    }
    Ok(code)
}

pub(super) fn splices(
    source: &Source<'_>,
    inst: &Group,
    link: &HyperlinkField<'_>,
    edits: &[(Operand, String)],
    out: &mut Vec<Splice>,
) -> Result<(), Error> {
    // Exact source agreement proves that none of the separators or quotes
    // was synthesized by decoding a control, a fallback or a nested group.
    let raw = source
        .input
        .get(inst.range.clone())
        .and_then(|group| group.strip_prefix(r"{\*\fldinst "))
        .and_then(|payload| payload.strip_suffix('}'));
    let original = instruction(link, &[])?;
    if raw != Some(original.as_str())
        || original.contains(r"\u")
        || source.unicode_skip_at(inst.word_span.end)? != 1
    {
        return Err(Error::unsupported_source(
            "RTF hyperlink edits require quoted operands, single spaces and no encoding controls or line breaks",
        ));
    }
    out.push(Splice {
        range: inst.word_span.end..inst.range.end - 1,
        bytes: instruction(link, edits)?,
    });
    Ok(())
}
