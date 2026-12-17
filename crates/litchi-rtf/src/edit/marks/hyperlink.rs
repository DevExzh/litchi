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

pub(super) fn validate(operand: Operand, value: &str) -> Result<(), Error> {
    if operand == Operand::Url && value.contains('#') {
        return Err(Error::unsupported_source(
            "use the RTF hyperlink anchor property for a URL fragment",
        ));
    }
    if value.contains(['"', '\\'])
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
