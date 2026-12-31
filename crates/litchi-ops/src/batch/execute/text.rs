//! Admit and normalize line breaks in command text.

use super::{FileFormat, Props, Result, pending};

// The current native run setter maps LF to a soft break, while OfficeCLI v2
// has operation-specific control semantics. Run addition and paragraph setters
// use inline normalization; command run setters use the literal first text node.
pub(super) fn add_text_props<'a>(
    format: Option<FileFormat>,
    kind: &str,
    props: &'a Props<'a>,
    _edit: Option<&super::Edit>,
) -> Result<std::borrow::Cow<'a, Props<'a>>> {
    #[cfg(feature = "odt")]
    if matches!(
        format,
        Some(FileFormat::Odt | FileFormat::Oth | FileFormat::Odm)
    ) {
        use crate::format::odt::{Kind, write};
        match write::add_kind(kind) {
            Some(Kind::Heading) => return Ok(inline_text_props(props)),
            Some(Kind::Comment) => {
                if let Some(edit) = _edit
                    && edit.legacy_odt_marks()?
                {
                    write::comment::original(props, true)?;
                } else {
                    return Ok(inline_text_props(props));
                }
            },
            // A break has no text. Defer to the named break refusal before
            // checking controls, including during speculative admission.
            Some(Kind::Break)
                if has_text_controls(props)
                    && _edit.map_or(Ok(true), super::Edit::legacy_odt_marks)? =>
            {
                return Ok(std::borrow::Cow::Borrowed(props));
            },
            _ => {},
        }
    }
    if matches!(
        format,
        Some(FileFormat::Odt | FileFormat::Oth | FileFormat::Odm)
    ) && ["textbox", "footnote", "endnote", "hyperlink"]
        .iter()
        .any(|name| kind.eq_ignore_ascii_case(name))
    {
        return Ok(inline_text_props(props));
    }
    if matches!(
        format,
        Some(FileFormat::Odt | FileFormat::Oth | FileFormat::Odm)
    ) && ["header", "footer"]
        .iter()
        .any(|name| kind.eq_ignore_ascii_case(name))
    {
        // A line feed separates the paragraphs of a new header or footer and
        // U+000B breaks a line in one of them.
        return Ok(std::borrow::Cow::Borrowed(props));
    }
    if format == Some(FileFormat::Ppt)
        && ["slide", "shape", "textbox", "col", "column"]
            .iter()
            .any(|name| kind.eq_ignore_ascii_case(name))
    {
        // Native insertion converts paragraph marks and retains soft breaks.
        return Ok(std::borrow::Cow::Borrowed(props));
    }
    if format == Some(FileFormat::Doc)
        && ["cell", "tc", "column", "col"]
            .iter()
            .any(|name| kind.eq_ignore_ascii_case(name))
    {
        // The DOC cell writer names the text property when refusing a break.
        return Ok(std::borrow::Cow::Borrowed(props));
    }
    if format == Some(FileFormat::Doc)
        && ["field", "hyperlink", "link", "comment"]
            .iter()
            .any(|name| kind.eq_ignore_ascii_case(name))
    {
        // Normalize breaks in field results and between comment paragraphs.
        return Ok(inline_text_props(props));
    }
    if format == Some(FileFormat::Odp)
        && [
            "shape",
            "textbox",
            "connector",
            "connection",
            "line",
            "slide",
            "comment",
            "notes",
        ]
        .iter()
        .any(|k| kind.eq_ignore_ascii_case(k))
    {
        // The ODP drawing writer accepts one paragraph per line.
        return Ok(inline_text_props(props));
    }
    if format == Some(FileFormat::Pptx)
        && ["shape", "textbox", "notes", "placeholder", "ph"]
            .iter()
            .any(|name| kind.eq_ignore_ascii_case(name))
    {
        // Keep the distinction between a paragraph and a soft break for the PPTX writers.
        return Ok(std::borrow::Cow::Borrowed(props));
    }
    // A SmartArt's `text` is an outline: its line breaks separate nodes.
    // A content control writes its own breaks.
    if ["smartart", "sdt", "contentcontrol"]
        .iter()
        .any(|name| kind.eq_ignore_ascii_case(name))
    {
        return Ok(std::borrow::Cow::Borrowed(props));
    }
    if format == Some(FileFormat::Rtf)
        && [
            "cell",
            "tc",
            "footnote",
            "endnote",
            "comment",
            "hyperlink",
            "bookmark",
        ]
        .iter()
        .any(|name| kind.eq_ignore_ascii_case(name))
    {
        return Ok(inline_text_props(props));
    }
    if !kind.eq_ignore_ascii_case("r") && !kind.eq_ignore_ascii_case("run") {
        if !kind.eq_ignore_ascii_case("p") && !kind.eq_ignore_ascii_case("paragraph") {
            text_semantics(props)?;
        }
        return Ok(std::borrow::Cow::Borrowed(props));
    }
    Ok(inline_text_props(props))
}

pub(crate) fn inline_text_props<'a>(props: &'a Props<'a>) -> std::borrow::Cow<'a, Props<'a>> {
    if !props.iter().any(|(key, value)| {
        key.eq_ignore_ascii_case("text")
            && value
                .as_text()
                .is_some_and(|text| text.contains(['\r', '\u{b}']))
    }) {
        return std::borrow::Cow::Borrowed(props);
    }
    let mut normalized = Props::new();
    for (key, value) in props.iter() {
        let value = if key.eq_ignore_ascii_case("text") {
            match value.as_text() {
                Some(text) if text.contains(['\r', '\u{b}']) => {
                    // Only authored command input is normalized. Never infer
                    // controls by reverse-mapping flattened document text.
                    let mut output = String::with_capacity(text.len());
                    let mut chars = text.chars().peekable();
                    while let Some(character) = chars.next() {
                        match character {
                            '\r' => {
                                if chars.peek() == Some(&'\n') {
                                    chars.next();
                                }
                                output.push('\n');
                            },
                            '\u{b}' => output.push('\n'),
                            other => output.push(other),
                        }
                    }
                    crate::PropValue::from(output)
                },
                _ => value.clone(),
            }
        } else {
            value.clone()
        };
        normalized.push(key.clone(), value);
    }
    std::borrow::Cow::Owned(normalized)
}

pub(crate) fn has_text_controls(props: &Props<'_>) -> bool {
    props.iter().any(|(key, value)| {
        key.eq_ignore_ascii_case("text")
            && value
                .as_text()
                .is_some_and(|text| text.contains(['\n', '\r', '\u{b}']))
    })
}

fn text_semantics(props: &Props<'_>) -> Result<()> {
    if has_text_controls(props) {
        return Err(pending(
            "OfficeCLI text controls are not integrated for this command target",
        ));
    }
    Ok(())
}
