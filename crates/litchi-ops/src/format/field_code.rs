//! Field instructions from OfficeCLI's typed field properties, and the
//! results a new field shows until an application updates it.

use crate::{Code, Error, Result};

#[cfg(any(feature = "doc", feature = "docx"))]
pub(crate) mod instruction;
pub(in crate::format) mod tokens;

/// The fields a new header or footer can end with.
#[cfg(any(feature = "doc", feature = "docx", feature = "rtf"))]
pub(crate) static STORY_FIELD: crate::value::Tokens = crate::value::Tokens::new(
    "story field",
    &[
        "page", "numpages", "date", "author", "title", "time", "filename",
    ],
    &[("pagenum", 0), ("pagenumber", 0)],
);

/// The instruction of a [`STORY_FIELD`].
#[cfg(any(feature = "doc", feature = "docx", feature = "rtf"))]
pub(in crate::format) fn story_instruction(name: &str) -> String {
    match name {
        "date" => " DATE \\@ \"yyyy-MM-dd\" ".to_owned(),
        other => format!(" {} ", other.to_ascii_uppercase()),
    }
}

/// The properties a typed field takes besides its type.
#[derive(Default)]
pub(in crate::format) struct Operands<'a> {
    /// The merge field, bookmark, style, property or sequence to name.
    pub(in crate::format) name: Option<&'a str>,
    pub(in crate::format) format: Option<&'a str>,
    /// Whether a reference links to its target.
    pub(in crate::format) hyperlink: bool,
    pub(in crate::format) expression: Option<&'a str>,
    pub(in crate::format) true_text: Option<&'a str>,
    pub(in crate::format) false_text: Option<&'a str>,
}

fn error(code: Code, message: &'static str) -> Error {
    Error::new(code, message)
}

/// Whether `word` names a field that shows a date or a time.
pub(in crate::format) fn dated(word: &str) -> bool {
    matches!(
        word,
        "DATE" | "TIME" | "CREATEDATE" | "PRINTDATE" | "SAVEDATE"
    )
}

/// A format without the switch that some scripts write before it.
pub(in crate::format) fn picture(format: String) -> String {
    let text = format.trim();
    match text
        .strip_prefix("\\@")
        .or_else(|| text.strip_prefix("\\#"))
    {
        Some(arg) => tokens::decoded(arg.trim()).into_owned(),
        None => format,
    }
}

/// OfficeCLI's field types and the instruction word each writes.
pub(in crate::format) static FIELD_TYPES: &[(&str, &str)] = &[
    ("page", "PAGE"),
    ("pagenum", "PAGE"),
    ("pagenumber", "PAGE"),
    ("numpages", "NUMPAGES"),
    ("section", "SECTION"),
    ("sectionpages", "SECTIONPAGES"),
    ("date", "DATE"),
    ("createdate", "CREATEDATE"),
    ("savedate", "SAVEDATE"),
    ("printdate", "PRINTDATE"),
    ("time", "TIME"),
    ("edittime", "EDITTIME"),
    ("author", "AUTHOR"),
    ("lastsavedby", "LASTSAVEDBY"),
    ("title", "TITLE"),
    ("subject", "SUBJECT"),
    ("filename", "FILENAME"),
    ("numwords", "NUMWORDS"),
    ("numchars", "NUMCHARS"),
    ("revnum", "REVNUM"),
    ("template", "TEMPLATE"),
    ("keywords", "KEYWORDS"),
    ("comments", "COMMENTS"),
    ("doccomments", "COMMENTS"),
    ("mergefield", "MERGEFIELD"),
    ("hyperlink", "HYPERLINK"),
    ("ref", "REF"),
    ("pageref", "PAGEREF"),
    ("noteref", "NOTEREF"),
    ("seq", "SEQ"),
    ("styleref", "STYLEREF"),
    ("docproperty", "DOCPROPERTY"),
    ("if", "IF"),
];

/// The instruction word of field type `kind`.
pub(in crate::format) fn field_word(kind: &str) -> Option<&'static str> {
    FIELD_TYPES
        .iter()
        .find(|(name, _)| name.eq_ignore_ascii_case(kind.trim()))
        .map(|(_, word)| *word)
}

/// The instruction and cached result OfficeCLI writes for a typed field;
/// a field of the date family gets no result (Litchi never reads the
/// clock), which `refresh` computes.
pub(in crate::format) fn typed(
    kind: &str,
    values: &Operands<'_>,
) -> Result<(String, Option<String>)> {
    let input = values.name;
    let plain = input.map(tokens::decoded);
    let name = plain.as_deref();
    let format = values.format;
    let word = field_word(kind).ok_or_else(|| {
        error(Code::InvalidValue, "unknown field type")
            .with_property_wire("fieldType")
            .with_suggestion("give the field's instruction instead")
    })?;
    let named = |quoted: bool| -> Result<String> {
        let name = name.filter(|name| !name.trim().is_empty()).ok_or_else(|| {
            error(Code::MissingProperty, "this field type needs a name").with_property_wire("name")
        })?;
        Ok(tokens::named(name, quoted || input != Some(name)))
    };
    let shown = || format!("«{}»", name.unwrap_or_default());
    let (mut code, cached) = match word {
        _ if dated(word) => (
            match format.filter(|format| !format.is_empty()) {
                Some(format) => format!(" {word} \\@ {} ", tokens::quoted(format)),
                None => format!(" {word} "),
            },
            None,
        ),
        "PAGE" | "NUMPAGES" | "SECTION" | "SECTIONPAGES" => {
            (format!(" {word} "), Some("1".to_owned()))
        },
        "MERGEFIELD" => {
            let name = named(false)?;
            let shown = shown();
            (format!(" {word} {name} "), Some(shown))
        },
        "REF" | "NOTEREF" | "PAGEREF" => {
            let name = named(false)?;
            let shown = if word == "PAGEREF" {
                "1".to_owned()
            } else {
                shown()
            };
            let switch = if values.hyperlink { " \\h" } else { "" };
            (format!(" {word} {name}{switch} "), Some(shown))
        },
        "IF" => {
            let expression = values
                .expression
                .filter(|expression| !expression.trim().is_empty())
                .ok_or_else(|| {
                    error(Code::MissingProperty, "an IF field needs its expression")
                        .with_property_wire("expression")
                })?;
            let quote = |text: Option<&str>| tokens::quoted(text.unwrap_or_default());
            (
                format!(
                    " IF {expression} {} {} ",
                    quote(values.true_text),
                    quote(values.false_text)
                ),
                None,
            )
        },
        "HYPERLINK" => (
            format!(" HYPERLINK {} ", named(true)?),
            name.map(str::to_owned),
        ),
        "SEQ" => (format!(" {word} {} ", named(false)?), None),
        "STYLEREF" | "DOCPROPERTY" => {
            let name = named(true)?;
            let shown = shown();
            (format!(" {word} {name} "), Some(shown))
        },
        _ => (format!(" {word} "), None),
    };
    if let Some(format) = format.filter(|format| !format.is_empty())
        && !dated(word)
    {
        code.push_str(&format!("\\# {} ", tokens::quoted(format)));
    }
    Ok((code, cached))
}

/// An instruction as OfficeCLI writes a raw one: with a leading and a
/// trailing space.
#[cfg(any(feature = "doc", feature = "docx"))]
pub(in crate::format) fn spaced(instruction: &str) -> String {
    let mut out = String::with_capacity(instruction.len() + 2);
    if !instruction.starts_with(' ') {
        out.push(' ');
    }
    out.push_str(instruction);
    if !instruction.ends_with(' ') {
        out.push(' ');
    }
    out
}
