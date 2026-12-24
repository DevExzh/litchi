//! Fields and links with the keys, types and stored results of DOCX.

use super::{Code, Error, FileFormat, InlineObject, K, NewNode, Result, update::unsupported};
use crate::format::field_code::{FIELD_TYPES, Operands, picture, typed};
use crate::props::{CoerceScratch, Props, safe_coerce_error};
use crate::value::{Scalar, ValueType};

static LINK: &[&str] = &["text", "url", "anchor", "tooltip"];
static FIELD: &[&str] = &[
    "text",
    "instruction",
    "fieldType",
    "name",
    "id",
    "format",
    "hyperlink",
    "expression",
    "trueText",
    "falseText",
];
static ALIASES: &[(&str, usize)] = &[
    ("instr", 1),
    ("code", 1),
    ("type", 2),
    ("fieldName", 3),
    ("bookmark", 3),
    ("bookmarkName", 3),
    ("styleName", 3),
    ("propertyName", 3),
    ("identifier", 4),
    ("condition", 7),
];

/// The field type an element name such as `pagenum` stands for.
pub(super) fn shortcut(kind: &str) -> Option<&'static str> {
    // `section` is an element of its own.
    FIELD_TYPES
        .iter()
        .map(|(name, _)| *name)
        .filter(|name| !matches!(*name, "section" | "hyperlink"))
        .find(|name| kind.eq_ignore_ascii_case(name))
}

fn invalid(key: &str) -> Error {
    Error::new(Code::InvalidValue, "invalid RTF field value")
        .with_property_wire(key)
        .with_format(FileFormat::Rtf)
}

/// The assigned texts in the order of `names`, each with its spelled key.
fn values<'a>(
    props: &'a Props<'_>,
    names: &[&str],
    aliases: &[(&str, usize)],
) -> Result<[Option<(&'a str, &'a str)>; 10]> {
    let mut values = [None; 10];
    for (key, value) in props.iter() {
        let key = key.as_str();
        let i = names
            .iter()
            .position(|name| key.eq_ignore_ascii_case(name))
            .or_else(|| {
                aliases
                    .iter()
                    .find(|(name, _)| key.eq_ignore_ascii_case(name))
                    .map(|(_, i)| *i)
            })
            .ok_or_else(|| unsupported(key, "this RTF field property cannot be added"))?;
        let text = if names[i] == "hyperlink" {
            let mut scratch = CoerceScratch::new();
            let flag = value.coerce(ValueType::Bool, &mut scratch);
            match flag
                .map_err(|error| safe_coerce_error(error).with_property_wire(key.to_owned()))?
            {
                Some(Scalar::Bool(true)) => "true",
                _ => "",
            }
        } else {
            value.as_text().ok_or_else(|| invalid(key))?
        };
        // The result alone can hold a tab.
        if text
            .chars()
            .any(|c| c.is_control() && !(i == 0 && c == '\t'))
        {
            return Err(unsupported(
                key,
                "RTF field text cannot contain this control character",
            ));
        }
        if values[i].is_some() {
            return Err(unsupported(key, "conflicting RTF field assignments"));
        }
        values[i] = Some((key, text));
    }
    Ok(values)
}

fn missing(key: &'static str) -> Error {
    Error::new(
        Code::MissingProperty,
        "supply a target or instruction for the RTF field",
    )
    .with_property_wire(key)
    .with_format(FileFormat::Rtf)
}

/// The encoded field and whether it reads back as a link.
pub(super) fn create(node: &NewNode<'_>) -> Result<(InlineObject, bool)> {
    if node.kind() == Some(K::Hyperlink) {
        return link(node.props()).map(|object| (object, true));
    }
    let values = values(node.props(), FIELD, ALIASES)?;
    let text = |i: usize| values[i].map(|(_, text)| text);
    let (code, cached) = if let Some((key, code)) = values[1] {
        // The raw instruction takes precedence over all typed properties.
        if code.trim().is_empty() {
            return Err(invalid(key));
        }
        (code.to_owned(), None)
    } else {
        let kind = text(2)
            .or_else(|| shortcut(node.kind_name()))
            .ok_or_else(|| missing("fieldType"))?;
        if let Some((key, _)) = values[4]
            && !kind.trim().eq_ignore_ascii_case("seq")
        {
            return Err(unsupported(key, "only a sequence field has an identifier"));
        }
        if let (Some(_), Some((key, _))) = (values[4], values[3]) {
            return Err(unsupported(key, "the identifier names the sequence"));
        }
        let format = text(5).map(|format| picture(format.to_owned()));
        typed(
            kind,
            &Operands {
                name: text(4).or(text(3)),
                format: format.as_deref(),
                hyperlink: text(6) == Some("true"),
                expression: text(7),
                true_text: text(8),
                false_text: text(9),
            },
        )
        .map_err(|error| {
            // Name the key as it was typed.
            let spelled = FIELD
                .iter()
                .position(|name| error.property_wire() == Some(name))
                .and_then(|i| values[i]);
            match spelled {
                Some((key, _)) => error.with_property_wire(key.to_owned()),
                None => error,
            }
            .with_format(FileFormat::Rtf)
        })?
    };
    let is_link = code
        .split_whitespace()
        .next()
        .is_some_and(|word| word.eq_ignore_ascii_case("HYPERLINK"));
    let result = text(0).map(str::to_owned).or(cached).unwrap_or_default();
    Ok((InlineObject::field(code.trim(), result)?, is_link))
}

fn link(props: &Props<'_>) -> Result<InlineObject> {
    let values = values(props, LINK, &[])?;
    for (key, text) in values.into_iter().take(3).skip(1).flatten() {
        if text.trim().is_empty() {
            return Err(invalid(key));
        }
    }
    let [text, url, anchor, tooltip, ..] = values;
    if let (Some((url, _)), Some((anchor, _))) = (url, anchor) {
        // A script that gives both keeps the first one.
        let second = props.iter().map(|(key, _)| key.as_str());
        let second = second.filter(|key| *key == url || *key == anchor).last();
        return Err(unsupported(
            second.unwrap_or(anchor),
            "a link has either a url or an anchor",
        ));
    }
    let get = |value: Option<(&'_ str, &'_ str)>| value.map(|(_, text)| text.to_owned());
    if url.or(anchor).is_none() {
        return Err(missing("url"));
    }
    let tooltip = get(tooltip).filter(|text| !text.is_empty());
    Ok(InlineObject::hyperlink(
        get(url).as_deref(),
        get(anchor).as_deref(),
        tooltip.as_deref(),
        &get(text).unwrap_or_default(),
    )?)
}
