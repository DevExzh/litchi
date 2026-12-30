//! Compatibility input for cell formatting.

use super::{Code, Error, FileFormat, Props};
use litchi_xlsx::style::stylesheet::NumberFormat;

/// Only close a nonempty literal suffix after a valid number pattern.
/// A section separator, another placeholder or an incomplete escape
/// could mean that the missing quote belongs somewhere else.
#[cold]
pub(super) fn close_suffix(code: &str) -> Option<Box<str>> {
    // The closing quote must fit in Excel's 255-unit format code.
    if code.encode_utf16().nth(254).is_some() {
        return None;
    }
    let (pattern, literal) = code.rsplit_once('"')?;
    if literal.trim().is_empty()
        || !literal.chars().all(|c| c.is_alphabetic() || c == ' ')
        || !pattern.contains(['0', '#', '?'])
        || NumberFormat::validate_code(pattern).is_err()
    {
        return None;
    }
    let mut closed = code.to_owned();
    closed.push('"');
    NumberFormat::validate_code(&closed).ok()?;
    Some(closed.into_boxed_str())
}

/// Name the side override first, then the all-sides assignment. This lets
/// warning mode keep the line changes and the unaffected properties.
#[cold]
pub(super) fn missing_line(props: &Props<'_>, side: &str) -> Error {
    let mut wire = side;
    for (key, _) in props.iter() {
        let name = key.as_str();
        if super::CELL_WRITE_TABLE
            .lookup(name)
            .is_some_and(|(_, e)| e.spec.name == side)
        {
            wire = name;
            break;
        }
        if name.eq_ignore_ascii_case("border.color")
            || name.eq_ignore_ascii_case("border.all.color")
        {
            wire = name;
        }
    }
    Error::new(
        Code::UnsupportedProperty,
        "a border color conflicts with clearing the line. Set a line style or omit the color",
    )
    .with_format(FileFormat::Xlsx)
    .with_property_wire(wire)
}
