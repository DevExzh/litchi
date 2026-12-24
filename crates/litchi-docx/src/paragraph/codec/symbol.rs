//! Characters of symbol fonts: `w:sym` ([ECMA-376] Part 1 §17.3.3.30).

use litchi_ooxml_common::private::split_qualified_name;
use litchi_ooxml_common::xml::attributes::BytesStartExt as _;
use quick_xml::events::BytesStart;

/// The code of a `w:sym` in its symbol font, private-use characters
/// included. `word` decides by the prefix of an attribute whether it belongs
/// to the Word namespace.
pub(super) fn symbol(
    element: &BytesStart<'_>,
    word: impl Fn(Option<&[u8]>) -> bool,
) -> Option<char> {
    let attr = element.checked_attributes().flatten().find(|a| {
        let (prefix, local) = split_qualified_name(a.key.into_inner());
        local == b"char" && word(prefix)
    })?;
    let value = quick_xml::escape::unescape(std::str::from_utf8(&attr.value).ok()?).ok()?;
    let code = u16::from_str_radix(&value, 16).ok()?;
    char::from_u32(code.into()).filter(|c| !c.is_control() && !matches!(c, '\u{fffe}' | '\u{ffff}'))
}

/// [`symbol`] for an element known to be a `w:sym`, whose attributes use the
/// prefix of the element.
pub(crate) fn run_symbol(element: &BytesStart<'_>) -> Option<char> {
    let (prefix, _) = split_qualified_name(element.name().into_inner());
    symbol(element, |p| p == prefix)
}
