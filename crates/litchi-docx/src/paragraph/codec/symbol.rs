//! Characters of symbol fonts: `w:sym` ([ECMA-376] Part 1 §17.3.3.30).

use litchi_ooxml_common::private::split_qualified_name;
use litchi_ooxml_common::xml::attributes::BytesStartExt as _;
use quick_xml::events::{BytesStart, Event};

/// The code of a `w:sym` in its symbol font, private-use characters
/// included. `word` decides by the prefix of an attribute whether it belongs
/// to the Word namespace.
// Symbols are rare, and many readers call this: keep one copy of the code.
#[inline(never)]
pub(super) fn symbol(
    element: &BytesStart<'_>,
    word: &dyn Fn(Option<&[u8]>) -> bool,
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
#[inline(never)]
pub(crate) fn run_symbol(element: &BytesStart<'_>) -> Option<char> {
    let (prefix, _) = split_qualified_name(element.name().into_inner());
    symbol(element, &|p| p == prefix)
}

/// Whether a Word element holds the old text of a tracked change.
pub(super) fn is_removed(local: &[u8]) -> bool {
    matches!(local, b"del" | b"moveFrom")
}

/// The open `w:del` and `w:moveFrom` elements of a forward scan. Their
/// symbols are no visible text, as `w:delText` is none.
#[derive(Default)]
pub(crate) struct Removed(usize);

impl Removed {
    /// Follow one event of the scan.
    #[inline(never)]
    pub(crate) fn observe(&mut self, event: &Event<'_>) {
        match event {
            Event::Start(e) if is_removed(e.local_name().as_ref()) => self.0 += 1,
            Event::End(e) if is_removed(e.local_name().as_ref()) => {
                self.0 = self.0.saturating_sub(1);
            },
            _ => {},
        }
    }

    /// [`run_symbol`], or nothing inside a removal.
    pub(crate) fn symbol(&self, element: &BytesStart<'_>) -> Option<char> {
        (self.0 == 0).then(|| run_symbol(element)).flatten()
    }
}
