//! ODF text sections can be part of a numeric format.

use super::{Error, Event, Namespace, ResolveResult, ResolvedReader, invalid_error};
use crate::advanced::NUMBER;

/// Consume one open `number:text-style` under the catalog reader's limits.
/// A single empty placeholder is Excel's `@`. Maps select numeric sections
/// and literal text can decorate either numbers or strings.
pub(super) fn read(reader: &mut ResolvedReader<'_>) -> Result<Option<&'static str>, Error> {
    let mut depth = 0usize;
    let mut placeholder = false;
    let mut plain = true;
    loop {
        let (ns, event) = reader.read_resolved_event()?;
        let open = matches!(event, Event::Start(_));
        match event {
            Event::Start(tag) | Event::Empty(tag) => {
                plain &= !placeholder
                    && depth == 0
                    && ns == ResolveResult::Bound(Namespace(NUMBER.as_bytes()))
                    && tag.local_name().as_ref() == b"text-content";
                placeholder = true;
                depth += usize::from(open);
            },
            Event::End(_) if depth == 0 => return Ok((plain && placeholder).then_some("@")),
            Event::End(_) => depth -= 1,
            Event::Text(text) if text.iter().all(u8::is_ascii_whitespace) => {},
            Event::Eof => return Err(invalid_error("incomplete ODS text data style").into()),
            _ => plain = false,
        }
    }
}
