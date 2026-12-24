//! Only element-only containers can lose indentation when a producer's
//! markup is copied into an authored fragment. Keep mixed content verbatim.

use super::{Result, invalid_error};
use quick_xml::events::Event;

pub(in crate::advanced) fn compact(xml: String) -> Result<Vec<u8>> {
    if !xml.contains(['\n', '\r', '\t']) && !xml.contains("> ") {
        return Ok(xml.into_bytes());
    }
    let mut reader = quick_xml::Reader::from_str(&xml);
    let mut structural = vec![true];
    let mut out = Vec::with_capacity(xml.len());
    let mut cursor = 0;
    loop {
        let at = reader.buffer_position();
        match reader
            .read_event()
            .map_err(|_| invalid_error("invalid worksheet layout markup"))?
        {
            Event::Start(tag) => structural.push(matches!(
                tag.name().as_ref(),
                b"table:table"
                    | b"table:table-row-group"
                    | b"table:table-column-group"
                    | b"table:table-header-rows"
                    | b"table:table-header-columns"
                    | b"table:table-row"
                    | b"table:table-cell"
                    | b"table:covered-table-cell"
                    | b"config:config-item-map-entry"
                    | b"table:database-range"
                    | b"table:filter"
                    | b"table:filter-or"
                    | b"table:filter-and"
                    | b"table:sort"
                    | b"table:subtotal-rules"
                    | b"table:subtotal-rule"
                    | b"style:style"
            )),
            Event::End(_) => {
                structural.pop();
            },
            Event::Text(text)
                if structural.last() == Some(&true) && text.iter().all(u8::is_ascii_whitespace) =>
            {
                let start = usize::try_from(at).map_err(|_| invalid_error("invalid XML offset"))?;
                out.extend_from_slice(&xml.as_bytes()[cursor..start]);
                cursor = start + text.len();
            },
            Event::Eof => break,
            _ => {},
        }
    }
    out.extend_from_slice(&xml.as_bytes()[cursor..]);
    Ok(out)
}
