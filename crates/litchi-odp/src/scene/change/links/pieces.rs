//! Split a hyperlink into the same replaceable units as ordinary text runs.
//! Only an edit needs this index. Keep the literal spaces at span boundaries.
use super::{Event, Reader, Result, Run, encode, unescape};
use std::ops::Range;

fn pieces(body: &str) -> Result<Vec<(Range<usize>, String)>> {
    let mut reader = Reader::from_str(body);
    let mut parts = Vec::new();
    let mut cursor = 0;
    loop {
        let start = reader.buffer_position() as usize;
        let event = reader
            .read_event()
            .map_err(|e| super::super::invalid(e.to_string()))?;
        if matches!(event, Event::Text(_) | Event::GeneralRef(_)) {
            continue;
        }
        if start > cursor {
            parts.push((cursor..start, unescape(&body.as_bytes()[cursor..start])));
        }
        cursor = reader.buffer_position() as usize;
        let text = match event {
            Event::CData(data) => String::from_utf8_lossy(&data).into_owned(),
            Event::Empty(tag) | Event::Start(tag) => match tag.local_name().as_ref() {
                b"s" => {
                    let count = crate::scene::parts::attribute(&tag, b"c")
                        .and_then(|s| s.trim().parse::<usize>().ok())
                        .unwrap_or(1);
                    if count > 1_000_000 {
                        return Err(super::super::invalid(
                            "ODP space count exceeds the supported limit",
                        ));
                    }
                    " ".repeat(count)
                },
                b"tab" => "\t".into(),
                b"line-break" => "\n".into(),
                _ => continue,
            },
            Event::Eof => break,
            _ => continue,
        };
        parts.push((start..cursor, text));
    }
    Ok(parts)
}

impl Run {
    /// Text segments and whitespace controls in source order, retaining edge spaces.
    /// The markup must be the document indexed by this scene.
    #[must_use]
    pub fn inline_pieces(&self, xml: &str) -> Option<Vec<String>> {
        let body = xml.get(self.content.clone())?;
        Some(
            pieces(body)
                .ok()?
                .into_iter()
                .map(|(_, text)| text)
                .collect(),
        )
    }
}

pub(super) fn rewrite_pieces(body: &str, prefix: &str, edits: &[(usize, &str)]) -> Result<String> {
    let mut out = String::new();
    let mut cursor = 0;
    let parts = pieces(body)?;
    for &(index, text) in edits {
        let Some((at, _)) = parts.get(index) else {
            return Err(super::super::missing("link piece"));
        };
        if at.start < cursor {
            return Err(super::super::invalid("overlapping ODP link edits"));
        }
        out.push_str(&body[cursor..at.start]);
        out.push_str(&encode(prefix, text)?.markup);
        cursor = at.end;
    }
    out.push_str(&body[cursor..]);
    Ok(out)
}
