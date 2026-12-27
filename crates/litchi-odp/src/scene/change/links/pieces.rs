//! Split a hyperlink into the same replaceable units as ordinary text runs.
//! Only an edit needs this index. Keep the literal spaces at span boundaries.
use super::{Cursor, Event, Reader, Result, Run, TEXTNS, encode, unescape};
use crate::scene::{Paragraph, scan::Projection};
use std::ops::Range;

enum Piece {
    Text,
    Data,
    Space,
    Tab,
    Break,
}

fn pieces(body: &str) -> Result<Vec<(Range<usize>, Piece)>> {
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
            parts.push((cursor..start, Piece::Text));
        }
        cursor = reader.buffer_position() as usize;
        let kind = match event {
            Event::CData(_) => Piece::Data,
            Event::Empty(ref tag) | Event::Start(ref tag) => {
                let kind = match tag.local_name().as_ref() {
                    b"s" => Piece::Space,
                    b"tab" => Piece::Tab,
                    b"line-break" => Piece::Break,
                    _ => continue,
                };
                if matches!(event, Event::Start(_)) {
                    reader
                        .read_to_end(tag.name())
                        .map_err(|e| super::super::invalid(e.to_string()))?;
                    cursor = reader.buffer_position() as usize;
                }
                kind
            },
            Event::Eof => break,
            _ => continue,
        };
        parts.push((start..cursor, kind));
    }
    Ok(parts)
}

/// Source text for find and replace, including literal spaces at run boundaries.
pub struct InlineText<'a> {
    xml: &'a str,
    scope: Cursor<'a>,
    projected: Projection,
    length: usize,
}

impl<'a> InlineText<'a> {
    /// Use the XML indexed by the scene. Visit its runs in document order.
    #[must_use]
    pub fn new(xml: &'a str) -> Self {
        Self {
            xml,
            scope: Cursor::new(xml),
            projected: Projection::default(),
            length: usize::MAX,
        }
    }

    /// Share whitespace state across runs. The paragraph length excludes
    /// its last collapsible space, exactly as in the scene reader.
    pub fn begin(&mut self, paragraph: &Paragraph) {
        self.projected = Projection::default();
        self.length = paragraph.text().len();
    }

    /// For each editable source range, return its visible text and whether
    /// leading source whitespace collapsed against the preceding piece.
    pub fn projected_pieces(&mut self, run: &Run) -> Option<Vec<(String, bool)>> {
        let body = self.xml.get(run.content.clone())?;
        let mut result = Vec::new();
        for (at, kind) in pieces(body).ok()? {
            let start = run.content.start + at.start;
            let raw = &body[at];
            let old = self.projected.value.len();
            let mut collapsed = false;
            match kind {
                Piece::Data | Piece::Text => {
                    let decoded;
                    let text = if matches!(kind, Piece::Data) {
                        raw.strip_prefix("<![CDATA[")?.strip_suffix("]]>")?
                    } else {
                        decoded = unescape(raw.as_bytes());
                        &decoded
                    };
                    collapsed = text.starts_with(char::is_whitespace)
                        && self.projected.value.ends_with(char::is_whitespace);
                    self.projected.push_text(text);
                },
                Piece::Tab => self.projected.push_explicit('\t', 1),
                Piece::Break => self.projected.push_explicit('\n', 1),
                Piece::Space => {
                    let mut scope = self.scope.before(start).ok()?;
                    scope.enter(raw);
                    let count = scope
                        .attribute(raw, TEXTNS, "c")
                        .and_then(|(_, v)| unescape(v.as_bytes()).trim().parse().ok())
                        .unwrap_or(1);
                    if count > crate::scene::scan::MAX_SPACES {
                        return None;
                    }
                    self.projected.push_explicit(' ', count);
                },
            }
            let end = self.length.min(self.projected.value.len());
            let value = self.projected.value.get(old.min(end)..end)?;
            result.push((value.to_owned(), collapsed));
        }
        Some(result)
    }

    /// The visible segments of a single run in isolation.
    pub fn pieces(&mut self, run: &Run) -> Option<Vec<String>> {
        self.projected = Projection::default();
        self.length = run.text.len();
        Some(
            self.projected_pieces(run)?
                .into_iter()
                .map(|(text, _)| text)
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

impl super::Planner<'_> {
    pub(super) fn replace_pieces(
        &mut self,
        run: &Run,
        prefix: &str,
        edits: &[(usize, &str)],
    ) -> Result<()> {
        use super::Fragment;
        let parts = pieces(&self.xml[run.content.clone()])?;
        for &(index, text) in edits {
            let (at, _) = parts
                .get(index)
                .ok_or_else(|| super::super::missing("text piece"))?;
            let range = run.content.start + at.start..run.content.start + at.end;
            let encoded = encode(prefix, text)?;
            let fragment = if encoded.markup.is_empty() {
                Fragment::Delete
            } else if encoded.plain {
                Fragment::Text(encoded.markup)
            } else {
                Fragment::Markup(encoded.markup)
            };
            self.push(range, fragment);
        }
        Ok(())
    }
}
