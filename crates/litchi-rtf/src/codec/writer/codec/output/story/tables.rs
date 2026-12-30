//! Body tables are positioned between inline events at the same text offset.

use super::{BodyEvent, BodyEventKind, Write, Writer, io};
use crate::raw::Tree;

/// Feed the stable event sort in source order, including at shared offsets.
pub(super) fn events<'a>(doc: &'a Tree<'a>) -> impl Iterator<Item = (usize, BodyEvent<'a, 'a>)> {
    let source = doc.text_provenance();
    (0..doc.tables().len()).filter_map(move |i| {
        let offset = source.table_start(i)?;
        let before = source.table_order.get(&i).map_or(usize::MAX, |v| v.0);
        Some((
            before,
            BodyEvent {
                offset,
                order: 1,
                kind: BodyEventKind::Table(doc, i),
            },
        ))
    })
}

impl<W: Write + ?Sized> Writer<W> {
    pub(super) fn write_body_table(&mut self, doc: &Tree<'_>, i: usize) -> io::Result<()> {
        let source = doc.text_provenance();
        if i > 0 && source.table_start(i - 1) == source.table_start(i) {
            self.write_str("{\\pard\\v\\par }\n")?;
        }
        self.write_table(
            doc.tables()
                .get(i)
                .ok_or_else(super::invalid_story_reference)?,
            doc.fields(),
            doc.navigation_entries(),
            doc.revisions(),
        )
    }
}
