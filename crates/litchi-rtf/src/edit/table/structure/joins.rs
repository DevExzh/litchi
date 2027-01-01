//! A deleted paragraph mark before a table ends its paragraph only while the
//! table is there. Removing the table joins that paragraph to the next one.

use super::{Package, TableChange};

impl TableChange<'_> {
    /// UTF-8 offsets of the paragraph ends that disappear with their tables.
    fn lost_ends(&self, source: &Package) -> Vec<usize> {
        let provenance = source.model().text_provenance();
        let ends = &provenance.deleted_mark_ends;
        if ends.is_empty() || !matches!(self, Self::Remove(_)) {
            return Vec::new();
        }
        // Another table at the same place still separates the paragraphs.
        let mut kept: Vec<usize> = source
            .tables()
            .iter()
            .enumerate()
            .filter(|(t, table)| {
                !self.removes(*t, None)
                    && !(0..table.row_count()).all(|r| self.removes(*t, Some(r)))
            })
            .filter_map(|(t, _)| provenance.table_starts.get(t)?.offset)
            .collect();
        kept.sort_unstable();
        ends.iter()
            .copied()
            .filter(|end| kept.binary_search(&(end + 1)).is_err())
            .collect()
    }

    /// Whether the paragraphs outside the tables keep their text and format.
    pub(super) fn keeps_paragraphs(&self, before: &Package, after: &Package) -> bool {
        let lost = self.lost_ends(before);
        let mut rest = after.body().paragraphs();
        let mut joined = String::new();
        let mut open = None;
        for paragraph in before.body().paragraphs() {
            joined.push_str(&paragraph.to_text());
            open = Some(paragraph);
            if lost.binary_search(&paragraph.text_range().end).is_ok() {
                continue;
            }
            // The last paragraph mark decides the format of joined paragraphs.
            if !rest.next().is_some_and(|next| {
                next.format().raw() == paragraph.format().raw() && next.to_text() == joined
            }) {
                return false;
            }
            joined.clear();
            open = None;
        }
        // Nothing followed the table, so the paragraph is still the last one.
        open.is_none_or(|last| {
            rest.next().is_some_and(|next| {
                next.format().raw() == last.format().raw() && next.to_text() == joined
            })
        }) && rest.next().is_none()
    }
}
