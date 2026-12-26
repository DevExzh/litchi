//! During body creation, format the runs on the plain paragraph axis first.
//! Insert all tables in a single pass at the resulting group boundaries.

use super::{Edit, Error, Package, Splices, TableChange, splice_body_ranges};
use crate::edit::producer_paragraphs::paragraph_ranges;

/// Tables staged at paragraph boundaries during body creation.
#[derive(Default)]
pub struct BodyTables {
    splices: Splices,
    positions: Vec<(Option<super::Align>, Option<i32>)>,
}

pub(super) fn position_matches(
    table: &crate::table::Table<'_>,
    alignment: Option<super::Align>,
    indent: Option<i32>,
) -> bool {
    table.rows().iter().all(|row| {
        alignment.is_none_or(|a| row.layout().alignment == Some(a))
            && indent.is_none_or(|n| {
                row.geometry()
                    .indent()
                    .is_some_and(|i| i.value() == n && i.unit() == crate::TableIndentUnit::Twips)
            })
    })
}

fn invalid() -> Error {
    Error::unsupported_source("RTF table placement does not match the body paragraphs")
}

impl BodyTables {
    /// Number of tables staged.
    #[must_use]
    pub fn len(&self) -> usize {
        self.splices.len()
    }

    /// Whether there are no pending tables.
    #[must_use]
    pub fn is_empty(&self) -> bool {
        self.splices.is_empty()
    }

    /// Stage an appended table after the specified number of paragraphs.
    /// Returns the number of encoded bytes.
    ///
    /// # Errors
    /// Refuses invalid table data or an oversized table.
    pub fn push(
        &mut self,
        edit: &Edit,
        after: usize,
        change: TableChange<'_>,
    ) -> Result<usize, Error> {
        self.push_with_position(edit, after, change, None, None)
    }

    /// Stage an appended table with alignment and an indent in twips.
    ///
    /// # Errors
    /// Refuses invalid table data, invalid distances and oversized tables.
    pub fn push_with_position(
        &mut self,
        edit: &Edit,
        after: usize,
        change: TableChange<'_>,
        alignment: Option<super::Align>,
        indent: Option<i32>,
    ) -> Result<usize, Error> {
        let mut bytes = Vec::new();
        if self
            .splices
            .last()
            .is_some_and(|(prev, _)| prev.start == after)
        {
            bytes.extend_from_slice(br"{\pard\par }");
        }
        change.write_table(edit, &mut bytes, alignment, indent)?;
        let size = bytes.len();
        self.splices.push((after..after, bytes));
        self.positions.push((alignment, indent));
        Ok(size)
    }

    pub(in crate::edit) fn insert(
        mut self,
        source: &Package,
        start: usize,
    ) -> Result<Package, Error> {
        let src = source.source_bytes().ok_or_else(invalid)?;
        let ranges = if source.paragraph_count() == 0 {
            Vec::new()
        } else {
            paragraph_ranges(source, std::str::from_utf8(src).map_err(|_| invalid())?)?
        };
        let mut paragraphs = source.body().paragraphs().enumerate().peekable();
        let mut pending = self.splices.iter_mut().peekable();
        while let Some((at, data)) = pending.next() {
            let n = at.start;
            let offset = if n == 0 {
                start
            } else {
                ranges.get(n - 1).ok_or_else(invalid)?.end
            };
            *at = offset..offset;
            // The first empty paragraph mark closes the table in the RTF
            // parser. A real empty following paragraph needs its own mark.
            while paragraphs.next_if(|(i, _)| *i < n).is_some() {}
            if paragraphs
                .peek()
                .is_some_and(|(i, p)| *i == n && p.is_empty())
                && pending.peek().is_none_or(|(next, _)| next.start != n)
            {
                data.extend_from_slice(br"{\pard\par }");
            }
        }
        let output = splice_body_ranges(src, &self.splices, source.limits())?;
        let result = Package::from_bytes_with_options(&output, source.options())?;
        if result.tables().len() != self.len()
            || result.paragraph_count() != source.paragraph_count()
            || result.text() != source.text()
            || result
                .tables()
                .iter()
                .zip(self.positions)
                .any(|(t, (a, n))| (a.is_some() || n.is_some()) && !position_matches(t, a, n))
        {
            return Err(invalid());
        }
        Ok(result)
    }
}
