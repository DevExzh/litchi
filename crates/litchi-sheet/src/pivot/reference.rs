//! Source syntax and range checks common to both Excel package formats.
use super::{Result, bad, unsupported};
use crate::{Rect, names::split_pivot_source_name};

/// A direct address, table or defined name in a worksheet scope.
pub struct Reference {
    /// The qualified sheet or, for a bare reference, the report sheet.
    pub sheet: usize,
    /// A direct area, absent when a catalog lookup is required.
    pub area: Option<Rect>,
    name: String,
    qualified: bool,
}

impl Reference {
    /// Split the sheet qualifier and recognize the whole-table suffix.
    #[inline(never)]
    pub fn parse(
        text: &str,
        target: usize,
        lookup: &dyn Fn(&str) -> Option<usize>,
    ) -> Result<Self> {
        let text = text.trim();
        let (text, whole) = match text.split_at_checked(text.len().saturating_sub(6)) {
            Some((table, area)) if area.eq_ignore_ascii_case("[#all]") => (table, true),
            _ => (text, false),
        };
        if text.contains(['[', ']']) {
            return Err(Self::missing());
        }
        let (qualifier, name) = split_pivot_source_name(text);
        let sheet = match qualifier.as_deref() {
            Some(s) => lookup(s)
                .or_else(|| lookup(s.trim()))
                .ok_or_else(Self::missing)?,
            None => target,
        };
        let area = if whole {
            None
        } else {
            Rect::from_a1(name.trim()).ok()
        };
        Ok(Self {
            sheet,
            area,
            name,
            qualified: qualifier.is_some(),
        })
    }

    /// The label to resolve in the table and defined-name catalogs.
    pub fn name(&self) -> &str {
        self.name.trim()
    }

    /// A source which does not resolve in the local workbook.
    #[cold]
    pub fn missing() -> super::Error {
        bad("source", "expected a local range, table or defined name")
    }

    /// Keep the headings and data of a table, leaving out its totals.
    #[inline(never)]
    pub fn table(&self, owner: usize, range: Rect, headers: u32, totals: u32) -> Result<Rect> {
        if (self.qualified && self.sheet != owner) || headers == 0 {
            return Err(Self::missing());
        }
        let (end, col) = range.end();
        Rect::new(range.start(), end.saturating_sub(totals), col).map_err(|_| Self::missing())
    }

    /// A defined name must resolve to one local range in its own scope.
    #[inline(never)]
    pub fn defined(
        reference: &str,
        scope: Option<usize>,
        lookup: &dyn Fn(&str) -> Option<usize>,
    ) -> Result<(usize, Rect)> {
        let reference = reference.trim_start_matches('=');
        let (owner, range) = split_pivot_source_name(reference);
        let Some(owner) = owner.filter(|_| !reference.contains(['[', ']'])) else {
            return Err(unsupported(
                "source",
                "a named pivot source needs a local worksheet range",
            ));
        };
        let single = || unsupported("source", "a named pivot source needs a single range");
        let owner = lookup(&owner).ok_or_else(single)?;
        if scope.is_some_and(|s| s != owner) {
            return Err(unsupported(
                "source",
                "a local name must refer to its own sheet",
            ));
        }
        Ok((owner, Rect::from_a1(&range).map_err(|_| single())?))
    }
}
