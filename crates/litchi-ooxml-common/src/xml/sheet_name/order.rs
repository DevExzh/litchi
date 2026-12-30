//! Workbook-local 3-D references in a changed tab catalog.

use std::cell::{Cell, OnceCell};
use std::collections::HashMap;

use super::{Result, invalid};
use crate::excel_key;

/// The old tab identities at the ends of a range after a permutation.
/// Moving an endpoint past its partner leaves the former neighbour behind.
/// A swap or a general permutation keeps both identities.
///
/// # Panics
///
/// The caller must supply ordered, in-bounds endpoints in the source catalog.
#[must_use]
pub fn ordered_endpoints(
    positions: &[usize],
    moved: Option<usize>,
    first: usize,
    last: usize,
) -> (usize, usize) {
    if positions[first] <= positions[last] {
        (first, last)
    } else if moved == Some(first) {
        (first + 1, last)
    } else if moved == Some(last) {
        (first, last - 1)
    } else {
        (last, first)
    }
}

/// A source catalog and its new positions, shared by all reference parts.
#[derive(Debug)]
pub struct SheetOrder<'a> {
    names: &'a [&'a str],
    index: OnceCell<HashMap<Box<str>, usize>>,
    positions: &'a [usize],
    moved: Option<usize>,
    run_start: Vec<usize>,
    affected: Cell<bool>,
}

pub(super) enum Span<'a> {
    Unchanged,
    Deleted,
    Changed(&'a str, Option<&'a str>),
}

impl<'a> SheetOrder<'a> {
    /// Map old tab names to their final zero-based positions. Removed tabs
    /// have position `usize::MAX`. Only a single move has a moving endpoint.
    /// A contiguous block in its original order needs no reference scan.
    ///
    /// # Errors
    ///
    /// Returns an error for inconsistent catalog lengths.
    pub fn new(
        names: &'a [&'a str],
        positions: &'a [usize],
        moved: Option<usize>,
    ) -> Result<Option<Self>> {
        if names.len() != positions.len() {
            return Err(invalid("sheet order does not match the source catalog"));
        }
        let contiguous =
            |pair: &[usize]| pair[1] != usize::MAX && pair[0].checked_add(1) == Some(pair[1]);
        if positions.windows(2).all(contiguous) {
            return Ok(None);
        }
        // An insertion or interior move can change membership without
        // changing either endpoint. Test each span in constant time.
        let mut start = 0;
        let mut run_start = vec![0; names.len()];
        for (i, pair) in positions.windows(2).enumerate() {
            if !contiguous(pair) {
                start = i + 1;
            }
            run_start[i + 1] = start;
        }
        Ok(Some(Self {
            names,
            index: OnceCell::new(),
            positions,
            moved,
            run_start,
            affected: Cell::new(false),
        }))
    }

    /// Whether any scanned reference covers a different sequence of sheets.
    #[must_use]
    pub fn affected(&self) -> bool {
        self.affected.get()
    }

    /// Whether a range's sequence of tabs changes, given its two original
    /// zero-based positions. Unknown positions conservatively count as changed.
    /// This query does not affect the aggregate [`Self::affected`] flag.
    #[must_use]
    pub fn affects(&self, first: usize, last: usize) -> bool {
        let (start, end) = (first.min(last), first.max(last));
        end >= self.positions.len()
            || self.positions[start] == usize::MAX
            || self.run_start[end] > start
    }

    /// Whether the range prefix changes, for formulas reading formula text.
    /// Positions refer to the original sheet catalog.
    #[must_use]
    pub fn rewrites(&self, first: usize, last: usize) -> bool {
        self.affects(first, last) && self.surviving_ends(first, last) != Some((first, last))
    }

    fn surviving_ends(&self, a: usize, b: usize) -> Option<(usize, usize)> {
        let (mut first, mut last) = (a.min(b), a.max(b));
        if last >= self.positions.len() {
            return None;
        }
        while self.positions[first] == usize::MAX {
            if first == last {
                return None;
            }
            first += 1;
        }
        while self.positions[last] == usize::MAX {
            last -= 1;
        }
        Some(ordered_endpoints(self.positions, self.moved, first, last))
    }

    /// Rewrite an already decoded formula during a dependency walk.
    /// Rules with relative references need the original 3-D reference origin.
    #[must_use]
    pub fn rewrite_formula(&self, formula: &str, rule: bool) -> Option<String> {
        let mapping = super::Mapping {
            renames: &[],
            order: Some(self),
            equivalent: &str::eq_ignore_ascii_case,
        };
        super::rename_formula_sheets(formula, &mapping, rule).text
    }

    pub(super) fn adjust(&self, left: &str, right: &str) -> Span<'a> {
        let index = self.index.get_or_init(|| {
            self.names
                .iter()
                .enumerate()
                .map(|(i, name)| (excel_key(name), i))
                .collect()
        });
        let (Some(&a), Some(&b)) = (index.get(&excel_key(left)), index.get(&excel_key(right)))
        else {
            return Span::Unchanged;
        };
        if !self.affects(a, b) {
            return Span::Unchanged;
        }
        self.affected.set(true);
        let Some((first, last)) = self.surviving_ends(a, b) else {
            return Span::Deleted;
        };
        if (first, last) == (a, b) {
            Span::Unchanged
        } else {
            Span::Changed(
                self.names[first],
                (last != first).then_some(self.names[last]),
            )
        }
    }
}

#[cfg(test)]
mod tests {
    use super::*;
    use crate::xml::sheet_name::{CHART, SML, rewrite_with_order};

    fn rewrite(content: &str, order: &SheetOrder<'_>) -> Option<String> {
        rewrite_with_order(
            content.as_bytes(),
            &[],
            &[],
            &str::eq_ignore_ascii_case,
            Some(order),
        )
        .unwrap()
        .map(|bytes| String::from_utf8(bytes).unwrap())
    }

    #[test]
    fn local_ranges_in_charts_tables_print_areas_and_pivot_sources() {
        let order = SheetOrder::new(&["One", "O'Brien", "三"], &[2, 0, 1], Some(0))
            .unwrap()
            .unwrap();
        let xml = format!(
            r#"<root xmlns="{}" xmlns:c="{}">
            <c:f>One:三!A1</c:f><calculatedColumnFormula>SUM(one:三!A2)</calculatedColumnFormula>
            <definedName name="_xlnm.Print_Area">One:三!A3</definedName>
            <worksheetSource name="One:三!A4"/><cfvo type="formula" val="SUM(One:三!A5)"/>
            </root>"#,
            std::str::from_utf8(SML).unwrap(),
            std::str::from_utf8(CHART).unwrap()
        );
        let updated = rewrite(&xml, &order).unwrap();
        assert_eq!(
            updated
                .matches("&apos;O&apos;&apos;Brien:三&apos;!A")
                .count(),
            5,
            "{updated}"
        );
        assert!(order.affected());
    }

    #[test]
    fn stable_ranges_strings_structured_and_external_references_are_inert() {
        let order = SheetOrder::new(&["One", "Two", "Three"], &[0, 2, 1], Some(2))
            .unwrap()
            .unwrap();
        let xml = r#"<f xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">SUM([1]Two:Three!A1,'[2]Two:Three'!A1,"Two:Three!A1",Table[Column Two:Three!A1])</f>"#;
        assert!(rewrite(xml, &order).is_none());
        assert!(!order.affected());
        assert!(rewrite(&xml.replace("[1]Two:Three", "One:Two"), &order).is_none());
        assert!(order.affected());
    }

    #[test]
    fn removing_a_complete_span_only_invalidates_its_own_prefix() {
        let order = SheetOrder::new(&["One", "Two", "Three"], &[usize::MAX, usize::MAX, 0], None)
            .unwrap()
            .unwrap();
        let xml = r#"<f xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">SUM(One:Two!A1,[0]One:Three!B2)</f>"#;
        assert!(
            rewrite(xml, &order)
                .unwrap()
                .ends_with("SUM(#REF!A1,[0]Three!B2)</f>")
        );
    }
    #[test]
    fn ordinary_cross_sheet_references_skip_the_xml_reader() {
        let order = SheetOrder::new(&["One", "Two"], &[1, 0], Some(0))
            .unwrap()
            .unwrap();
        // A malformed tail would fail if the XML reader were invoked.
        for value in [
            "A1+One!$A$1",
            "wow! text",
            "SUM(A1:B2)+'One'!A1",
            "One!A1:B2+Two!C3",
            "'O''Brien 1'!A1",
            "&apos;O&apos;&apos;Brien 1&apos;!A1",
            "&#10;One!A1",
        ] {
            let xml = format!("<x:f xmlns:x='urn:x'>{value}</x:f><");
            assert!(rewrite(&xml, &order).is_none(), "{value}");
        }
    }

    #[test]
    fn escaped_sheet_prefixes_reach_the_xml_reader() {
        let order = SheetOrder::new(&["One", "Two"], &[1, 0], Some(0))
            .unwrap()
            .unwrap();
        for value in [
            "One:Two!",
            "'One:Two'!",
            "&apos;One:Two&apos;!",
            "One&#58;Two!",
            "One&#x03A;Two&#33;",
            "One:<![CDATA[Two]]>!",
            "&#39;One:Two&#x27;!",
        ] {
            let xml = format!(
                r#"<f xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">SUM({value}A1)</f>"#
            );
            let output = rewrite(&xml, &order).unwrap();
            assert!(output.contains("Two") && !output.contains("One"), "{value}");
        }
    }

    #[test]
    fn dependency_checks_distinguish_text_changes_from_membership_changes() {
        let names = ["One", "Two", "Three"];
        let moved = SheetOrder::new(&names, &[1, 0, 2], Some(0))
            .unwrap()
            .unwrap();
        assert!(moved.affects(0, 1) && moved.rewrites(0, 1));
        assert!(moved.affects(0, 2) && !moved.rewrites(0, 2));
        let outside = SheetOrder::new(&names, &[1, 2, 0], Some(2))
            .unwrap()
            .unwrap();
        assert!(!outside.affects(0, 1) && !outside.rewrites(0, 1));
        assert!(!outside.affected());
        let inserted = SheetOrder::new(&names, &[0, 2, 3], None).unwrap().unwrap();
        assert!(inserted.affects(0, 1) && !inserted.rewrites(0, 1));
        let removed = SheetOrder::new(&names, &[usize::MAX, 0, 1], None)
            .unwrap()
            .unwrap();
        assert!(removed.rewrites(0, 2));
        assert!(!removed.affects(1, 2));
        // The shared permutation rule returns identities, not new positions.
        assert_eq!(ordered_endpoints(&[1, 0, 2], None, 0, 1), (1, 0));
        assert_eq!(ordered_endpoints(&[1, 0, 2], Some(0), 0, 1), (1, 1));
        assert_eq!(ordered_endpoints(&[1, 0, 2], Some(1), 0, 1), (0, 0));
    }
}
