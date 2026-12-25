//! The place of `table:named-expressions` among its siblings.
//!
//! The schema puts the definitions behind the tables of the spreadsheet and
//! behind the rows of a table. Excel calls a workbook corrupt that has them
//! first.

use litchi_core::Result;

use super::{Edit, Scope, Span, apply, missing_host, scan};

/// What an element is to the definitions beside it.
#[derive(Clone, Copy, PartialEq, Eq)]
pub(crate) enum Kind {
    Definitions,
    Before,
    After,
}

/// Classify a child of `office:spreadsheet` or `table:table`. Elements of
/// other namespaces, such as the conditional formats of LibreOffice, come
/// last.
pub(crate) fn kind(is_table: bool, is_office: bool, local: &[u8]) -> Kind {
    match local {
        b"named-expressions" if is_table => Kind::Definitions,
        b"database-ranges" | b"data-pilot-tables" | b"consolidation" | b"dde-links" if is_table => {
            Kind::After
        },
        _ if is_table || is_office => Kind::Before,
        _ => Kind::After,
    }
}

/// Where the definitions of one host belong.
#[derive(Debug, Clone, Default)]
pub(super) struct Place {
    /// The byte position; unknown for an empty host.
    pub(super) at: Option<usize>,
    /// How deep the children of the host are nested.
    pub(super) depth: usize,
    /// The containers since the last sibling that belongs before them.
    open: Vec<usize>,
}

impl Place {
    pub(super) fn new(depth: usize) -> Self {
        Self {
            depth,
            ..Self::default()
        }
    }

    /// Take note of the child that starts at `start`, before it joins
    /// `containers`.
    pub(super) fn child(&mut self, kind: Kind, start: usize, containers: &mut [Span]) {
        match kind {
            Kind::Definitions => self.open.push(containers.len()),
            Kind::After => {
                self.at.get_or_insert(start);
            },
            Kind::Before => {
                self.at = None;
                for index in self.open.drain(..) {
                    if let Some(container) = containers.get_mut(index) {
                        container.early = true;
                    }
                }
            },
        }
    }
}

/// Whether definitions stand before a table, column, row or another element
/// that belongs before them. Reads only the tag behind each container, so
/// that text in an unusual place can be taken for one.
pub(crate) fn has_early(xml: &str) -> bool {
    let mut rest = xml;
    while let Some(after) = behind(rest, ":named-expressions>") {
        rest = after;
        while rest.starts_with("<!--") {
            rest = behind(rest, "-->").unwrap_or_default();
        }
        let Some(tag) = rest.strip_prefix('<') else {
            continue;
        };
        let end = tag
            .find(|c: char| c.is_ascii_whitespace() || matches!(c, '>' | '/'))
            .unwrap_or(tag.len());
        let (prefix, local) = tag[..end].split_once(':').unwrap_or_default();
        // The start tag of a container without attributes is found, too.
        if !local.starts_with("named-")
            && kind(prefix == "table", prefix == "office", local.as_bytes()) == Kind::Before
        {
            return true;
        }
    }
    false
}

/// The text behind the first `mark` and the space that follows it.
#[inline(never)]
fn behind<'a>(text: &'a str, mark: &str) -> Option<&'a str> {
    let at = text.find(mark)?;
    Some(text[at + mark.len()..].trim_ascii_start())
}

/// Move definitions that stand too early to their place. Their bytes stay.
pub(crate) fn repair(xml: &str) -> Result<String> {
    let scan = scan(xml)?;
    let mut edits = Vec::new();
    for container in scan.containers.iter().filter(|container| container.early) {
        let host = match &container.scope {
            Scope::Global => scan.spreadsheet.as_ref(),
            // The innermost table around the container.
            Scope::Sheet(_) => scan.tables.iter().rev().find(|table| {
                table.start < container.start && table.place.at >= Some(container.end)
            }),
        }
        .ok_or_else(|| missing_host(&container.scope))?;
        let at = host
            .place
            .at
            .ok_or_else(|| missing_host(&container.scope))?;
        edits.push(Edit {
            start: container.start,
            end: container.end,
            replacement: String::new(),
        });
        edits.push(Edit {
            start: at,
            end: at,
            replacement: xml[container.start..container.end].to_owned(),
        });
    }
    apply(xml, edits)
}

#[cfg(test)]
mod tests {
    use super::{has_early, repair};
    use crate::codec::names::{parse, replace};

    const NAMES: &str = r#"<table:named-expressions><table:named-range table:name="N" table:cell-range-address="A.A1"/></table:named-expressions>"#;

    fn content(body: &str) -> String {
        format!(
            r#"<office:document-content xmlns:office="urn:oasis:names:tc:opendocument:xmlns:office:1.0" xmlns:table="urn:oasis:names:tc:opendocument:xmlns:table:1.0" xmlns:calcext="urn:x"><office:body><office:spreadsheet>{body}</office:spreadsheet></office:body></office:document-content>"#
        )
    }

    #[test]
    fn definitions_go_behind_the_tables_and_rows() {
        let row = "<table:table-row><table:table-cell/></table:table-row>";
        let formats = "<calcext:conditional-formats/>";
        for (sheet, after) in [
            ("", ""),
            ("", "<table:database-ranges/>"),
            (formats, "<table:data-pilot-tables/><table:dde-links/>"),
        ] {
            let page = |global: &str, local: &str| {
                content(&format!(
                    r#"<table:content-validations/><table:table table:name="A">{row}{local}{sheet}</table:table><table:table table:name="B"/>{global}{after}"#
                ))
            };
            let early = content(&format!(
                r#"<table:content-validations/>{NAMES}<table:table table:name="A">{NAMES}{row}{sheet}</table:table><table:table table:name="B"/>{after}"#
            ));
            let right = page(NAMES, NAMES);
            assert!(has_early(&early) && !has_early(&right));
            assert_eq!(repair(&early).unwrap(), right);
            assert_eq!(repair(&right).unwrap(), right);
            // Adding and changing definitions gives the same places.
            let definitions = parse(&right).unwrap();
            let declared = NAMES.replace(
                "expressions><table:named-r",
                "expressions xmlns:table=\"urn:oasis:names:tc:opendocument:xmlns:table:1.0\"><table:named-r",
            );
            let written = page(&declared, &declared);
            for source in [&early, &right, &page("", "")] {
                assert_eq!(replace(source, &definitions).unwrap(), written);
            }
        }
    }

    #[test]
    fn text_about_definitions_is_no_container() {
        assert!(!has_early("x:named-expressions></text:p><table:table>"));
        assert!(has_early(
            "<table:named-expressions></table:named-expressions><!-- a --> <!--b--><table:table>"
        ));
        assert!(!has_early(
            "<table:named-expressions><table:named-range/></table:named-expressions></office:spreadsheet>"
        ));
    }
}
