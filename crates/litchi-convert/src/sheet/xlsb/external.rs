//! External workbook references in XLSB defined names.

use crate::sheet::formula::{Expr, SheetScope};
use crate::sheet::model::ExternalBook;
use litchi_xlsb::external_link::Link;

#[derive(Default)]
pub(super) struct Books<'a> {
    links: Vec<(&'a Link, Option<u32>)>,
}

impl<'a> Books<'a> {
    /// The native renderer includes the file URI inside the brackets.
    /// SpreadsheetML uses a one-based relationship index there. Its parser
    /// splits an unnumbered URI at the colon as if it were a sheet span.
    pub(super) fn bind(
        &mut self,
        source: &'a litchi_xlsb::Workbook,
        books: &mut Vec<ExternalBook>,
        expr: &mut Expr,
    ) -> bool {
        let Expr::Reference(reference) = expr else {
            return false;
        };
        let SheetScope::Span(prefix, tail) = &reference.scope else {
            return false;
        };
        if !prefix.eq_ignore_ascii_case("[file") {
            return false;
        }
        let Some((path, sheets)) = tail.rsplit_once(']') else {
            return false;
        };
        let (first, last) = sheets
            .split_once(':')
            .map_or((sheets, None), |(a, b)| (a, Some(b.to_owned())));
        if self.links.is_empty() {
            self.links.extend(
                source
                    .external_link_iter()
                    .filter(|link| link.is_workbook())
                    .map(|link| (link, None)),
            );
        }
        let Some((book, number)) = self.links.iter_mut().find(|(link, _)| {
            let Some((scheme, rest)) = link.source().split_once(':') else {
                return false;
            };
            // Excel may repeat the same URL with different sheet catalogs.
            let has = |name: &str| link.sheet_names().iter().any(|s| s == name);
            scheme.eq_ignore_ascii_case("file")
                && rest == path
                && has(first)
                && last.as_deref().is_none_or(has)
        }) else {
            return false;
        };
        let number = *number.get_or_insert_with(|| {
            books.push(ExternalBook {
                target: book.source().to_owned(),
                sheets: book.sheet_names().to_vec(),
                names: Vec::new(),
            });
            books.len() as u32
        });
        reference.scope = SheetScope::External {
            book: number,
            first: Some(first.to_owned()),
            last,
        };
        true
    }
}

#[cfg(test)]
mod tests {
    use super::*;
    use litchi_sheet::formula::text;
    use litchi_xlsb::builder::{Builder, Worksheet};

    #[test]
    fn external_defined_names_use_output_book_ordinals() {
        let mut builder = Builder::new();
        builder.add_worksheet(Worksheet::new("Host"));
        for target in ["file:///first.xls", "file:///second.xls"] {
            builder
                .add_external_link(Link::workbook(target, vec!["Data".into()], vec![]).unwrap())
                .unwrap();
        }
        let package = builder.build().unwrap();
        let source = package.workbook().unwrap();
        let mut books = Vec::new();
        let mut links = Books::default();
        for (target, ordinal) in [("second", 1), ("first", 2), ("second", 1)] {
            let mut value = text::parse(&format!("'[file:///{target}.xls]Data'!$A$1")).unwrap();
            assert!(links.bind(source, &mut books, &mut value));
            let expected = text::parse(&format!("'[{ordinal}]Data'!$A$1")).unwrap();
            assert_eq!(value, expected);
        }
        assert_eq!(books.len(), 2);
        assert_eq!(books[0].target, "file:///second.xls");
        assert_eq!(books[1].target, "file:///first.xls");
    }

    #[test]
    fn repeated_file_url_keeps_the_sheet_list_that_contains_the_reference() {
        let mut builder = Builder::new();
        builder.add_worksheet(Worksheet::new("Host"));
        for sheet in ["Sales", "Notes"] {
            builder
                .add_external_link(
                    Link::workbook("file:///same.xls", vec![sheet.into()], vec![]).unwrap(),
                )
                .unwrap();
        }
        let package = builder.build().unwrap();
        let mut books = Vec::new();
        let mut links = Books::default();
        for sheet in ["Sales", "Notes", "Sales"] {
            let mut formula = text::parse(&format!("'[file:///same.xls]{sheet}'!$A$1")).unwrap();
            assert!(links.bind(package.workbook().unwrap(), &mut books, &mut formula));
        }
        assert_eq!(books.len(), 2);
        assert_eq!(books[0].sheets, ["Sales"]);
        assert_eq!(books[1].sheets, ["Notes"]);
    }
}
