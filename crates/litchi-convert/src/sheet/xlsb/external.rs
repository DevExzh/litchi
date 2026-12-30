//! External workbook references in XLSB defined names.

use crate::sheet::formula::{Expr, SheetScope};
use crate::sheet::model::ExternalBook;
use litchi_xlsb::external_link::Link;
use std::collections::HashMap;

#[derive(Default)]
pub(super) struct Books<'a> {
    links: HashMap<&'a str, (&'a Link, Option<u32>)>,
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
        if self.links.is_empty() {
            for book in source
                .external_link_iter()
                .filter(|link| link.is_workbook())
            {
                self.links.insert(book.source(), (book, None));
            }
        }
        let target = format!("{}:{path}", &prefix[1..]);
        let Some((book, number)) = self.links.get_mut(target.as_str()) else {
            return false;
        };
        let number = *number.get_or_insert_with(|| {
            books.push(ExternalBook {
                target,
                sheets: book.sheet_names().to_vec(),
                names: Vec::new(),
            });
            books.len() as u32
        });
        let (first, last) = sheets
            .split_once(':')
            .map_or((sheets, None), |(a, b)| (a, Some(b.to_owned())));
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
}
