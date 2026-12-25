//! Find what still needs a report before it moves or disappears.

use std::collections::HashSet;

use super::{Existing, tree::Element};
use crate::Rect;
use crate::merge::overlaps;
use crate::sheet::equivalent;
use litchi_opc::{OpcPackage, PackURI};
use quick_xml::escape::unescape;

/// The consumers that a removal or a rebuild cannot follow.
pub(super) enum Use {
    Slicer,
    Timeline,
    Chart,
    Formula,
}

impl Use {
    pub(super) const fn reason(&self) -> &'static str {
        match self {
            Self::Slicer => "a slicer filters this pivot table; remove the slicer in Excel first",
            Self::Timeline => {
                "a timeline filters this pivot table; remove the timeline in Excel first"
            },
            Self::Chart => "a pivot chart shows this pivot table; remove the chart first",
            Self::Formula => {
                "a GETPIVOTDATA formula reads this pivot table or cannot be checked; change the formula first"
            },
        }
    }
}

fn blob<'a>(package: &'a OpcPackage, uri: &PackURI) -> &'a [u8] {
    package.get_part(uri).map_or(&[], |part| part.blob())
}

fn lists(xml: &[u8], tab: u32, name: &str) -> bool {
    // An unreadable cache could name any report.
    Element::parse(xml).map_or(true, |root| {
        root.list("pivotTables").iter().any(|pivot| {
            pivot.number("tabId") == Some(tab)
                && pivot.attr("name").is_some_and(|n| equivalent(n, name))
        })
    })
}

/// The slicer or timeline connected to the report `name` on a sheet.
pub(super) fn filter(package: &OpcPackage, tab: u32, name: &str) -> Option<Use> {
    package.iter_parts().find_map(|part| {
        let found = match part.content_type() {
            crate::slicer_cache::SLICER_CACHE_CONTENT_TYPE => Use::Slicer,
            crate::timelines::TIMELINE_CACHE_CONTENT_TYPE => Use::Timeline,
            _ => return None,
        };
        lists(blob(package, part.partname()), tab, name).then_some(found)
    })
}

/// Whether a chart outside `ignored` shows the report `name` on `sheet`.
pub(super) fn chart(
    package: &OpcPackage,
    sheet: &str,
    name: &str,
    ignored: &HashSet<PackURI>,
) -> bool {
    package
        .iter_parts()
        .filter(|part| part.content_type().ends_with("chart+xml"))
        .filter(|part| !ignored.contains(part.partname()))
        .map(|part| blob(package, part.partname()))
        .any(|xml| {
            // The source is a small element in a large part.
            memchr::memmem::find_iter(xml, b"pivotSource").any(|at| {
                let start = memchr::memrchr(b'<', &xml[..at]).unwrap_or(at);
                if xml.get(start + 1) == Some(&b'/') {
                    return false;
                }
                // An unreadable source could name any report.
                let Ok(source) = Element::parse(&xml[start..]) else {
                    return true;
                };
                let Some(text) = source.child("name") else {
                    return false;
                };
                let text = String::from_utf8_lossy(&xml[start..][text.span.clone()]);
                let text = text.split(['<', '>']).nth(2).unwrap_or_default();
                let Ok(text) = unescape(text) else {
                    return true;
                };
                // The workbook is this one, whatever its name was.
                let (_, owner, pivot) = split(&text);
                equivalent(pivot, name) && owner.is_none_or(|owner| equivalent(&owner, sheet))
            })
        })
}

/// Whether a formula reads the report with GETPIVOTDATA. The second argument
/// is any cell of the report. One that is not a plain reference may be too.
pub(super) fn formula(book: &crate::Workbook, package: &OpcPackage, pivot: &Existing) -> bool {
    const NAME: &[u8] = b"GETPIVOTDATA";
    package.iter_parts().any(|part| {
        // The parts that hold formulas.
        if !["sheet+xml", "main+xml", "chart+xml", "table+xml"]
            .iter()
            .any(|kind| part.content_type().ends_with(kind))
        {
            return false;
        }
        let xml = blob(package, part.partname());
        memchr::memchr2_iter(b'G', b'g', xml).any(|at| {
            let Some(rest) = xml[at..]
                .get(..NAME.len())
                .filter(|text| text.eq_ignore_ascii_case(NAME))
                .and_then(|_| xml.get(at + NAME.len()..))
            else {
                return false;
            };
            let end = memchr::memchr(b'<', rest).unwrap_or(rest.len());
            let text = String::from_utf8_lossy(&rest[..end]);
            let Ok(text) = unescape(&text) else {
                return true;
            };
            // Plain text that mentions the function is not a call.
            let Some(arguments) = text.trim_start().strip_prefix('(') else {
                return false;
            };
            let Some(cell) = second(arguments) else {
                return true;
            };
            let (book_index, owner, cell) = split(cell);
            // Zero is this workbook, and the others have their number.
            if book_index
                .and_then(|text| text.parse::<u32>().ok())
                .is_some_and(|index| index > 0)
            {
                return false;
            }
            let Ok(cell) = Rect::from_a1(cell.trim()) else {
                return true;
            };
            let same = match owner {
                Some(owner) => equivalent(owner.trim(), &pivot.sheet),
                None => book
                    .sheets()
                    .find(|sheet| sheet.part_uri() == part.partname())
                    .is_none_or(|sheet| equivalent(sheet.name(), &pivot.sheet)),
            };
            same && pivot.areas().any(|area| overlaps(area, cell))
        })
    })
}

/// The workbook, the sheet and the rest of a reference such as
/// `'[Book.xlsx]My sheet'!Name`. The quotes may also start after the workbook.
fn split(text: &str) -> (Option<&str>, Option<String>, &str) {
    let Some((owner, rest)) = text.rsplit_once('!') else {
        return (None, None, text);
    };
    let owner = owner.trim();
    // A sheet name has no brackets.
    let (book, sheet) = match owner.rsplit_once(']') {
        Some((book, sheet)) => (book.rsplit_once('[').map(|(_, book)| book), sheet),
        None => (None, owner),
    };
    let sheet = match sheet.strip_suffix('\'') {
        Some(sheet) => sheet.strip_prefix('\'').unwrap_or(sheet).replace("''", "'"),
        None => sheet.to_owned(),
    };
    (book, Some(sheet), rest)
}

/// The second argument in the text after an opening parenthesis.
fn second(text: &str) -> Option<&str> {
    let mut quote = None;
    let mut depth = 0u32;
    let mut start = None;
    for (at, c) in text.char_indices() {
        if quote.is_some() {
            if quote == Some(c) {
                quote = None;
            }
            continue;
        }
        match c {
            '"' | '\'' => quote = Some(c),
            '(' | '{' | '[' => depth += 1,
            '}' | ']' => depth = depth.checked_sub(1)?,
            ')' if depth > 0 => depth -= 1,
            ',' | ')' if depth == 0 => {
                if let Some(start) = start {
                    return Some(text[start..at].trim());
                }
                if c == ')' {
                    return None;
                }
                start = Some(at + 1);
            },
            _ => {},
        }
    }
    None
}

#[cfg(test)]
mod tests {
    use super::{chart, second, split};
    use litchi_opc::{OpcPackage, PackURI, part::BlobPart};

    #[test]
    fn the_second_argument_ignores_commas_in_text_calls_and_sheet_names() {
        for (text, expected) in [
            (r#""Sales",$A$3)"#, Some("$A$3")),
            (r#""a,""b", 'x, y'!A3 ,"Region","W")"#, Some("'x, y'!A3")),
            ("T(A1,B1),C3)", Some("C3")),
            (r#""Sales")"#, None),
            (r#""Sales"#, None),
        ] {
            assert_eq!(second(text), expected, "{text}");
        }
    }

    #[test]
    fn a_reference_splits_with_the_quotes_on_either_side_of_the_workbook() {
        for (text, book, sheet, rest) in [
            ("PT", None, None, "PT"),
            ("Data!PT", None, Some("Data"), "PT"),
            ("'O''Brien! West'!PT", None, Some("O'Brien! West"), "PT"),
            ("[b.xlsx]Re port!PT", Some("b.xlsx"), Some("Re port"), "PT"),
            (
                "[b.xlsx]'O''Brien'!PT",
                Some("b.xlsx"),
                Some("O'Brien"),
                "PT",
            ),
            (
                "'[b.xlsx]O''Brien'!PT",
                Some("b.xlsx"),
                Some("O'Brien"),
                "PT",
            ),
            (
                "'C:\\a\\[b.xlsx]Data'!A1",
                Some("b.xlsx"),
                Some("Data"),
                "A1",
            ),
        ] {
            assert_eq!(split(text), (book, sheet.map(Into::into), rest), "{text}");
        }
    }

    #[test]
    fn a_chart_source_that_cannot_be_decoded_could_name_any_report() {
        for (source, used) in [
            ("[b]Data!PT", true),
            ("[b]Data!Other", false),
            ("[b]Data&unknown;!PT", true),
            ("[b]Data&#xZZ;!PT", true),
        ] {
            let mut package = OpcPackage::new();
            package.add_part(Box::new(BlobPart::new(
                PackURI::new("/xl/charts/chart1.xml").unwrap(),
                litchi_opc::constants::content_type::DML_CHART.into(),
                format!("<a><pivotSource><name>{source}</name></pivotSource></a>").into_bytes(),
            )));
            let found = chart(&package, "Data", "PT", &Default::default());
            assert_eq!(found, used, "{source}");
        }
    }
}
