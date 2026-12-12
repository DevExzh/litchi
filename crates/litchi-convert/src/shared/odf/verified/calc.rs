//! Fixed-size Calc sheets. A positive match checks the *whole* layout,
//! including the selected page master, band metrics, formats, formula
//! inputs and the cells covered by each merge. The normal source audit
//! still runs on every part and the destination checks still apply.

use super::*;
use crate::shared::odf::units::parse_length;
use std::collections::BTreeMap;

type Element<'a> = Node<'a, 'a>;
const NAME: (&str, &str) = (STYLENS, "name");
const FAMILY: (&str, &str) = (STYLENS, "family");
const STYLE: (&str, &str) = (TABLENS, "style-name");
const TYPE: (&str, &str) = (OFFICENS, "value-type");
const WIDTH: (&str, &str) = (STYLENS, "column-width");
const HEIGHT: (&str, &str) = (STYLENS, "row-height");
const SPAN: (&str, &str) = (TABLENS, "number-columns-spanned");
const REPEAT: (&str, &str) = (TABLENS, "number-columns-repeated");
const VIS: (&str, &str) = (TABLENS, "visibility");
const DATA: (&str, &str) = (STYLENS, "data-style-name");

fn children<'a>(n: Element<'a>) -> impl Iterator<Item = Element<'a>> {
    n.children().filter(Node::is_element)
}

fn single<'a>(n: Element<'a>, tag: (&str, &str)) -> Option<Element<'a>> {
    let mut c = children(n);
    let first = c.next()?;
    (first.has_tag_name(tag) && c.next().is_none()).then_some(first)
}

fn root(n: Element<'_>, tag: &str) -> bool {
    n.has_tag_name((OFFICENS, tag))
        && fields(n, &[(OFFICENS, "version")])
        && n.attribute((OFFICENS, "version")) == Some("1.3")
}

fn master<'a>(n: Element<'a>, target: FileFormat) -> Option<&'a str> {
    if !root(n, "document-styles") {
        return None;
    }
    let (mut page, mut master) = (None, None);
    for node in children(n) {
        if !fields(node, &[]) {
            return None;
        }
        match (node.tag_name().namespace(), node.tag_name().name()) {
            (Some(OFFICENS), "font-face-decls" | "styles") if leaf(node, &[]) => {},
            (Some(OFFICENS), "automatic-styles") if page.is_none() => {
                let layout = single(node, (STYLENS, "page-layout"))?;
                if !fields(layout, &[NAME]) {
                    return None;
                }
                page = Some(layout.attribute(NAME)?);
                let p = single(layout, (STYLENS, "page-layout-properties"))?;
                if !leaf(
                    p,
                    &[
                        (FONS, "page-width"),
                        (FONS, "page-height"),
                        (FONS, "margin"),
                    ],
                ) || !matches!(
                    (
                        p.attribute((FONS, "page-width"))?,
                        p.attribute((FONS, "page-height"))?
                    ),
                    ("8.5in", "11in") | ("21cm", "29.7cm")
                ) || (target != FileFormat::Xlsx
                    && p.attribute((FONS, "page-width"))? != "8.5in")
                    || !matches!(
                        (target, p.attribute((FONS, "margin"))?),
                        (_, "1.5cm") | (FileFormat::Xlsx | FileFormat::Xlsb, "2cm")
                    )
                {
                    return None;
                }
            },
            (Some(OFFICENS), "master-styles") if master.is_none() => {
                let m = single(node, (STYLENS, "master-page"))?;
                if !leaf(m, &[NAME, (STYLENS, "page-layout-name")])
                    || m.attribute((STYLENS, "page-layout-name"))? != page?
                {
                    return None;
                }
                master = Some(m.attribute(NAME)?);
            },
            _ => return None,
        }
    }
    master.filter(|s| simple_name(s))
}

#[derive(Clone, Copy, Eq, PartialEq)]
enum Display {
    General,
    Numeric,
    Date,
}

fn display(n: Element<'_>) -> Option<Display> {
    if !fields(n, &[NAME]) {
        return None;
    }
    if n.has_tag_name((NUMBERNS, "number-style")) {
        let a = single(n, (NUMBERNS, "number"))?;
        let digits = (NUMBERNS, "min-integer-digits");
        let places = (NUMBERNS, "decimal-places");
        return (leaf(a, &[digits, places])
            && a.attribute(digits)? == "1"
            && matches!(a.attribute(places)?, "0" | "2"))
        .then_some(Display::Numeric);
    }
    if !n.has_tag_name((NUMBERNS, "date-style")) {
        return None;
    }
    let mut parts = children(n);
    for key in ["year", "text", "month", "text", "day"] {
        let a = parts.next()?;
        if !a.has_tag_name((NUMBERNS, key)) {
            return None;
        }
        if key == "text" {
            if a.attributes().len() != 0 || a.children().count() != 1 || a.text()? != "-" {
                return None;
            }
        } else if !leaf(a, &[(NUMBERNS, "style")]) || a.attribute((NUMBERNS, "style"))? != "long" {
            return None;
        }
    }
    parts.next().is_none().then_some(Display::Date)
}

fn typography(p: Element<'_>) -> bool {
    let value = |k| p.attribute((FONS, k));
    leaf(
        p,
        &[
            (FONS, "font-family"),
            (FONS, "font-size"),
            (FONS, "font-weight"),
            (FONS, "font-style"),
            (FONS, "color"),
        ],
    ) && matches!(value("font-family"), Some("Liberation Sans" | "Arial"))
        && value("font-size")
            .and_then(|s| positive_points(s, 8..=16))
            .is_some()
        && matches!(value("font-weight"), None | Some("normal" | "bold"))
        && matches!(value("font-style"), None | Some("normal" | "italic"))
        && value("color").is_none_or(hex_color)
}

fn cell_style(n: Element<'_>, target: FileFormat) -> bool {
    let mut seen = BTreeSet::new();
    for p in children(n) {
        if !seen.insert(p.tag_name().name()) {
            return false;
        }
        let ok = match (p.tag_name().namespace(), p.tag_name().name()) {
            (Some(STYLENS), "text-properties") => {
                // BIFF8 has additional horizontal padding. Large fonts can
                // clip a date even when both readers report the same width.
                typography(p)
                    && (target != FileFormat::Xls
                        || p.attribute((FONS, "font-size"))
                            .and_then(|s| positive_points(s, 8..=10))
                            .is_some())
                    && (target != FileFormat::Xls
                        || matches!(
                            p.attribute((FONS, "color")),
                            None | Some("#003366" | "#000000" | "#ff0000")
                        ))
            },
            (Some(STYLENS), "table-cell-properties") => {
                let align = (STYLENS, "vertical-align");
                leaf(p, &[align])
                    && (target != FileFormat::Xls || p.attribute(align) == Some("top"))
                    && matches!(p.attribute(align), Some("top" | "middle" | "bottom"))
            },
            (Some(STYLENS), "paragraph-properties") => {
                let align = (FONS, "text-align");
                leaf(p, &[align])
                    && (target != FileFormat::Xls || p.attribute(align) == Some("start"))
                    && matches!(p.attribute(align), Some("start" | "end" | "center"))
            },
            _ => false,
        };
        if !ok {
            return false;
        }
    }
    seen.contains("text-properties")
        && seen.contains("table-cell-properties")
        && (target != FileFormat::Xls || seen.contains("paragraph-properties"))
}

#[derive(Default)]
struct Styles<'a> {
    widths: BTreeMap<&'a str, i64>,
    heights: BTreeMap<&'a str, u16>,
    cells: BTreeMap<&'a str, Display>,
    tables: BTreeSet<&'a str>,
}

fn styles<'a>(n: Element<'a>, master: &str, target: FileFormat) -> Option<Styles<'a>> {
    let mut result = Styles::default();
    let mut formats = BTreeMap::new();
    let mut ids = BTreeSet::new();
    for node in children(n) {
        let name = node.attribute(NAME)?;
        if ids.len() >= 64 || !simple_name(name) || !ids.insert(name) {
            return None;
        }
        if node.tag_name().namespace() == Some(NUMBERNS) {
            formats.insert(name, display(node)?);
            continue;
        }
        if !node.has_tag_name((STYLENS, "style")) {
            return None;
        }
        match node.attribute(FAMILY)? {
            "table"
                if leaf(node, &[NAME, FAMILY, (STYLENS, "master-page-name")])
                    && node.attribute((STYLENS, "master-page-name"))? == master =>
            {
                result.tables.insert(name);
            },
            "table-column" if fields(node, &[NAME, FAMILY]) => {
                let p = single(node, (STYLENS, "table-column-properties"))?;
                let length = parse_length(p.attribute(WIDTH)?)?;
                let width = length.emu()?.value;
                if !leaf(p, &[WIDTH])
                    || !(360_000..=4_320_000).contains(&width)
                    || target == FileFormat::Xls && width < 1_080_000
                    || width % 3600 != 0
                {
                    return None;
                }
                result.widths.insert(name, width);
            },
            "table-row" if fields(node, &[NAME, FAMILY]) => {
                let p = single(node, (STYLENS, "table-row-properties"))?;
                if !leaf(p, &[HEIGHT]) {
                    return None;
                }
                result.heights.insert(
                    name,
                    positive_points(
                        p.attribute(HEIGHT)?,
                        if target == FileFormat::Xls {
                            18..=48
                        } else {
                            12..=48
                        },
                    )?,
                );
            },
            "table-cell" if fields(node, &[NAME, FAMILY, DATA]) && cell_style(node, target) => {
                let display = match node.attribute(DATA) {
                    Some(id) => *formats.get(id)?,
                    None => Display::General,
                };
                result.cells.insert(name, display);
            },
            _ => return None,
        }
    }
    Some(result)
}

// Operands must resolve to previously declared numeric cells in the same
// grid. In particular a lexical reference to a date is not an ordinary
// number, nor is a reference constructed from a string.
fn arithmetic(formula: &str, numbers: &BTreeSet<(usize, usize)>) -> bool {
    let Some(expr) = formula.strip_prefix("of:=") else {
        return false;
    };
    let mut count = 0;
    for term in expr.split(['+', '-', '*']) {
        count += 1;
        if count > 2 {
            return false;
        }
        let Some(addr) = term.strip_prefix("[.").and_then(|s| s.strip_suffix(']')) else {
            return false;
        };
        let Some(&c @ b'A'..=b'Z') = addr.as_bytes().first() else {
            return false;
        };
        let Ok(r) = addr[1..].parse::<usize>() else {
            return false;
        };
        if !numbers.contains(&(r, usize::from(c - b'A'))) {
            return false;
        }
    }
    true
}

fn sheet(n: Element<'_>, styles: &Styles<'_>, names: &mut BTreeSet<String>) -> Option<()> {
    if !n.has_tag_name((TABLENS, "table"))
        || !fields(n, &[(TABLENS, "name"), STYLE])
        || !unique(names, n.attribute((TABLENS, "name")))
        || !styles.tables.contains(n.attribute(STYLE)?)
    {
        return None;
    }
    let (mut cols, mut rows, mut width, mut height) = (0usize, 0, 0, 0u32);
    let mut numbers = BTreeSet::new();
    for band in children(n) {
        if !matches!(band.attribute(VIS), None | Some("visible" | "collapse")) {
            return None;
        }
        if band.has_tag_name((TABLENS, "table-column")) && rows == 0 {
            if !leaf(band, &[STYLE, REPEAT, VIS]) {
                return None;
            }
            let count = band
                .attribute(REPEAT)
                .unwrap_or("1")
                .parse::<usize>()
                .ok()?;
            if !(1..=16).contains(&count) {
                return None;
            }
            cols += count;
            // Hidden bands still need metric and style checks, but do not
            // consume printable space. Count all of them toward the grid cap.
            let step = *styles.widths.get(band.attribute(STYLE)?)?;
            if band.attribute(VIS) != Some("collapse") {
                width += step * count as i64;
            }
            if cols > 16 || width > 5_760_000 {
                return None;
            }
            continue;
        }
        if cols == 0 || !band.has_tag_name((TABLENS, "table-row")) || !fields(band, &[STYLE, VIS]) {
            return None;
        }
        rows += 1;
        let step = *styles.heights.get(band.attribute(STYLE)?)?;
        if band.attribute(VIS) != Some("collapse") {
            height += u32::from(step);
        }
        if height > 640 || rows > 64 {
            return None;
        }
        let mut covered = 0;
        for (col, c) in children(band).enumerate() {
            if col >= cols {
                return None;
            }
            if covered > 0 {
                if !c.has_tag_name((TABLENS, "covered-table-cell")) || !leaf(c, &[]) {
                    return None;
                }
                covered -= 1;
                continue;
            }
            if !c.has_tag_name((TABLENS, "table-cell")) {
                return None;
            }
            if leaf(c, &[]) {
                continue;
            }
            if let Some(raw) = c.attribute(SPAN) {
                let span = raw.parse::<usize>().ok()?;
                if !(2..=cols - col).contains(&span) {
                    return None;
                }
                covered = span - 1;
            }
            let fmt = *styles.cells.get(c.attribute(STYLE)?)?;
            match c.attribute(TYPE)? {
                "string" if fmt == Display::General && fields(c, &[TYPE, STYLE, SPAN]) => {
                    let p = single(c, (TEXTNS, "p"))?;
                    if p.attributes().len() != 0
                        || p.children().count() != 1
                        || !plain(p.text()?, 64)
                    {
                        return None;
                    }
                },
                "float"
                    if fmt != Display::Date
                        && leaf(
                            c,
                            &[TYPE, STYLE, SPAN, (OFFICENS, "value"), (TABLENS, "formula")],
                        ) =>
                {
                    let value = c.attribute((OFFICENS, "value"))?;
                    if !value.parse::<f64>().ok().is_some_and(|v| v.abs() <= 1e9)
                        || value.len() > 12
                        || !value
                            .bytes()
                            .all(|v| v.is_ascii_digit() || matches!(v, b'.' | b'-'))
                    {
                        return None;
                    }
                    if let Some(f) = c.attribute((TABLENS, "formula"))
                        && !arithmetic(f, &numbers)
                    {
                        return None;
                    }
                    numbers.insert((rows, col));
                },
                "date"
                    if fmt == Display::Date
                        && leaf(c, &[TYPE, STYLE, SPAN, (OFFICENS, "date-value")]) =>
                {
                    let v = c.attribute((OFFICENS, "date-value"))?;
                    if v.len() != 10
                        || !("1901-01-01"..="9999-12-31").contains(&v)
                        || chrono::NaiveDate::parse_from_str(v, "%Y-%m-%d").is_err()
                    {
                        return None;
                    }
                },
                _ => return None,
            }
        }
        if covered != 0 {
            return None;
        }
    }
    (rows > 0).then_some(())
}

pub(super) fn verified(
    doc: &Document<'_>,
    common: &Document<'_>,
    target: FileFormat,
) -> Option<usize> {
    let master = master(common.root().raw, target)?;
    let n = doc.root().raw;
    if !root(n, "document-content") {
        return None;
    }
    let mut styleset = None;
    let mut names = BTreeSet::new();
    for item in children(n) {
        if !fields(item, &[]) {
            return None;
        }
        match (item.tag_name().namespace(), item.tag_name().name()) {
            (Some(OFFICENS), "font-face-decls") if leaf(item, &[]) => {},
            (Some(OFFICENS), "automatic-styles") if styleset.is_none() => {
                styleset = Some(styles(item, master, target)?)
            },
            (Some(OFFICENS), "body") if names.is_empty() => {
                let grid = single(item, (OFFICENS, "spreadsheet"))?;
                if !fields(grid, &[]) {
                    return None;
                }
                for t in children(grid) {
                    sheet(t, styleset.as_ref()?, &mut names)?;
                }
            },
            _ => return None,
        }
    }
    (!names.is_empty()).then_some(names.len())
}
