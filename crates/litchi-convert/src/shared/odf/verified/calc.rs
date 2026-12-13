//! Fixed-size Calc sheets. A positive match checks the *whole* layout,
//! including the selected page master, band metrics, formats, formula
//! inputs and the cells covered by each merge. The normal source audit
//! still runs on every part and the destination checks still apply.

use super::*;
use crate::shared::odf::read::Styles as Resolved;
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

fn master<'a>(doc: &'a Document<'a>, target: FileFormat) -> Option<&'a str> {
    let n = doc.root().raw;
    if !root(n, "document-styles") {
        return None;
    }
    let (mut page, mut master) = (None, None);
    for node in children(n) {
        if !fields(node, &[]) {
            return None;
        }
        match (node.tag_name().namespace(), node.tag_name().name()) {
            (Some(OFFICENS), "font-face-decls") if leaf(node, &[]) => {},
            (Some(OFFICENS), "styles") => {},
            (Some(OFFICENS), "automatic-styles") if page.is_none() => {
                let mut used = children(node).filter(|n| !doc.unused(*n));
                let layout = used.next()?;
                if !layout.has_tag_name((STYLENS, "page-layout")) || used.next().is_some() {
                    return None;
                }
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
    Numeric(u8),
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
        .then_some(Display::Numeric(a.attribute(places)?.parse().ok()?));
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

const PARENT: (&str, &str) = (STYLENS, "parent-style-name");

/// Collect only the effective fields of the referenced chain. Automatic
/// styles can inherit from common named styles, not other automatic styles.
/// A property not in this vocabulary still requires a finding.
fn cell_style<'a>(
    mut n: Element<'a>,
    parents: &BTreeMap<&str, Element<'a>>,
    formats: &BTreeMap<&str, Display>,
    resolved: &Resolved<'_>,
    target: FileFormat,
) -> Option<CellStyle> {
    let mut props = BTreeMap::new();
    let data = resolved.cell_data_style(n.attribute(NAME)?);
    let mut chain = BTreeSet::new();
    loop {
        if !chain.insert(n.attribute(NAME)?) || !fields(n, &[NAME, FAMILY, DATA, PARENT]) {
            return None;
        }
        let mut seen = BTreeSet::new();
        for p in children(n) {
            if p.tag_name().namespace() != Some(STYLENS) || !seen.insert(p.tag_name().name()) {
                return None;
            }
            let allowed: &[(&str, &str)] = match p.tag_name().name() {
                "text-properties" => &[
                    (FONS, "font-family"),
                    (FONS, "font-size"),
                    (FONS, "font-weight"),
                    (FONS, "font-style"),
                    (FONS, "color"),
                ],
                "paragraph-properties" => &[(FONS, "text-align")],
                "table-cell-properties" => &[(STYLENS, "vertical-align")],
                _ => return None,
            };
            if !leaf(p, allowed) {
                return None;
            }
            for a in p.attributes() {
                props.entry(a.name()).or_insert(a.value());
            }
        }
        let Some(parent) = n.attribute(PARENT) else {
            break;
        };
        n = *parents.get(parent)?;
    }
    let value = |k| props.get(k).copied();
    let points = positive_points(value("font-size")?, 8..=16)?;
    if !matches!(value("font-family")?, "Liberation Sans" | "Arial")
        || !matches!(value("font-weight"), None | Some("normal" | "bold"))
        || !matches!(value("font-style"), None | Some("normal" | "italic"))
        || !value("color").is_none_or(hex_color)
        || !matches!(value("vertical-align")?, "top" | "middle" | "bottom")
        || !matches!(value("text-align"), None | Some("start" | "end" | "center"))
    {
        return None;
    }
    if target == FileFormat::Xls
        && (points > 10
            || value("text-align")? != "start"
            || value("vertical-align")? != "top"
            || !matches!(
                value("color"),
                None | Some("#003366" | "#000000" | "#ff0000")
            ))
    {
        return None;
    }
    let display = if let Some(id) = data {
        *formats.get(id)?
    } else {
        Display::General
    };
    Some(CellStyle { points, display })
}

#[derive(Clone, Copy)]
struct CellStyle {
    display: Display,
    points: u16,
}

#[derive(Default)]
struct Styles<'a> {
    widths: BTreeMap<&'a str, i64>,
    heights: BTreeMap<&'a str, u16>,
    cells: BTreeMap<&'a str, CellStyle>,
    tables: BTreeSet<&'a str>,
}

fn styles<'a>(
    n: Element<'a>,
    doc: &Document<'_>,
    common: Element<'a>,
    resolved: &Resolved<'_>,
    master: &str,
    target: FileFormat,
) -> Option<Styles<'a>> {
    let mut result = Styles::default();
    let mut formats = BTreeMap::new();
    let mut parents = BTreeMap::new();
    let mut styles = Vec::new();
    let mut ids = BTreeSet::new();
    let named = children(common)
        .filter(|g| g.has_tag_name((OFFICENS, "styles")))
        .flat_map(children);
    for (node, automatic) in named
        .map(|n| (n, false))
        .chain(children(n).filter(|n| !doc.unused(*n)).map(|n| (n, true)))
    {
        let name = node.attribute(NAME)?;
        let family = if node.tag_name().namespace() == Some(NUMBERNS) {
            "data-style"
        } else {
            node.attribute(FAMILY)?
        };
        if ids.len() >= 64 || !simple_name(name) || !ids.insert((family, name)) {
            return None;
        }
        if node.tag_name().namespace() == Some(NUMBERNS) {
            formats.insert(name, display(node)?);
            continue;
        }
        if !node.has_tag_name((STYLENS, "style")) {
            return None;
        }
        if !automatic {
            if node.attribute(FAMILY)? != "table-cell" {
                return None;
            }
            parents.insert(name, node);
        }
        styles.push((name, node));
    }
    for (name, node) in styles {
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
            "table-cell" => {
                let style = cell_style(node, &parents, &formats, resolved, target)?;
                result.cells.insert(name, style);
            },
            _ => return None,
        }
    }
    Some(result)
}

// Preserve the distinction between a valid reference and an exact
// numeric result. Only the latter establishes print clearance in BIFF8.
#[derive(Clone, Copy)]
enum Number {
    Exact(i64),
    Uncertain,
}

type Numbers = BTreeMap<(usize, usize), Number>;

fn arithmetic(formula: &str, numbers: &Numbers) -> Option<Number> {
    let operand = |term: &str| {
        let addr = term.strip_prefix("[.")?.strip_suffix(']')?;
        let &c @ b'A'..=b'Z' = addr.as_bytes().first()? else {
            return None;
        };
        let r = addr[1..].parse::<usize>().ok()?;
        numbers.get(&(r, usize::from(c - b'A'))).copied()
    };
    let expr = formula.strip_prefix("of:=")?;
    let Some(i) = expr.find(['+', '-', '*']) else {
        return operand(expr);
    };
    let a = operand(&expr[..i])?;
    let b = operand(&expr[i + 1..])?;
    let (Number::Exact(a), Number::Exact(b)) = (a, b) else {
        return Some(Number::Uncertain);
    };
    let result = match expr.as_bytes()[i] {
        b'+' => a.checked_add(b),
        b'-' => a.checked_sub(b),
        _ => a.checked_mul(b),
    };
    // Keep integer arithmetic within Excel's exact decimal precision.
    Some(match result {
        Some(v) if v.unsigned_abs() < 1_000_000_000_000_000 => Number::Exact(v),
        _ => Number::Uncertain,
    })
}

fn number_slots(n: Number, display: Display) -> Option<usize> {
    let Number::Exact(value) = n else { return None };
    let suffix = match display {
        Display::General if value.unsigned_abs() < 1_000_000_000 => 0,
        Display::Numeric(0) => 0,
        Display::Numeric(d) => usize::from(d) + 1,
        _ => return None,
    };
    Some(value.to_string().len() + suffix)
}

/// Bound ink by the effective font and visible portion of the merge.
/// The two admitted typefaces fit an ASCII glyph in 1.1 em including
/// italic overhang, and digits, signs and separators in 0.65 em. Reserve
/// both BIFF cell insets plus rounding clearance at the clipped edge.
fn fits(width: i64, points: u16, glyphs: usize, text: bool) -> bool {
    let hundredths = if text { 110 } else { 65 };
    let ink = i64::try_from(glyphs)
        .unwrap_or(i64::MAX)
        .saturating_mul(i64::from(points) * hundredths * 127);
    ink.saturating_add(6 * 12700) <= width
}

fn sheet(
    n: Element<'_>,
    styles: &Styles<'_>,
    names: &mut BTreeSet<String>,
    target: FileFormat,
    uncertain: &mut BTreeSet<Category>,
) -> Option<()> {
    if !n.has_tag_name((TABLENS, "table"))
        || !fields(n, &[(TABLENS, "name"), STYLE])
        || !unique(names, n.attribute((TABLENS, "name")))
        || !styles.tables.contains(n.attribute(STYLE)?)
    {
        return None;
    }
    let (mut cols, mut rows, mut width, mut height) = (0usize, 0, 0, 0u32);
    let mut numbers = Numbers::new();
    let mut widths = [0_i64; 16];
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
            if band.attribute(VIS) != Some("collapse") {
                widths[cols - count..cols].fill(step);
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
            let cell = *styles.cells.get(c.attribute(STYLE)?)?;
            let fmt = cell.display;
            let visible = &widths[col..=col + covered];
            let available = visible.iter().sum();
            let biff = target == FileFormat::Xls;
            if biff && covered > 0 && visible.contains(&0) {
                uncertain.insert(Category::Dimensions);
            }
            match c.attribute(TYPE)? {
                "string" if fmt == Display::General && fields(c, &[TYPE, STYLE, SPAN]) => {
                    let p = single(c, (TEXTNS, "p"))?;
                    if p.attributes().len() != 0
                        || p.children().count() != 1
                        || !plain(p.text()?, 64)
                    {
                        return None;
                    }
                    if biff && !fits(available, cell.points, p.text()?.len(), true) {
                        uncertain.insert(Category::Dimensions);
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
                    let formula = c.attribute((TABLENS, "formula"));
                    let effective = if let Some(f) = formula {
                        arithmetic(f, &numbers)?
                    } else {
                        value
                            .parse::<i64>()
                            .map_or(Number::Uncertain, Number::Exact)
                    };
                    if biff
                        && number_slots(effective, fmt)
                            .is_none_or(|slots| !fits(available, cell.points, slots, false))
                    {
                        // A stale or unprovable result is a formula loss.
                        // For a correct result it is a cell-width problem.
                        let consistent = matches!(effective,Number::Exact(actual) if value.parse::<i64>()==Ok(actual));
                        uncertain.insert(if formula.is_some() && !consistent {
                            Category::Formulas
                        } else {
                            Category::Dimensions
                        });
                    }
                    numbers.insert((rows, col), effective);
                },
                "date"
                    if fmt == Display::Date
                        && leaf(c, &[TYPE, STYLE, SPAN, (OFFICENS, "date-value")]) =>
                {
                    if biff && !fits(available, cell.points, 10, false) {
                        uncertain.insert(Category::Dimensions);
                    }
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
    resolved: &Resolved<'_>,
    target: FileFormat,
    uncertain: &mut BTreeSet<Category>,
) -> Option<usize> {
    let master = master(common, target)?;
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
                styleset = Some(styles(
                    item,
                    doc,
                    common.root().raw,
                    resolved,
                    master,
                    target,
                )?)
            },
            (Some(OFFICENS), "body") if names.is_empty() => {
                let grid = single(item, (OFFICENS, "spreadsheet"))?;
                if !fields(grid, &[]) {
                    return None;
                }
                for t in children(grid) {
                    sheet(t, styleset.as_ref()?, &mut names, target, uncertain)?;
                }
            },
            _ => return None,
        }
    }
    (!names.is_empty()).then_some(names.len())
}

#[cfg(test)]
mod tests {
    use super::*;
    #[test]
    fn biff_clearance_follows_chained_arithmetic_and_all_visible_columns() {
        let mut numbers = Numbers::from([
            ((1, 0), Number::Exact(999_999_999)),
            ((1, 1), Number::Exact(10_000)),
        ]);
        let product = arithmetic("of:=[.A1]*[.B1]", &numbers).unwrap();
        let required = number_slots(product, Display::Numeric(2)).unwrap();
        assert_eq!(required, 16);
        assert!(!fits(1_123_200, 10, required, false));
        numbers.insert((1, 2), product);
        let square = arithmetic("of:=[.C1]*[.C1]", &numbers).unwrap();
        assert!(number_slots(square, Display::Numeric(2)).is_none());
        assert!(fits(2_160_000, 10, "West 27".len(), true));
        assert!(!fits(2_160_000, 10, "WWWWWWWWWWWWWWWWWW".len(), true));
    }
}
