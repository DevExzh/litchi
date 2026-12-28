//! Worksheet features of an ODS sheet: drawing frames and custom shapes,
//! `calcext` conditional formats, content validations, the auto-filter database
//! range and manual page breaks.
//!
//! [`read`] projects them from `content.xml` without decoding cell values.
//! The `Edit` verbs in `document.rs` change them as byte-exact provenance
//! splices of `content.xml` (and of `styles.xml` for the named cell style a
//! conditional format applies): every element an edit does not touch keeps
//! its bytes. A splice that needs one cell, row or column on its own (a
//! validation binding, a page break) splits the repeated run that holds it
//! and copies the rest of the run verbatim.
//!
//! Conditional-format formulas use the OpenFormula reference syntax
//! (`[.A1]`); [`to_odff`] and [`from_odff`] convert the A1 syntax of the
//! unified vocabulary.

mod attributes;
pub mod charts;
mod content;
pub mod drawing;
mod formula;
mod geometry;
pub mod layout;
pub(crate) mod maps;
pub(crate) use content::splice_sheet;
pub use maps::map_namespaces;
pub mod runs;
pub(crate) mod view;
pub use formula::{from_odff, to_odff};
pub use litchi_core::selector::column_letters;
pub use view::ViewChange;

use std::collections::BTreeMap;
use std::ops::Range;

use litchi_core::{Error, Result, xml::escape_xml};

use litchi_odf_common::core::{
    AuthoredXmlFragment, XmlSourcePart, XmlSplicePublication, rebuild_package_with_xml_splices,
};
use quick_xml::events::Event;

use super::{
    CALCEXT, DRAW, FO, OFFICE, STYLE, Span, TABLE, TEXT, XLINK, attribute, children, invalid,
    invalid_error, is_element, is_self_closing_span, scan, select_sheet,
};
use crate::model::conditional_format::{self as cf, Format};
use crate::package::Archive;

const SVG: &str = "urn:oasis:names:tc:opendocument:xmlns:svg-compatible:1.0";
const LITCHI_CF_STYLE: &str = "Litchi_CF_";
const LITCHI_BREAK_STYLE: &str = "Litchi_Break_";
const LITCHI_SHAPE_STYLE: &str = "Litchi_Shape_";
/// The widest grid an ODS sheet addresses (`XFD1048576`).
const MAX_ROWS: u32 = 1_048_576;
const MAX_COLUMNS: u32 = 16_384;
/// The most cells one validation binding or materialization touches.
const MAX_MATERIALIZED_CELLS: u64 = 1_048_576;

// ---------------------------------------------------------------------------
// Public model

/// A zero-based inclusive `(first_row, first_column, last_row, last_column)`
/// cell rectangle.
pub type Rect = (u32, u32, u32, u32);

/// The features of one sheet.
#[derive(Debug, Clone, Default, PartialEq)]
pub struct Features {
    /// Direct drawings followed by nested pictures, each in document order.
    pub drawings: Vec<Drawing>,
    /// `calcext:conditional-format` elements, in document order.
    pub formats: Vec<Format>,
    /// Content validations bound to cells of the sheet, in catalog order.
    pub validations: Vec<Validation>,
    /// The sheet's auto-filter database range.
    pub auto_filter: Option<AutoFilter>,
    /// Rows (zero-based) whose style breaks the page before them.
    pub row_breaks: Vec<u32>,
    /// Columns (zero-based) whose style breaks the page before them.
    pub column_breaks: Vec<u32>,
}

/// Whether a drawing is a picture or another shape.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub enum DrawingKind {
    /// A `draw:frame` holding a `draw:image`.
    Picture,
    /// A `draw:custom-shape` (or a legacy `draw:rect`/`draw:ellipse`).
    Shape,
}

/// A picture or shape of a sheet.
#[derive(Debug, Clone, PartialEq)]
pub struct Drawing {
    /// Picture or shape.
    pub kind: DrawingKind,
    /// `draw:name`.
    pub name: Option<String>,
    /// `svg:title`.
    pub title: Option<String>,
    /// `svg:desc` (alternative text).
    pub description: Option<String>,
    /// The cell a cell-anchored drawing sits in (zero-based row, column).
    pub cell: Option<(u32, u32)>,
    /// `table:end-cell-address` as a zero-based cell.
    pub end_cell: Option<(u32, u32)>,
    /// `svg:x`, `svg:y`, `svg:width`, `svg:height` in centimetres.
    pub frame: [Option<f64>; 4],
    /// `xlink:href` of the picture's `draw:image`.
    pub image: Option<String>,
    /// `draw:enhanced-geometry`'s `draw:type` (or the legacy element name).
    pub geometry: Option<String>,
    /// The shape's paragraph text, paragraphs joined by newlines.
    pub text: Option<String>,
    /// The fill of the shape's graphic style: `None` for no fill, the color
    /// for a solid one.
    pub fill: Option<Option<String>>,
    /// The stroke of the shape's graphic style: `None` for none, the color
    /// and width otherwise.
    pub line: Option<Option<(String, Option<String>)>>,
}

/// A content validation as it applies to one sheet.
#[derive(Debug, Clone, PartialEq, Eq)]
pub struct Validation {
    /// `table:name`.
    pub name: String,
    /// `table:condition`.
    pub condition: String,
    /// The cell rectangles of the sheet bound to it, zero-based inclusive
    /// `(first_row, first_column, last_row, last_column)`.
    pub ranges: Vec<(u32, u32, u32, u32)>,
    /// `table:allow-empty-cell`.
    pub allow_empty: bool,
    /// `table:display-list` is not `none`.
    pub display_list: bool,
    /// The help message: title, text, displayed.
    pub help: Option<(Option<String>, Option<String>, bool)>,
    /// The error message: type, title, text, displayed.
    pub error: Option<(String, Option<String>, Option<String>, bool)>,
}

/// The auto-filter of a sheet: its database range.
#[derive(Debug, Clone, PartialEq, Eq)]
pub struct AutoFilter {
    /// `table:name` of the database range.
    pub name: String,
    /// The zero-based inclusive rectangle it covers.
    pub range: (u32, u32, u32, u32),
}

/// A validation to write.
#[derive(Debug, Clone, PartialEq, Eq)]
pub struct ValidationSpec {
    /// The rectangles it binds, zero-based inclusive.
    pub ranges: Vec<(u32, u32, u32, u32)>,
    /// `table:condition` (with its `of:` namespace prefix).
    pub condition: String,
    /// `table:allow-empty-cell`.
    pub allow_empty: bool,
    /// Whether a list shows its drop-down.
    pub display_list: bool,
    /// Help title, text and whether it shows.
    pub help: (Option<String>, Option<String>, bool),
    /// Error type (`stop`, `warning`, `information`), title, text and whether
    /// it shows.
    pub error: (String, Option<String>, Option<String>, bool),
}

/// The formatting a conditional format applies, written as a named cell
/// style in `styles.xml`.
#[derive(Debug, Clone, Default, PartialEq)]
pub struct FormatStyle {
    /// `#RRGGBB` background.
    pub background: Option<String>,
    /// `#RRGGBB` text color.
    pub color: Option<String>,
    /// Bold.
    pub bold: Option<bool>,
    /// Italic.
    pub italic: Option<bool>,
    /// Underlined.
    pub underline: Option<bool>,
    /// Struck through.
    pub strike: Option<bool>,
    /// Font size in points.
    pub size_pt: Option<f64>,
    /// Font family.
    pub font: Option<String>,
}

impl FormatStyle {
    /// Whether the style sets nothing.
    #[must_use]
    pub fn is_empty(&self) -> bool {
        *self == Self::default()
    }
}

/// A shape or picture frame to write.
#[derive(Debug, Clone, PartialEq)]
pub struct DrawingSpec {
    /// `draw:name`.
    pub name: String,
    /// `svg:desc`.
    pub description: Option<String>,
    /// `svg:title`.
    pub title: Option<String>,
    /// `svg:x`, `svg:y`, `svg:width`, `svg:height` in centimetres.
    pub frame: [f64; 4],
    /// The cell the drawing ends in (`table:end-cell-address`).
    pub end_cell: Option<(u32, u32)>,
    /// A shape's preset (`draw:type`); `None` for a picture.
    pub geometry: Option<String>,
    /// A shape's text.
    pub text: Option<String>,
    /// A shape's fill: `None` keeps the default, `Some(None)` no fill.
    pub fill: Option<Option<String>>,
    /// A shape's stroke color and width (`0.035cm`): `Some(None)` none.
    pub line: Option<Option<(String, String)>>,
    /// A picture's package path (`Pictures/…`).
    pub image: Option<String>,
}

/// Changes to a drawing; `None` keeps a value.
#[derive(Debug, Clone, Default, PartialEq)]
pub struct DrawingChange {
    /// A new frame (centimetres).
    pub frame: Option<[f64; 4]>,
    /// A new end cell.
    pub end_cell: Option<Option<(u32, u32)>>,
    /// A new name.
    pub name: Option<String>,
    /// A new alternative text (`Some(None)` removes it).
    pub description: Option<Option<String>>,
}

// ---------------------------------------------------------------------------
// Addresses

/// The zero-based column of letters (`A` = 0).
fn column_of(letters: &str) -> Option<u32> {
    let mut column = 0u32;
    for byte in letters.bytes() {
        if !byte.is_ascii_alphabetic() {
            return None;
        }
        column = column
            .checked_mul(26)?
            .checked_add(u32::from(byte.to_ascii_uppercase() - b'A') + 1)?;
    }
    column.checked_sub(1).filter(|column| *column < MAX_COLUMNS)
}

/// A cell `A1` (dollar signs ignored) as zero-based `(row, column)`.
fn cell_of(text: &str) -> Option<(u32, u32)> {
    let text = text.replace('$', "");
    let split = text.find(|char: char| char.is_ascii_digit())?;
    let (letters, digits) = text.split_at(split);
    let column = column_of(letters)?;
    let row: u32 = digits.parse().ok()?;
    let row = row.checked_sub(1).filter(|row| *row < MAX_ROWS)?;
    Some((row, column))
}

/// The cell or rectangle of an ODF address (`Sheet1.A1`, `$Sheet1.$A$1:.$B$2`,
/// `'My Sheet'.A1:'My Sheet'.C9`): its sheet and zero-based rectangle.
#[must_use]
pub fn parse_address(address: &str) -> Option<(Option<String>, (u32, u32, u32, u32))> {
    let parts = split_unquoted(address.trim(), ':');
    let first = parts.first()?;
    let (sheet, start) = address_cell(first)?;
    let end = match parts.get(1) {
        Some(part) => address_cell(part)?.1,
        None => start,
    };
    Some((
        sheet,
        (
            start.0.min(end.0),
            start.1.min(end.1),
            start.0.max(end.0),
            start.1.max(end.1),
        ),
    ))
}

fn split_unquoted(text: &str, separator: char) -> Vec<String> {
    let mut out = Vec::new();
    let mut current = String::new();
    let mut quoted = false;
    for char in text.chars() {
        if char == '\'' {
            quoted = !quoted;
        }
        if char == separator && !quoted {
            out.push(std::mem::take(&mut current));
        } else {
            current.push(char);
        }
    }
    out.push(current);
    out
}

fn address_cell(part: &str) -> Option<(Option<String>, (u32, u32))> {
    let part = part.trim();
    let (sheet, cell) = match part.rfind('.') {
        Some(dot) => (Some(&part[..dot]), &part[dot + 1..]),
        None => (None, part),
    };
    let sheet = sheet
        .map(|sheet| sheet.trim_start_matches('$'))
        .filter(|sheet| !sheet.is_empty())
        .map(|sheet| {
            sheet
                .strip_prefix('\'')
                .and_then(|sheet| sheet.strip_suffix('\''))
                .map_or_else(|| sheet.to_owned(), |sheet| sheet.replace("''", "'"))
        });
    Some((sheet, cell_of(cell)?))
}

/// The ODF name of a sheet in an address (quoted when needed).
fn quoted_sheet(sheet: &str) -> String {
    if !sheet.is_empty()
        && sheet
            .chars()
            .all(|char| char.is_alphanumeric() || char == '_')
    {
        sheet.to_owned()
    } else {
        format!("'{}'", sheet.replace('\'', "''"))
    }
}

/// The ODF address of a rectangle on a sheet (`Sheet1.A1:Sheet1.C9`).
#[must_use]
pub fn address(
    sheet: &str,
    (first_row, first_column, last_row, last_column): (u32, u32, u32, u32),
) -> String {
    let sheet = quoted_sheet(sheet);
    let start = format!("{sheet}.{}{}", column_letters(first_column), first_row + 1);
    if (first_row, first_column) == (last_row, last_column) {
        return start;
    }
    format!(
        "{start}:{sheet}.{}{}",
        column_letters(last_column),
        last_row + 1
    )
}

// ---------------------------------------------------------------------------
// The sheet grid

/// One row run: its span, first logical row and repeat count.
#[derive(Debug, Clone, Copy)]
pub(super) struct RowRun {
    pub(super) span: usize,
    first: u32,
    repeat: u32,
}

/// One cell run of a row.
type CellRun = RowRun;

fn repeat_of(xml: &str, spans: &[Span], index: usize, name: &str) -> Result<u32> {
    Ok(match attributes::field(xml, spans, index, name)? {
        Some(value) => value
            .trim()
            .parse::<u32>()
            .ok()
            .filter(|value| *value > 0)
            .ok_or_else(|| invalid_error("ODS repeat count is invalid"))?,
        None => 1,
    })
}

/// The row runs of a table, through row groups and header rows.
pub(super) fn row_runs(xml: &str, spans: &[Span], table: usize) -> Result<Vec<RowRun>> {
    line_runs(xml, spans, table, true)
}

fn column_runs(xml: &str, spans: &[Span], table: usize) -> Result<Vec<RowRun>> {
    line_runs(xml, spans, table, false)
}

fn line_runs(xml: &str, spans: &[Span], table: usize, rows: bool) -> Result<Vec<RowRun>> {
    let mut out = Vec::new();
    let mut first = 0u32;
    let mut walk = crate::worksheet::lines::Lines::new(table, rows);
    let key = if rows {
        "table:number-rows-repeated"
    } else {
        "table:number-columns-repeated"
    };
    for (index, span) in spans.iter().enumerate().skip(table + 1) {
        if span.start >= spans[table].end {
            break;
        }
        if span.namespace.as_deref() == Some(TABLE)
            && walk.visit(span.parent, index, span.local.as_bytes())
        {
            let repeat = repeat_of(xml, spans, index, key)?;
            out.push(RowRun {
                span: index,
                first,
                repeat,
            });
            first = first.saturating_add(repeat);
        }
    }
    Ok(out)
}

/// Remove empty containers along with their last line, keeping sibling
/// markup and enclosing groups that still have other children.
pub(super) fn physical_line(
    xml: &str,
    spans: &[Span],
    table: usize,
    position: usize,
    rows: bool,
) -> Result<Range<usize>> {
    let (axis, count) = if rows {
        ("row", "number-rows-repeated")
    } else {
        ("column", "number-columns-repeated")
    };
    let runs = line_runs(xml, spans, table, rows)?;
    let index = runs
        .get(position)
        .ok_or_else(|| invalid_error(format!("ODS physical {axis} position is out of bounds")))?
        .span;
    if super::resolved_attribute(xml, spans, index, TABLE, count)?.is_some_and(|value| value != "1")
    {
        return invalid(format!("ODS {axis} removal refuses repeated physical runs"));
    }
    let mut outer = &spans[index];
    while let Some(p) = outer.parent.filter(|p| *p != table) {
        let wrap = &spans[p];
        if !xml[wrap.tag_end..outer.start].trim().is_empty()
            || !xml[outer.end..wrap.close_start].trim().is_empty()
        {
            break;
        }
        outer = wrap;
    }
    Ok(outer.start..outer.end)
}

/// The cell runs of a row (covered cells included).
fn cell_runs(xml: &str, spans: &[Span], row: usize) -> Result<Vec<CellRun>> {
    let mut out = Vec::new();
    let mut next = 0u32;
    for (index, span) in spans.iter().enumerate().skip(row + 1) {
        if span.start >= spans[row].end {
            break;
        }
        if span.parent != Some(row)
            || span.namespace.as_deref() != Some(TABLE)
            || !matches!(span.local.as_str(), "table-cell" | "covered-table-cell")
        {
            continue;
        }
        let repeat = repeat_of(xml, spans, index, "table:number-columns-repeated")?;
        out.push(CellRun {
            span: index,
            first: next,
            repeat,
        });
        next = next.saturating_add(repeat);
    }
    Ok(out)
}

/// The logical cell of every table-cell span of a table.
fn cell_positions(xml: &str, spans: &[Span], table: usize) -> Result<BTreeMap<usize, (u32, u32)>> {
    let mut out = BTreeMap::new();
    for run in row_runs(xml, spans, table)? {
        for cell in cell_runs(xml, spans, run.span)? {
            out.insert(cell.span, (run.first, cell.first));
        }
    }
    Ok(out)
}

// ---------------------------------------------------------------------------
// Reading

fn text_of(xml: &str, spans: &[Span], index: usize, budget: &mut usize) -> Result<String> {
    let span = &spans[index];
    let mut out = String::new();
    runs::inline_text(xml, spans, span.tag_end..span.close_start, budget, &mut out)?;
    Ok(out)
}

fn unescape(text: &str) -> String {
    text.replace("&lt;", "<")
        .replace("&gt;", ">")
        .replace("&quot;", "\"")
        .replace("&apos;", "'")
        .replace("&amp;", "&")
}

/// Convert an ODF length with a unit suffix to centimetres.
pub fn length_cm(value: &str) -> Option<f64> {
    let value = value.trim();
    let split = value.find(|char: char| char.is_ascii_alphabetic())?;
    let (number, unit) = value.split_at(split);
    let number: f64 = number.trim().parse().ok()?;
    Some(match unit {
        "cm" => number,
        "mm" => number / 10.0,
        "in" | "inch" => number * 2.54,
        "pt" => number * 2.54 / 72.0,
        "pc" => number * 2.54 / 6.0,
        "px" => number * 2.54 / 96.0,
        _ => return None,
    })
}

/// The automatic or common styles of `family` by name: their property
/// element attributes.
fn style_properties(
    xml: &str,
    spans: &[Span],
    family: &str,
    properties: &str,
) -> BTreeMap<String, String> {
    let mut out = BTreeMap::new();
    for (index, span) in spans.iter().enumerate() {
        if !is_element(span, STYLE, "style") {
            continue;
        }
        if attribute(xml, span, b"style:family")
            .ok()
            .flatten()
            .as_deref()
            != Some(family)
        {
            continue;
        }
        let Some(name) = attribute(xml, span, b"style:name").ok().flatten() else {
            continue;
        };
        let tags: String = drawing::direct(spans, index, STYLE, properties)
            .into_iter()
            .filter_map(|child| xml.get(spans[child].start..spans[child].tag_end))
            .collect();
        out.insert(name, tags);
    }
    out
}

fn attr_in(tag: &str, name: &str) -> Option<String> {
    let needle = format!(" {name}=\"");
    let start = tag.find(&needle)? + needle.len();
    let end = tag[start..].find('"')? + start;
    Some(unescape(&tag[start..end]))
}

/// Every feature of the sheet `sheet` of a `content.xml`.
///
/// # Errors
///
/// Returns an error when the sheet does not exist or the XML is malformed.
pub fn read(content_xml: &str, sheet: &str) -> Result<Features> {
    let spans = scan(content_xml)?;
    read_spans(
        content_xml,
        &spans,
        sheet,
        &mut Vec::new(),
        content_xml.contains(":map") && map_namespaces(content_xml, None),
    )
}

fn read_spans(
    xml: &str,
    spans: &[Span],
    sheet: &str,
    drawings: &mut Vec<(usize, drawing::Role)>,
    import_maps: bool,
) -> Result<Features> {
    let table = select_sheet(xml, spans, sheet)?;
    let mut out = Features::default();
    let positions = cell_positions(xml, spans, table)?;
    let mut graphics = None;
    for drawing::Location {
        span: index,
        kind,
        cell,
        role,
    } in drawing::locations(xml, spans, table, &positions)
    {
        drawings.push((index, role));
        out.drawings
            .push(drawing(xml, spans, index, kind, cell, &mut graphics)?);
    }
    // Conditional formats.
    for container in children(spans, table, CALCEXT, "conditional-formats") {
        for format in children(spans, container, CALCEXT, "conditional-format") {
            out.formats.push(parse_format(xml, spans, format)?);
        }
    }
    if out.formats.is_empty() && import_maps {
        out.formats = maps::imported(xml, spans, table, sheet, None)?;
    }
    // Validations bound in this sheet.
    let mut bound: BTreeMap<String, Vec<(u32, u32, u32)>> = BTreeMap::new();
    for run in row_runs(xml, spans, table)? {
        for cell in cell_runs(xml, spans, run.span)? {
            if let Some(name) =
                attributes::field(xml, spans, cell.span, "table:content-validation-name")?
            {
                let last_column = cell.first + cell.repeat - 1;
                for row in run.first..run.first.saturating_add(run.repeat).min(MAX_ROWS) {
                    bound
                        .entry(name.clone())
                        .or_default()
                        .push((row, cell.first, last_column));
                }
            }
        }
    }
    if !bound.is_empty() {
        for container in descendants_of(spans, OFFICE, "spreadsheet", TABLE, "content-validations")
        {
            for definition in children(spans, container, TABLE, "content-validation") {
                let Some(name) = attribute(xml, &spans[definition], b"table:name")? else {
                    continue;
                };
                if let Some(cells) = bound.get(&name) {
                    out.validations.push(validation(
                        xml,
                        spans,
                        definition,
                        name.clone(),
                        rectangles(cells),
                    )?);
                }
            }
        }
    }
    // The auto-filter: a database range with filter buttons on this sheet.
    for container in descendants_of(spans, OFFICE, "spreadsheet", TABLE, "database-ranges") {
        for range in children(spans, container, TABLE, "database-range") {
            let span = &spans[range];
            if !matches!(
                attribute(xml, span, b"table:display-filter-buttons")?.as_deref(),
                Some("true" | "1")
            ) {
                continue;
            }
            let Some(target) = attribute(xml, span, b"table:target-range-address")? else {
                continue;
            };
            let Some((Some(owner), rect)) = parse_address(&target) else {
                continue;
            };
            if owner == sheet {
                out.auto_filter = Some(AutoFilter {
                    name: attribute(xml, span, b"table:name")?.unwrap_or_default(),
                    range: rect,
                });
            }
        }
    }
    // Page breaks from row and column styles.
    let row_styles = style_properties(xml, spans, "table-row", "table-row-properties");
    let column_styles = style_properties(xml, spans, "table-column", "table-column-properties");
    let breaks = |styles: &BTreeMap<String, String>, name: Option<String>| {
        name.and_then(|name| styles.get(&name).cloned())
            .is_some_and(|tag| attr_in(&tag, "fo:break-before").as_deref() == Some("page"))
    };
    for run in row_runs(xml, spans, table)? {
        if breaks(
            &row_styles,
            attribute(xml, &spans[run.span], b"table:style-name")?,
        ) {
            out.row_breaks
                .extend(run.first..run.first.saturating_add(run.repeat.min(1_024)));
        }
    }
    for run in column_runs(xml, spans, table)? {
        if breaks(
            &column_styles,
            attribute(xml, &spans[run.span], b"table:style-name")?,
        ) {
            out.column_breaks
                .extend(run.first..run.first.saturating_add(run.repeat.min(1_024)));
        }
    }
    Ok(out)
}

fn descendants_of(
    spans: &[Span],
    namespace: &str,
    local: &str,
    child_namespace: &str,
    child_local: &str,
) -> Vec<usize> {
    spans
        .iter()
        .enumerate()
        .filter(|(_, span)| is_element(span, namespace, local))
        .flat_map(|(index, _)| children(spans, index, child_namespace, child_local))
        .collect()
}

/// Rectangles covering `cells` (row, first column, last column): equal
/// column spans on consecutive rows merge.
fn rectangles(cells: &[(u32, u32, u32)]) -> Vec<(u32, u32, u32, u32)> {
    let mut sorted = cells.to_vec();
    sorted.sort_unstable();
    // Merge horizontally adjacent runs of one row.
    let mut rows: Vec<(u32, u32, u32)> = Vec::new();
    for (row, first, last) in sorted {
        match rows.last_mut() {
            Some(held) if held.0 == row && held.2 + 1 == first => held.2 = last,
            _ => rows.push((row, first, last)),
        }
    }
    let mut out: Vec<(u32, u32, u32, u32)> = Vec::new();
    for (row, first, last) in rows {
        if let Some(open) = out
            .iter_mut()
            .find(|rect| rect.1 == first && rect.3 == last && rect.2 + 1 == row)
        {
            open.2 = row;
        } else {
            out.push((row, first, row, last));
        }
    }
    out.sort_unstable();
    out
}

fn child_text(
    xml: &str,
    spans: &[Span],
    parent: usize,
    namespace: &str,
    local: &str,
) -> Result<Option<String>> {
    let mut budget = crate::worksheet::validation::MAX_TEXT_BYTES;
    Ok(drawing::direct(spans, parent, namespace, local)
        .first()
        .map(|child| text_of(xml, spans, *child, &mut budget))
        .transpose()?
        .filter(|text| !text.is_empty()))
}

#[inline(never)]
fn drawing(
    xml: &str,
    spans: &[Span],
    index: usize,
    kind: DrawingKind,
    cell: Option<(u32, u32)>,
    graphics: &mut Option<BTreeMap<String, String>>,
) -> Result<Drawing> {
    let span = &spans[index];
    // Read the frame tag once. Its name, style, end cell and geometry
    // would otherwise each open another XML reader on the same bytes.
    let (_, attributes, _) = tag_parts(&xml[span.start..span.tag_end])?;
    let field = |key: &str| {
        attributes
            .iter()
            .find(|(k, _)| k == key)
            .map(|(_, v)| v.as_str())
    };
    let end_cell = field("table:end-cell-address")
        .and_then(parse_address)
        .map(|(_, rect)| (rect.0, rect.1));
    let image = drawing::direct(spans, index, DRAW, "image")
        .first()
        .and_then(|image| attribute(xml, &spans[*image], b"xlink:href").ok().flatten());
    let geometry = match span.local.as_str() {
        "custom-shape" => drawing::direct(spans, index, DRAW, "enhanced-geometry")
            .first()
            .and_then(|geometry| {
                attribute(xml, &spans[*geometry], b"draw:type")
                    .ok()
                    .flatten()
            }),
        "rect" => Some("rectangle".to_owned()),
        "ellipse" => Some("ellipse".to_owned()),
        _ => None,
    };
    let text = if kind == DrawingKind::Shape {
        let mut budget = crate::worksheet::validation::MAX_TEXT_BYTES;
        let paragraphs = drawing::direct(spans, index, TEXT, "p")
            .into_iter()
            .map(|p| text_of(xml, spans, p, &mut budget))
            .collect::<Result<Vec<_>>>()?;
        (!paragraphs.is_empty()).then(|| paragraphs.join("\n"))
    } else {
        None
    };
    let mut fill = None;
    let mut line = None;
    if kind == DrawingKind::Shape
        && let Some(name) = field("draw:style-name")
        && let Some(tag) = graphics
            .get_or_insert_with(|| style_properties(xml, spans, "graphic", "graphic-properties"))
            .get(name)
    {
        fill = match attr_in(tag, "draw:fill").as_deref() {
            Some("none") => Some(None),
            Some("solid") => attr_in(tag, "draw:fill-color").map(Some),
            _ => None,
        };
        line = match attr_in(tag, "draw:stroke").as_deref() {
            Some("none") => Some(None),
            Some(_) => attr_in(tag, "svg:stroke-color")
                .map(|color| Some((color, attr_in(tag, "svg:stroke-width")))),
            None => None,
        };
    }
    Ok(Drawing {
        kind,
        name: field("draw:name").map(str::to_owned),
        title: child_text(xml, spans, index, SVG, "title")?,
        description: child_text(xml, spans, index, SVG, "desc")?,
        cell,
        end_cell,
        frame: ["svg:x", "svg:y", "svg:width", "svg:height"].map(|k| field(k).and_then(length_cm)),
        image,
        geometry,
        text,
        fill,
        line,
    })
}

// Conditional styles and thresholds read several attributes of each tag.
// Decode it once and move each requested value into the rule.
struct RuleFields(Vec<(String, String)>);

impl RuleFields {
    #[inline(never)]
    fn read(xml: &str, span: &Span) -> Result<Self> {
        Ok(Self(tag_parts(&xml[span.start..span.tag_end])?.1))
    }

    #[inline(never)]
    fn take(&mut self, key: &str) -> Option<String> {
        let at = self.0.iter().position(|(name, _)| name == key)?;
        Some(self.0.swap_remove(at).1)
    }

    #[inline(never)]
    fn flag(&mut self, key: &str) -> Option<bool> {
        self.take(key).map(|value| value == "true")
    }

    #[inline(never)]
    fn threshold(&mut self) -> Result<(cf::EntryType, String)> {
        let kind = cf::EntryType::parse(&self.take("calcext:type").unwrap_or_default())?;
        Ok((kind, self.take("calcext:value").unwrap_or_default()))
    }
}

/// Parse one `calcext:conditional-format`.
#[cold]
fn parse_format(xml: &str, spans: &[Span], index: usize) -> Result<Format> {
    let span = &spans[index];
    let ranges = attribute(xml, span, b"calcext:target-range-address")?.unwrap_or_default();
    let mut format = Format {
        target_range_addresses: split_unquoted(&ranges, ' ')
            .into_iter()
            .filter(|range| !range.is_empty())
            .collect(),
        rules: Vec::new(),
    };
    for (child, rule) in spans.iter().enumerate().skip(index + 1) {
        if rule.start >= span.end {
            break;
        }
        if rule.parent != Some(index) || rule.namespace.as_deref() != Some(CALCEXT) {
            continue;
        }
        let mut fields = RuleFields::read(xml, rule)?;
        let parsed = match rule.local.as_str() {
            "condition" => cf::Rule::Condition(cf::Condition {
                condition: fields.take("calcext:value").unwrap_or_default(),
                apply_style_name: fields.take("calcext:apply-style-name").unwrap_or_default(),
                base_cell_address: fields.take("calcext:base-cell-address"),
            }),
            "color-scale" => {
                let mut entries = Vec::new();
                for entry in children(spans, child, CALCEXT, "color-scale-entry") {
                    let mut entry = RuleFields::read(xml, &spans[entry])?;
                    let (entry_type, value) = entry.threshold()?;
                    entries.push(cf::ColorScaleEntry {
                        entry_type,
                        value,
                        color: entry.take("calcext:color").unwrap_or_default(),
                    });
                }
                cf::Rule::ColorScale(cf::ColorScale { entries })
            },
            "data-bar" => {
                let mut entries = Vec::new();
                for entry in children(spans, child, CALCEXT, "formatting-entry") {
                    let mut entry = RuleFields::read(xml, &spans[entry])?;
                    let (entry_type, value) = entry.threshold()?;
                    entries.push(cf::DataBarEntry { entry_type, value });
                }
                cf::Rule::DataBar(cf::DataBar {
                    positive_color: fields.take("calcext:positive-color"),
                    negative_color: fields.take("calcext:negative-color"),
                    gradient: fields.flag("calcext:gradient"),
                    axis_position: fields
                        .take("calcext:axis-position")
                        .map(|position| cf::DataBarAxisPosition::parse(&position))
                        .transpose()?,
                    show_value: fields.flag("calcext:show-value"),
                    axis_color: fields.take("calcext:axis-color"),
                    min_length: fields.take("calcext:min-length"),
                    max_length: fields.take("calcext:max-length"),
                    entries,
                })
            },
            "icon-set" => {
                let mut entries = Vec::new();
                for entry in children(spans, child, CALCEXT, "formatting-entry") {
                    let mut entry = RuleFields::read(xml, &spans[entry])?;
                    let (entry_type, value) = entry.threshold()?;
                    entries.push(cf::IconSetEntry {
                        entry_type,
                        value,
                        greater_equal: entry.flag("calcext:greater-equal"),
                    });
                }
                cf::Rule::IconSet(cf::IconSet {
                    icon_set_type: cf::IconSetType::parse(
                        &fields.take("calcext:icon-set-type").unwrap_or_default(),
                    )?,
                    show_value: fields.flag("calcext:show-value"),
                    custom: fields.flag("calcext:custom"),
                    custom_icons: Vec::new(),
                    entries,
                })
            },
            "date-is" => cf::Rule::DateIs(cf::DateIs {
                date: cf::DateType::parse(&fields.take("calcext:date").unwrap_or_default())?,
                style: fields.take("calcext:style").unwrap_or_default(),
            }),
            _ => continue,
        };
        format.rules.push(parsed);
    }
    Ok(format)
}

fn validation(
    xml: &str,
    spans: &[Span],
    index: usize,
    name: String,
    ranges: Vec<(u32, u32, u32, u32)>,
) -> Result<Validation> {
    let span = &spans[index];
    let message = |local: &str| children(spans, index, TABLE, local).first().copied();
    let help = message("help-message")
        .map(|help| -> Result<_> {
            let help_span = &spans[help];
            Ok((
                attribute(xml, help_span, b"table:title")?,
                child_text(xml, spans, help, TEXT, "p")?,
                attribute(xml, help_span, b"table:display")?.as_deref() != Some("false"),
            ))
        })
        .transpose()?;
    let error = message("error-message")
        .map(|error| -> Result<_> {
            let error_span = &spans[error];
            Ok((
                attribute(xml, error_span, b"table:message-type")?
                    .unwrap_or_else(|| "stop".to_owned()),
                attribute(xml, error_span, b"table:title")?,
                child_text(xml, spans, error, TEXT, "p")?,
                attribute(xml, error_span, b"table:display")?.as_deref() != Some("false"),
            ))
        })
        .transpose()?;
    Ok(Validation {
        name,
        condition: attribute(xml, span, b"table:condition")?.unwrap_or_default(),
        ranges,
        allow_empty: attribute(xml, span, b"table:allow-empty-cell")?.as_deref() != Some("false"),
        display_list: attribute(xml, span, b"table:display-list")?.as_deref() != Some("none"),
        help,
        error,
    })
}

// ---------------------------------------------------------------------------
// Editing helpers

/// One staged replacement of `content.xml` (or `styles.xml`) bytes.
type Splice = (Range<usize>, Vec<u8>);

/// Whether a replacement is exactly one non-empty start tag (a lexical
/// attribute edit of an element whose body stays in place).
fn is_start_tag(bytes: &[u8]) -> bool {
    bytes.first() == Some(&b'<')
        && bytes.get(1) != Some(&b'/')
        && bytes.ends_with(b">")
        && !bytes.ends_with(b"/>")
        && bytes.iter().filter(|byte| **byte == b'<').count() == 1
}

fn sort_edits(edits: &mut [Splice]) {
    edits.sort_by_key(|(range, _)| (range.start, range.end));
}

/// Apply splices to one XML part of a package in one publication.
fn splice_part(
    source: &[u8],
    path: &str,
    mut edits: Vec<Splice>,
    max_output: usize,
) -> Result<Vec<u8>> {
    if edits.is_empty() {
        return Ok(source.to_vec());
    }
    sort_edits(&mut edits);
    for pair in edits.windows(2) {
        if pair[0].0.end > pair[1].0.start {
            return invalid("ODS feature splices overlap");
        }
    }
    let package = Archive::from_bytes(source.to_vec())?;
    let part = XmlSourcePart::load(package.package(), path)?;
    let publication = publication(&part, edits)?;
    rebuild_package_with_xml_splices(package.package(), vec![publication], max_output)
}

fn publication(part: &XmlSourcePart, edits: Vec<Splice>) -> Result<XmlSplicePublication> {
    let mut publication = XmlSplicePublication::new(part.clone());
    for (range, replacement) in edits {
        let expected = part
            .bytes()
            .get(range.clone())
            .ok_or_else(|| invalid_error("ODS feature splice range is invalid"))?;
        if expected == replacement.as_slice() {
            continue;
        }
        let tag_edit = is_start_tag(&replacement) && is_start_tag(expected);
        let proof = part.checked_range(range, expected)?;
        let fragment = if replacement.is_empty() {
            AuthoredXmlFragment::deletion()
        } else if tag_edit {
            AuthoredXmlFragment::start_tag(replacement)?
        } else {
            AuthoredXmlFragment::markup(replacement)?
        };
        publication.replace(proof, fragment)?;
    }
    Ok(publication)
}

fn content(source: &[u8]) -> Result<(String, Vec<Span>)> {
    let package = Archive::from_bytes(source.to_vec())?;
    let xml = package.content_xml().to_string();
    let spans = scan(&xml)?;
    Ok((xml, spans))
}

fn part_xml(source: &[u8], path: &str) -> Result<Option<String>> {
    let package = Archive::from_bytes(source.to_vec())?;
    Ok(XmlSourcePart::load(package.package(), path)
        .ok()
        .map(|part| String::from_utf8_lossy(part.bytes()).into_owned()))
}

/// Read declarations on the first element only. This also works on a
/// single style opening tag, independently of the document preamble.
fn root_namespace_declared(xml: &str, prefix: &str) -> bool {
    let mut reader = quick_xml::Reader::from_str(xml);
    loop {
        match reader.read_event() {
            Ok(Event::Start(tag) | Event::Empty(tag)) => {
                return tag
                    .attributes()
                    .with_checks(false)
                    .flatten()
                    .any(|a| a.key.as_ref().strip_prefix(b"xmlns:") == Some(prefix.as_bytes()));
            },
            Ok(Event::Eof) | Err(_) => return false,
            _ => {},
        }
    }
}

/// Bind `prefix` on the first element of `markup` when the content root
/// does not bind it.
fn bind(markup: String, xml: &str, prefix: &str, namespace: &str) -> String {
    if root_namespace_declared(xml, prefix) {
        return markup;
    }
    bind_local(markup, prefix, namespace)
}

// A new drawing can be inserted below a producer's local rebinding.
fn bind_local(markup: String, prefix: &str, namespace: &str) -> String {
    let Some(space) = markup.find([' ', '>', '/']) else {
        return markup;
    };
    format!(
        "{} xmlns:{prefix}=\"{namespace}\"{}",
        &markup[..space],
        &markup[space..]
    )
}

/// A start tag's qualified name, attributes (decoded) and whether it is
/// self-closing.
fn tag_parts(tag: &str) -> Result<(String, Vec<(String, String)>, bool)> {
    let mut reader = quick_xml::Reader::from_str(tag);
    let event = reader
        .read_event()
        .map_err(|error| invalid_error(format!("invalid ODS start tag: {error}")))?;
    let (element, empty) = match event {
        Event::Start(element) => (element, false),
        Event::Empty(element) => (element, true),
        _ => return invalid("ODS element start tag is missing"),
    };
    let name = String::from_utf8_lossy(element.name().as_ref()).into_owned();
    let mut attributes = Vec::new();
    for candidate in element.attributes().with_checks(true) {
        let candidate =
            candidate.map_err(|error| invalid_error(format!("invalid ODS attribute: {error}")))?;
        let value = candidate
            .decoded_and_normalized_value(quick_xml::XmlVersion::Explicit1_0, reader.decoder())
            .map_err(|error| invalid_error(format!("invalid ODS attribute value: {error}")))?;
        attributes.push((
            String::from_utf8_lossy(candidate.key.as_ref()).into_owned(),
            value.into_owned(),
        ));
    }
    Ok((name, attributes, empty))
}

fn render_tag(name: &str, attributes: &[(String, String)], empty: bool) -> String {
    let mut out = format!("<{name}");
    for (key, value) in attributes {
        cf::write_attribute(&mut out, key, value);
    }
    out.push_str(if empty { "/>" } else { ">" });
    out
}

/// A start tag with `name` set to `value` (or removed), rendered compactly.
pub(crate) fn set_attr(tag: &str, name: &str, value: Option<&str>) -> Result<String> {
    let (qname, mut attributes, empty) = tag_parts(tag)?;
    let position = attributes.iter().position(|(key, _)| key == name);
    match (position, value) {
        (Some(at), Some(value)) => attributes[at].1 = value.to_owned(),
        (Some(at), None) => {
            attributes.remove(at);
        },
        (None, Some(value)) => attributes.push((name.to_owned(), value.to_owned())),
        (None, None) => {},
    }
    Ok(render_tag(&qname, &attributes, empty))
}

// ---------------------------------------------------------------------------
// Conditional formats

/// The named cell style a conditional format applies, created in
/// `styles.xml` when it differs from every existing one this editor wrote.
#[cold]
fn put_format_style(
    source: &[u8],
    format: &Format,
    style: &FormatStyle,
    project: bool,
    max_output: usize,
) -> Result<(Vec<u8>, String)> {
    if style.is_empty() && (!project || format.conditions().next().is_none()) {
        return Ok((source.to_vec(), "Default".to_owned()));
    }
    let source_styles = part_xml(source, "styles.xml")?;
    if !project && source_styles.is_none() {
        return Err(Error::Refused(litchi_core::edit::Refusal::new(
            litchi_core::edit::RefusalKind::UnsupportedOperation,
            "ods.advanced.sheet_features",
            "an ODS package without styles.xml takes no conditional-format style (authoring styles.xml is not supported yet)",
        )));
    }
    let styles = source_styles.as_deref().unwrap_or_default();
    let spans = source_styles
        .as_deref()
        .map(scan)
        .transpose()?
        .unwrap_or_default();
    let office_styles = spans.iter().position(|s| is_element(s, OFFICE, "styles"));
    let mut properties = String::new();
    if let Some(color) = &style.background {
        properties.push_str("<style:table-cell-properties");
        cf::write_attribute(&mut properties, "fo:background-color", color);
        properties.push_str("/>");
    }
    let mut text = String::new();
    if let Some(color) = &style.color {
        cf::write_attribute(&mut text, "fo:color", color);
    }
    for (flag, key, on, off) in [
        (style.bold, "fo:font-weight", "bold", "normal"),
        (style.italic, "fo:font-style", "italic", "normal"),
        (
            style.underline,
            "style:text-underline-style",
            "solid",
            "none",
        ),
        (
            style.strike,
            "style:text-line-through-style",
            "solid",
            "none",
        ),
    ] {
        if let Some(value) = flag {
            cf::write_attribute(&mut text, key, if value { on } else { off });
        }
    }
    if let Some(size) = style.size_pt {
        if !size.is_finite() || size <= 0.0 || size > 1_638.0 {
            return invalid("ODS conditional font size is out of range");
        }
        cf::write_attribute(&mut text, "fo:font-size", &format!("{size}pt"));
    }
    if let Some(font) = &style.font {
        cf::write_attribute(&mut text, "style:font-name", font);
        cf::write_attribute(&mut text, "fo:font-family", font);
    }
    if !text.is_empty() {
        properties.push_str("<style:text-properties");
        properties.push_str(&text);
        properties.push_str("/>");
    }
    let mut template = String::new();
    super::write_style_open(&mut template, "", "table-cell", Some("Default"), None)?;
    template.push_str(&properties);
    template.push_str("</style:style>");
    let aliases = BTreeMap::new();
    let wanted = maps::meaning(&template, &aliases)?;
    // Reuse an equal style this editor wrote.
    let mut highest = 0u32;
    for index in office_styles.map_or_else(Vec::new, |i| children(&spans, i, STYLE, "style")) {
        let Some(name) = attribute(styles, &spans[index], b"style:name")? else {
            continue;
        };
        if style.is_empty()
            && name == "Default"
            && attribute(styles, &spans[index], b"style:family")?.as_deref() == Some("table-cell")
        {
            return Ok((source.to_vec(), name));
        }
        // Calc uses an encoded style:name and the old display name in
        // calcext. A newly assigned display name must not alias either.
        if project
            && let Some(n) = attribute(styles, &spans[index], b"style:display-name")?
                .as_deref()
                .and_then(|s| s.strip_prefix(LITCHI_CF_STYLE))
                .and_then(|s| s.parse::<u32>().ok())
        {
            highest = highest.max(n);
        }
        if let Some(number) = name
            .strip_prefix(LITCHI_CF_STYLE)
            .and_then(|number| number.parse::<u32>().ok())
        {
            highest = highest.max(number);
            let span = &spans[index];
            if attribute(styles, span, b"style:family")?.as_deref() == Some("table-cell")
                && maps::meaning(&styles[span.start..span.end], &aliases)? == wanted
            {
                return Ok((source.to_vec(), name));
            }
        }
    }
    let name = format!("{LITCHI_CF_STYLE}{}", u64::from(highest) + 1);
    let markup = super::replace_attribute_value(&template, "style:name", &name)?;
    if source_styles.is_none() {
        use litchi_odf_common::package::{Addition, rebuild_package};
        let package = Archive::from_bytes(source.to_vec())?;
        let xml = format!(
            r#"<office:document-styles xmlns:office="{OFFICE}" office:version="1.3"><office:styles>{markup}</office:styles></office:document-styles>"#
        );
        let part = Addition {
            path: "styles.xml".into(),
            bytes: xml.into_bytes(),
            media_type: "text/xml".into(),
        };
        let bytes = rebuild_package(
            package.package(),
            package.content_xml(),
            vec![part],
            Vec::new(),
            Vec::<String>::new(),
            Vec::<String>::new(),
        )?;
        return Ok((bytes, name));
    }
    let office_styles =
        office_styles.ok_or_else(|| invalid_error("ODS styles.xml has no office:styles"))?;
    let owner = &spans[office_styles];
    let edit = insert_child(
        styles,
        project.then_some(owner),
        owner.close_start,
        markup,
        max_output,
    )?;
    let bytes = splice_part(source, "styles.xml", vec![edit], max_output)?;
    Ok((bytes, name))
}

/// The named cell styles of a package's `styles.xml`, as the formatting a
/// conditional format applies.
///
/// # Errors
///
/// Returns an error when the package or its `styles.xml` is malformed.
#[cold]
pub fn format_styles(package: &[u8]) -> Result<BTreeMap<String, FormatStyle>> {
    let archive = Archive::from_bytes(package.to_vec())?;
    let styles = archive.styles_xml();
    read_format_styles(styles, map_namespaces(archive.content_xml(), styles))
}

/// Use the same namespace decision for style lookup and map projection.
///
/// # Errors
/// Returns an error if the named style part is malformed.
#[cold]
pub fn read_format_styles(
    styles: Option<&str>,
    project: bool,
) -> Result<BTreeMap<String, FormatStyle>> {
    let mut out = BTreeMap::new();
    let Some(styles) = styles else { return Ok(out) };
    let spans = scan(styles)?;
    for (index, span) in spans.iter().enumerate() {
        if !is_element(span, STYLE, "style")
            || span
                .parent
                .is_none_or(|parent| !is_element(&spans[parent], OFFICE, "styles"))
            || attribute(styles, span, b"style:family")?.as_deref() != Some("table-cell")
        {
            continue;
        }
        let Some(name) = attribute(styles, span, b"style:name")? else {
            continue;
        };
        let mut style = FormatStyle::default();
        for child in children(&spans, index, STYLE, "table-cell-properties") {
            style.background = attribute(styles, &spans[child], b"fo:background-color")?
                .filter(|color| color != "transparent");
        }
        for child in children(&spans, index, STYLE, "text-properties") {
            let child = &spans[child];
            let mut fields = RuleFields::read(styles, child)?;
            style.color = fields.take("fo:color");
            style.bold = fields.take("fo:font-weight").map(|weight| {
                weight == "bold" || weight.parse::<u32>().is_ok_and(|weight| weight >= 600)
            });
            style.italic = fields
                .take("fo:font-style")
                .map(|font| font == "italic" || font == "oblique");
            style.underline = fields
                .take("style:text-underline-style")
                .map(|line| line != "none");
            style.strike = fields
                .take("style:text-line-through-style")
                .map(|line| line != "none");
            style.size_pt = fields.take("fo:font-size").and_then(|size| {
                size.strip_suffix("pt")
                    .and_then(|size| size.trim().parse().ok())
            });
            style.font = fields
                .take("style:font-name")
                .or(fields.take("fo:font-family"));
        }
        if project {
            for color in [&mut style.background, &mut style.color]
                .into_iter()
                .flatten()
            {
                color.make_ascii_lowercase();
            }
            if let Some(display) = attribute(styles, span, b"style:display-name")? {
                out.insert(display, style.clone());
            }
        }
        out.insert(name, style);
    }
    Ok(out)
}

/// The conditional-format elements of a sheet.
fn format_spans(
    xml: &str,
    spans: &[Span],
    sheet: &str,
) -> Result<(usize, Option<usize>, Vec<usize>)> {
    let table = select_sheet(xml, spans, sheet)?;
    let containers = children(spans, table, CALCEXT, "conditional-formats");
    if containers.len() > 1 {
        return invalid("ODS sheet conditional-format container is duplicated");
    }
    let container = containers.first().copied();
    let formats = container.map_or_else(Vec::new, |container| {
        children(spans, container, CALCEXT, "conditional-format")
    });
    Ok((table, container, formats))
}

/// Add a conditional format; returns the package and its position.
#[cold]
pub(crate) fn add_format(
    source: &[u8],
    sheet: &str,
    added: &[Format],
    style: &FormatStyle,
    project: bool,
    max_output: usize,
) -> Result<(Vec<u8>, usize)> {
    let first = added
        .first()
        .ok_or_else(|| invalid_error("empty conditional format list"))?;
    let (source, style_name) = put_format_style(source, first, style, project, max_output)?;
    let (xml, spans) = content(&source)?;
    let (table, container, formats) = format_spans(&xml, &spans, sheet)?;
    let mut markup = String::new();
    for format in added {
        let mut rule = cf::styled_markup(format, &style_name, &[])?;
        if !project && container.is_some() {
            // The normal extension writer binds each inserted rule
            // independently when the root has no calcext declaration.
            rule = bind(rule, &xml, "calcext", CALCEXT);
        }
        markup.push_str(&rule);
    }
    let edit = insert_formats(&xml, &spans, table, container, markup, project, max_output)?;
    Ok((
        splice_part(&source, "content.xml", vec![edit], max_output)?,
        formats.len(),
    ))
}

// Only the map-aware path may expand an empty owner. On an unsupported
// binding retain the extension writer's original insertion point.
fn insert_child(
    xml: &str,
    expand: Option<&Span>,
    at: usize,
    markup: String,
    max: usize,
) -> Result<Splice> {
    if let Some(owner) = expand
        && is_self_closing_span(xml, owner)?
    {
        let bytes =
            super::expanded_self_closing_owner(xml.as_bytes(), owner, markup.as_bytes(), max)?;
        return Ok((owner.start..owner.end, bytes));
    }
    Ok((at..at, markup.into_bytes()))
}

fn insert_formats(
    xml: &str,
    spans: &[Span],
    table: usize,
    container: Option<usize>,
    markup: String,
    project: bool,
    max: usize,
) -> Result<Splice> {
    if let Some(i) = container {
        // Promotion uses the binding on the existing calcext container.
        return insert_child(
            xml,
            project.then_some(&spans[i]),
            spans[i].close_start,
            markup,
            max,
        );
    }
    let catalog = format!("<calcext:conditional-formats>{markup}</calcext:conditional-formats>");
    insert_child(
        xml,
        project.then_some(&spans[table]),
        after_rows(spans, table),
        bind(catalog, xml, "calcext", CALCEXT),
        max,
    )
}

/// Where a sheet extension element goes: after the last column, row or
/// shapes child (LibreOffice writes `calcext` elements after the rows).
pub(super) fn after_rows(spans: &[Span], table: usize) -> usize {
    spans
        .iter()
        .filter(|span| span.parent == Some(table))
        .filter(|span| {
            span.namespace.as_deref() == Some(TABLE)
                && matches!(
                    span.local.as_str(),
                    "table-column"
                        | "table-columns"
                        | "table-column-group"
                        | "table-header-columns"
                        | "table-row"
                        | "table-row-group"
                        | "table-header-rows"
                        | "table-rows"
                        | "shapes"
                        | "table-source"
                        | "scenario"
                        | "title"
                        | "desc"
                )
                || is_element(span, OFFICE, "forms")
                || is_element(span, OFFICE, "dde-source")
        })
        .map(|span| span.end)
        .max()
        .unwrap_or(spans[table].tag_end)
}

/// Replace the conditional format at `index`.
#[cold]
pub(crate) fn set_format(
    source: &[u8],
    sheet: &str,
    index: usize,
    format: &Format,
    style: &FormatStyle,
    max_output: usize,
    notice: &mut maps::Projection,
) -> Result<Vec<u8>> {
    let (xml, spans) = content(source)?;
    let (_, _, formats) = format_spans(&xml, &spans, sheet)?;
    let at = *formats
        .get(index)
        .ok_or_else(|| invalid_error("ODS conditional format is missing"))?;
    let span = &spans[at];
    // Changing the predicate leaves the complete producer style in place,
    // including properties absent from the editable subset.
    let held = parse_format(&xml, &spans, at)?;
    let name = match held.rules.first() {
        Some(cf::Rule::Condition(c)) => Some(&c.apply_style_name),
        Some(cf::Rule::DateIs(d)) => Some(&d.style),
        _ => None,
    };
    let (source, style_name) = if let Some(name) = name
        && read_format_styles(part_xml(source, "styles.xml")?.as_deref(), !notice.skipped)?
            .get(name)
            == Some(style)
    {
        (source.to_vec(), name.clone())
    } else {
        put_format_style(source, format, style, !notice.skipped, max_output)?
    };
    let previous: Vec<String> = editor_styles(&xml, &spans, at)
        .into_iter()
        .filter(|name| *name != style_name)
        .collect();
    let copies = maps::predicates::unchanged(&xml, &spans, at, format)?;
    let markup = bind(
        cf::styled_markup(format, &style_name, &copies)?,
        &xml,
        "calcext",
        CALCEXT,
    );
    maps::predicates::check(&markup, std::slice::from_ref(format))?;
    let bytes = splice_part(
        &source,
        "content.xml",
        vec![(span.start..span.end, markup.into_bytes())],
        max_output,
    )?;
    if notice.skipped {
        drop_unused_styles(&bytes, &previous, max_output)
    } else {
        maps::edited(
            bytes,
            sheet,
            max_output,
            index..index + 1,
            maps::Original {
                xml: &xml,
                spans: &spans,
                formats: &formats,
                retired: &previous,
            },
            notice,
        )
    }
}

/// Remove the conditional format at `index` (its container with the last
/// one).
#[cold]
pub(crate) fn remove_format(
    source: &[u8],
    sheet: &str,
    index: usize,
    max_output: usize,
    notice: &mut maps::Projection,
) -> Result<Vec<u8>> {
    let (xml, spans) = content(source)?;
    let (_, container, formats) = format_spans(&xml, &spans, sheet)?;
    let span = &spans[*formats
        .get(index)
        .ok_or_else(|| invalid_error("ODS conditional format is missing"))?];
    let range = match container {
        Some(container) if formats.len() == 1 => spans[container].start..spans[container].end,
        _ => span.start..span.end,
    };
    let styles_used: Vec<String> = editor_styles(&xml, &spans, formats[index]);
    let bytes = splice_part(source, "content.xml", vec![(range, Vec::new())], max_output)?;
    if notice.skipped {
        drop_unused_styles(&bytes, &styles_used, max_output)
    } else {
        maps::edited(
            bytes,
            sheet,
            max_output,
            index..index,
            maps::Original {
                xml: &xml,
                spans: &spans,
                formats: &formats,
                retired: &styles_used,
            },
            notice,
        )
    }
}

fn editor_styles(xml: &str, spans: &[Span], format: usize) -> Vec<String> {
    spans
        .iter()
        .enumerate()
        .filter(|(index, span)| {
            super::is_descendant(spans, *index, format)
                && span.namespace.as_deref() == Some(CALCEXT)
        })
        .filter_map(|(_, span)| {
            attribute(xml, span, b"calcext:apply-style-name")
                .ok()
                .flatten()
                .or_else(|| attribute(xml, span, b"calcext:style").ok().flatten())
        })
        .filter(|name| name.starts_with(LITCHI_CF_STYLE))
        .collect()
}

/// Remove this editor's conditional-format styles nothing references any
/// more.
#[cold]
fn drop_unused_styles(source: &[u8], names: &[String], max_output: usize) -> Result<Vec<u8>> {
    if names.is_empty() {
        return Ok(source.to_vec());
    }
    let archive = Archive::from_bytes(source.to_vec())?;
    let Some(styles) = archive.styles_xml() else {
        return Ok(archive.into_bytes());
    };
    let spans = scan(styles)?;
    let mut candidates = BTreeMap::new();
    for (i, s) in spans.iter().enumerate() {
        if s.parent
            .is_some_and(|p| is_element(&spans[p], OFFICE, "styles"))
            && let Some(name) = maps::cell_style(styles, &spans, i)?
            && names.contains(&name)
            && attribute(styles, s, b"style:display-name")?.is_none()
        {
            candidates.insert(name, i);
        }
    }
    let edits = maps::unused(styles, archive.content_xml(), &spans, candidates)?;
    if edits.is_empty() {
        return Ok(archive.into_bytes());
    }
    splice_part(source, "styles.xml", edits, max_output)
}

// ---------------------------------------------------------------------------
// Grid materialization

/// One group of consecutive logical indexes of a run that gets its own
/// element: its first index, length, start tag (without the repeat
/// attribute set) and body (everything after the start tag).
struct Group {
    first: u32,
    length: u32,
    tag: String,
    body: String,
}

/// Group consecutive indexes with equal keys.
fn groups<K: PartialEq + Clone>(hits: &BTreeMap<u32, K>) -> Vec<(u32, u32, K)> {
    let mut out: Vec<(u32, u32, K)> = Vec::new();
    for (index, key) in hits {
        match out.last_mut() {
            Some((first, length, held)) if *first + *length == *index && held == key => {
                *length += 1;
            },
            _ => out.push((*index, 1, key.clone())),
        }
    }
    out
}

/// The markup of a run split around `groups`: the parts of the run no group
/// covers keep the run's tag and body with their own repeat count.
fn run_markup(
    xml: &str,
    spans: &[Span],
    run: &RowRun,
    repeat_name: &str,
    groups: &[Group],
) -> Result<String> {
    let span = &spans[run.span];
    let first = run.first;
    let repeat = run.repeat;
    let mut scope = attributes::scope(xml, spans, run.span)?;
    let tag = xml
        .get(span.start..span.tag_end)
        .ok_or_else(|| invalid_error("ODS run tag is invalid"))?;
    let body = xml.get(span.tag_end..span.end).unwrap_or("");
    let mut repeated = |tag: &str, count: u32| {
        scope.set(
            tag,
            TABLE,
            repeat_name,
            (count > 1).then(|| count.to_string()).as_deref(),
        )
    };
    let mut out = String::new();
    let mut cursor = first;
    for group in groups {
        if group.first > cursor {
            out.push_str(&repeated(tag, group.first - cursor)?);
            out.push_str(body);
        }
        out.push_str(&repeated(&group.tag, group.length)?);
        out.push_str(&group.body);
        cursor = group.first + group.length;
    }
    let last = first.saturating_add(repeat);
    if last > cursor {
        out.push_str(&repeated(tag, last - cursor)?);
        out.push_str(body);
    }
    Ok(out)
}

/// Edits that give the indexes of `hits` (within `runs`) the start tags
/// `retag` returns: a run one group covers whole keeps its body and only
/// its start tag changes; any other touched run is rewritten split.
fn retag_runs<K: PartialEq + Clone>(
    xml: &str,
    spans: &[Span],
    runs: &[RowRun],
    repeat_name: &str,
    hits: &BTreeMap<u32, K>,
    retag: &dyn Fn(usize, &str, &K) -> Result<String>,
) -> Result<Vec<Splice>> {
    let mut edits = Vec::new();
    for run in runs {
        let last = run.first.saturating_add(run.repeat);
        let local: BTreeMap<u32, K> = hits
            .range(run.first..last)
            .map(|(index, key)| (*index, key.clone()))
            .collect();
        if local.is_empty() {
            continue;
        }
        let span = &spans[run.span];
        let tag = xml
            .get(span.start..span.tag_end)
            .ok_or_else(|| invalid_error("ODS run tag is invalid"))?;
        let grouped = groups(&local);
        if let [(first, length, key)] = grouped.as_slice()
            && *first == run.first
            && *length == run.repeat
        {
            edits.push((
                span.start..span.tag_end,
                retag(run.span, tag, key)?.into_bytes(),
            ));
            continue;
        }
        let body = xml.get(span.tag_end..span.end).unwrap_or("");
        let mut parts = Vec::new();
        for (first, length, key) in grouped {
            parts.push(Group {
                first,
                length,
                tag: retag(run.span, tag, &key)?,
                body: body.to_owned(),
            });
        }
        let markup = run_markup(xml, spans, run, repeat_name, &parts)?;
        edits.push((span.start..span.end, markup.into_bytes()));
    }
    Ok(edits)
}

/// Normalized column spans of one row.
type Columns = Vec<(u32, u32)>;

/// Use the validation writer's run splitter for a direct style assignment.
/// It edits canonical table attributes. Other prefixes need the worksheet writer.
pub(crate) fn style_cells(
    source: &[u8],
    sheet: &str,
    rect: Rect,
    style: &str,
    max: usize,
) -> Result<Option<Vec<u8>>> {
    let (xml, spans) = content(source)?;
    let table = select_sheet(&xml, &spans, sheet)?;
    for span in &spans[table..] {
        if span.start >= spans[table].end {
            break;
        }
        if span.namespace.as_deref() != Some(TABLE) {
            continue;
        }
        let tag = &xml[span.start..span.tag_end];
        if !tag.starts_with("<table:")
            || (tag.contains("-repeated") || tag.contains("style-name"))
                && tag_parts(tag)?.1.iter().any(|(name, _)| {
                    (name.ends_with("-repeated") || name.ends_with(":style-name"))
                        && !name.starts_with("table:")
                })
        {
            return Ok(None);
        }
    }
    let edits = set_cell_attribute(
        &xml,
        &spans,
        table,
        &[rect],
        "table:style-name",
        Some(style),
    )?;
    splice_sheet(source, edits, max).map(Some)
}

/// Set (or clear) attribute `name` on every cell of `rects`, splitting the
/// row and cell runs that hold them.
fn set_cell_attribute(
    xml: &str,
    spans: &[Span],
    table: usize,
    rects: &[(u32, u32, u32, u32)],
    name: &str,
    value: Option<&str>,
) -> Result<Vec<Splice>> {
    let mut cells: u64 = 0;
    let mut rows: BTreeMap<u32, Columns> = BTreeMap::new();
    for rect in rects {
        cells =
            cells.saturating_add(u64::from(rect.2 - rect.0 + 1) * u64::from(rect.3 - rect.1 + 1));
        if cells > MAX_MATERIALIZED_CELLS {
            return invalid("ODS validation range exceeds the cell bound");
        }
        for row in rect.0..=rect.2 {
            rows.entry(row).or_default().push((rect.1, rect.3));
        }
    }
    for columns in rows.values_mut() {
        columns.sort_unstable();
        columns.dedup();
    }
    let runs = row_runs(xml, spans, table)?;
    let end = runs
        .last()
        .map_or(0, |run| run.first.saturating_add(run.repeat));
    let mut edits = Vec::new();
    // Rows past the sheet's last row are appended (only to bind cells).
    let beyond: BTreeMap<u32, Columns> = rows
        .range(end..)
        .map(|(row, columns)| (*row, columns.clone()))
        .collect();
    if value.is_some() && !beyond.is_empty() {
        let Some(last) = runs.last() else {
            return Err(Error::Refused(litchi_core::edit::Refusal::new(
                litchi_core::edit::RefusalKind::UnsupportedOperation,
                "ods.advanced.sheet_features",
                "an ODS sheet without rows takes no validation binding",
            )));
        };
        let mut markup = String::new();
        let mut cursor = end;
        for (first, length, columns) in groups(&beyond) {
            if first > cursor {
                markup.push_str(&row_markup(first - cursor, &[], name, value));
            }
            markup.push_str(&row_markup(length, &columns, name, value));
            cursor = first + length;
        }
        let at = spans[last.span].end;
        let scope = attributes::scope(xml, spans, spans[last.span].parent.unwrap_or(table))?;
        edits.push((at..at, attributes::grid_markup(&scope, markup).into_bytes()));
    }
    for run in &runs {
        let last = run.first.saturating_add(run.repeat);
        let local: BTreeMap<u32, Columns> = rows
            .range(run.first..last)
            .map(|(row, columns)| (*row, columns.clone()))
            .collect();
        if local.is_empty() {
            continue;
        }
        let span = &spans[run.span];
        let grouped = groups(&local);
        if let [(first, length, columns)] = grouped.as_slice()
            && *first == run.first
            && *length == run.repeat
        {
            // The whole run takes the same cells: edit its cells in place.
            edits.extend(cell_edits(xml, spans, run.span, columns, name, value)?);
            continue;
        }
        let tag = xml
            .get(span.start..span.tag_end)
            .ok_or_else(|| invalid_error("ODS row tag is invalid"))?;
        let mut parts = Vec::new();
        for (first, length, columns) in grouped {
            // The row's body with the cell edits applied.
            let mut body = xml.get(span.tag_end..span.end).unwrap_or("").to_owned();
            let mut local_edits = cell_edits(xml, spans, run.span, &columns, name, value)?;
            local_edits.sort_by_key(|(range, _)| std::cmp::Reverse(range.start));
            for (range, bytes) in local_edits {
                let start = range.start - span.tag_end;
                let stop = range.end - span.tag_end;
                body.replace_range(start..stop, &String::from_utf8_lossy(&bytes));
            }
            parts.push(Group {
                first,
                length,
                tag: tag.to_owned(),
                body,
            });
        }
        let markup = run_markup(xml, spans, run, "table:number-rows-repeated", &parts)?;
        edits.push((span.start..span.end, markup.into_bytes()));
    }
    Ok(edits)
}

/// A new row element repeated `repeat` times whose cells of `columns` carry
/// attribute `name`.
fn row_markup(repeat: u32, columns: &[(u32, u32)], name: &str, value: Option<&str>) -> String {
    let mut out = String::from("<table:table-row");
    if repeat > 1 {
        out.push_str(&format!(" table:number-rows-repeated=\"{repeat}\""));
    }
    out.push('>');
    out.push_str(&cells_markup(0, columns, name, value));
    if columns.is_empty() {
        out.push_str("<table:table-cell/>");
    }
    out.push_str("</table:table-row>");
    out
}

/// New cell elements from column `from`: padding, then the cells of
/// `columns` with attribute `name`.
fn cells_markup(from: u32, columns: &[(u32, u32)], name: &str, value: Option<&str>) -> String {
    let mut out = String::new();
    let mut cursor = from;
    let attribute = value.map_or_else(String::new, |value| {
        format!(" {name}=\"{}\"", escape_xml(value))
    });
    for (first, last) in columns {
        let first = (*first).max(cursor);
        if *last < first {
            continue;
        }
        if first > cursor {
            let gap = first - cursor;
            if gap > 1 {
                out.push_str(&format!(
                    "<table:table-cell table:number-columns-repeated=\"{gap}\"/>"
                ));
            } else {
                out.push_str("<table:table-cell/>");
            }
        }
        let count = last - first + 1;
        if count > 1 {
            out.push_str(&format!(
                "<table:table-cell{attribute} table:number-columns-repeated=\"{count}\"/>"
            ));
        } else {
            out.push_str(&format!("<table:table-cell{attribute}/>"));
        }
        cursor = last + 1;
    }
    out
}

/// The edits that set attribute `name` on the cells of `columns` of one row
/// (ranges are absolute; none lies in the row's start tag).
fn cell_edits(
    xml: &str,
    spans: &[Span],
    row: usize,
    columns: &[(u32, u32)],
    name: &str,
    value: Option<&str>,
) -> Result<Vec<Splice>> {
    let runs: Vec<RowRun> = cell_runs(xml, spans, row)?
        .into_iter()
        .map(|run| RowRun {
            span: run.span,
            first: run.first,
            repeat: run.repeat,
        })
        .collect();
    let width = runs
        .last()
        .map_or(0, |run| run.first.saturating_add(run.repeat));
    let mut hits: BTreeMap<u32, ()> = BTreeMap::new();
    let mut beyond: Vec<(u32, u32)> = Vec::new();
    for (first, last) in columns {
        for column in *first..=(*last).min(width.saturating_sub(1)) {
            if column < width {
                hits.insert(column, ());
            }
        }
        if *last >= width {
            beyond.push(((*first).max(width), *last));
        }
    }
    let retag =
        |i, tag: &str, (): &()| attributes::scope(xml, spans, i)?.set(tag, TABLE, name, value);
    let mut edits = retag_runs(
        xml,
        spans,
        &runs,
        "table:number-columns-repeated",
        &hits,
        &retag,
    )?;
    if value.is_some() && !beyond.is_empty() {
        if is_self_closing_span(xml, &spans[row])? {
            return Err(Error::Refused(litchi_core::edit::Refusal::new(
                litchi_core::edit::RefusalKind::UnsupportedOperation,
                "ods.advanced.sheet_features",
                "an empty ODS row element takes no cells",
            )));
        }
        let at = spans[row].close_start;
        edits.push((
            at..at,
            attributes::grid_markup(
                &attributes::scope(xml, spans, row)?,
                cells_markup(width, &beyond, name, value),
            )
            .into_bytes(),
        ));
    }
    Ok(edits)
}
// ---------------------------------------------------------------------------
// Validations

fn validation_markup(name: &str, sheet: &str, spec: &ValidationSpec) -> String {
    let base = spec.ranges.first().map_or_else(String::new, |rect| {
        address(sheet, (rect.0, rect.1, rect.0, rect.1))
    });
    let condition = if spec.condition.is_empty() {
        String::new()
    } else {
        format!(" table:condition=\"{}\"", escape_xml(&spec.condition))
    };
    let mut markup = format!(
        "<table:content-validation table:name=\"{}\"{condition} table:allow-empty-cell=\"{}\" table:display-list=\"{}\" table:base-cell-address=\"{}\">",
        escape_xml(name),
        spec.allow_empty,
        if spec.display_list {
            "unsorted"
        } else {
            "none"
        },
        escape_xml(&base)
    );
    let paragraph = |text: &Option<String>| {
        text.as_ref().map_or_else(String::new, |text| {
            format!("<text:p>{}</text:p>", litchi_odf_common::text::inline(text))
        })
    };
    let (title, text, display) = &spec.help;
    if title.is_some() || text.is_some() || *display {
        markup.push_str("<table:help-message");
        if let Some(title) = title {
            markup.push_str(&format!(" table:title=\"{}\"", escape_xml(title)));
        }
        markup.push_str(&format!(
            " table:display=\"{display}\">{}</table:help-message>",
            paragraph(text)
        ));
    }
    let (kind, title, text, display) = &spec.error;
    markup.push_str(&format!(
        "<table:error-message table:message-type=\"{}\"",
        escape_xml(kind)
    ));
    if let Some(title) = title {
        markup.push_str(&format!(" table:title=\"{}\"", escape_xml(title)));
    }
    markup.push_str(&format!(
        " table:display=\"{display}\">{}</table:error-message>",
        paragraph(text)
    ));
    markup.push_str("</table:content-validation>");
    markup
}

/// The content-validation definitions of a document, by name.
fn definitions(xml: &str, spans: &[Span]) -> (Option<usize>, Vec<(usize, String)>) {
    let container = descendants_of(spans, OFFICE, "spreadsheet", TABLE, "content-validations")
        .first()
        .copied();
    let entries = container.map_or_else(Vec::new, |container| {
        children(spans, container, TABLE, "content-validation")
            .into_iter()
            .filter_map(|index| {
                attribute(xml, &spans[index], b"table:name")
                    .ok()
                    .flatten()
                    .map(|name| (index, name))
            })
            .collect()
    });
    (container, entries)
}

/// The definitions bound in a sheet, in catalog order.
fn sheet_validations(xml: &str, spans: &[Span], sheet: &str) -> Result<Vec<Validation>> {
    Ok(read_spans(xml, spans, sheet, &mut Vec::new(), false)?.validations)
}

/// Add a validation bound to `spec.ranges`; returns the package and its
/// position among the sheet's validations.
pub(crate) fn add_validation(
    source: &[u8],
    sheet: &str,
    spec: &ValidationSpec,
    max_output: usize,
) -> Result<(Vec<u8>, usize)> {
    let (xml, spans) = content(source)?;
    let table = select_sheet(&xml, &spans, sheet)?;
    let (container, entries) = definitions(&xml, &spans);
    let mut number = entries.len() + 1;
    while entries
        .iter()
        .any(|(_, name)| *name == format!("val{number}"))
    {
        number += 1;
    }
    let name = format!("val{number}");
    let markup = validation_markup(&name, sheet, spec);
    let mut edits = set_cell_attribute(
        &xml,
        &spans,
        table,
        &spec.ranges,
        "table:content-validation-name",
        Some(&name),
    )?;
    match container {
        Some(container) if !is_self_closing_span(&xml, &spans[container])? => {
            let at = spans[container].close_start;
            let markup = attributes::validation(&xml, &spans, container, markup)?;
            edits.push((at..at, markup.into_bytes()));
        },
        Some(_) => return invalid("ODS content-validations container is empty"),
        None => {
            let spreadsheet = spans
                .iter()
                .position(|span| is_element(span, OFFICE, "spreadsheet"))
                .ok_or_else(|| invalid_error("ODS content has no office:spreadsheet"))?;
            // Before the label ranges and the first table (ODF 1.3 9.1.2).
            let at = spans
                .iter()
                .filter(|span| span.parent == Some(spreadsheet))
                .filter(|span| {
                    is_element(span, TABLE, "table") || is_element(span, TABLE, "label-ranges")
                })
                .map(|span| span.start)
                .min()
                .unwrap_or(spans[spreadsheet].close_start);
            let markup = bind(markup, &xml, "text", TEXT);
            let markup = attributes::validation(
                &xml,
                &spans,
                spreadsheet,
                format!("<table:content-validations>{markup}</table:content-validations>"),
            )?;
            edits.push((at..at, markup.into_bytes()));
        },
    }
    let position = sheet_validations(&xml, &spans, sheet)?.len();
    Ok((
        splice_part(source, "content.xml", edits, max_output)?,
        position,
    ))
}

/// Replace the validation at `index` of a sheet (its definition and its
/// bindings in this sheet).
pub(crate) fn set_validation(
    source: &[u8],
    sheet: &str,
    index: usize,
    spec: &ValidationSpec,
    max_output: usize,
) -> Result<Vec<u8>> {
    let (xml, spans) = content(source)?;
    let table = select_sheet(&xml, &spans, sheet)?;
    let current = sheet_validations(&xml, &spans, sheet)?;
    let held = current
        .get(index)
        .ok_or_else(|| invalid_error("ODS validation is missing"))?;
    let (_, entries) = definitions(&xml, &spans);
    let definition = entries
        .iter()
        .find(|(_, name)| *name == held.name)
        .map(|(span, _)| *span)
        .ok_or_else(|| invalid_error("ODS validation definition is missing"))?;
    if used_elsewhere(&xml, &spans, table, &held.name) {
        return Err(Error::Refused(litchi_core::edit::Refusal::new(
            litchi_core::edit::RefusalKind::UnsupportedOperation,
            "ods.advanced.sheet_features",
            "an ODS validation another sheet binds is not rewritten",
        )));
    }
    let markup = attributes::validation(
        &xml,
        &spans,
        spans[definition]
            .parent
            .ok_or_else(|| invalid_error("missing ODS validation container"))?,
        validation_markup(&held.name, sheet, spec),
    )?
    .into_bytes();
    if spec.ranges != held.ranges {
        // Rebind: clear the old cells, then bind the new ones.
        let cleared = splice_part(
            source,
            "content.xml",
            set_cell_attribute(
                &xml,
                &spans,
                table,
                &held.ranges,
                "table:content-validation-name",
                None,
            )?,
            max_output,
        )?;
        let (xml, spans) = content(&cleared)?;
        let table = select_sheet(&xml, &spans, sheet)?;
        let (_, entries) = definitions(&xml, &spans);
        let definition = entries
            .iter()
            .find(|(_, name)| *name == held.name)
            .map(|(span, _)| *span)
            .ok_or_else(|| invalid_error("ODS validation definition is missing"))?;
        let mut edits = set_cell_attribute(
            &xml,
            &spans,
            table,
            &spec.ranges,
            "table:content-validation-name",
            Some(&held.name),
        )?;
        edits.push((spans[definition].start..spans[definition].end, markup));
        return splice_part(&cleared, "content.xml", edits, max_output);
    }
    let range = spans[definition].start..spans[definition].end;
    splice_part(source, "content.xml", vec![(range, markup)], max_output)
}

fn used_elsewhere(xml: &str, spans: &[Span], table: usize, name: &str) -> bool {
    let owner = &spans[table];
    spans.iter().enumerate().any(|(i, span)| {
        (span.start < owner.start || span.start >= owner.end)
            && span.namespace.as_deref() == Some(TABLE)
            && matches!(span.local.as_str(), "table-cell" | "covered-table-cell")
            && attributes::field(xml, spans, i, "table:content-validation-name")
                .is_ok_and(|value| value.as_deref() == Some(name))
    })
}

/// Remove the validation at `index` of a sheet: its bindings, and its
/// definition when no other sheet binds it (the container with the last).
pub(crate) fn remove_validation(
    source: &[u8],
    sheet: &str,
    index: usize,
    max_output: usize,
) -> Result<Vec<u8>> {
    let (xml, spans) = content(source)?;
    let table = select_sheet(&xml, &spans, sheet)?;
    let current = sheet_validations(&xml, &spans, sheet)?;
    let held = current
        .get(index)
        .ok_or_else(|| invalid_error("ODS validation is missing"))?;
    let mut edits = set_cell_attribute(
        &xml,
        &spans,
        table,
        &held.ranges,
        "table:content-validation-name",
        None,
    )?;
    if !used_elsewhere(&xml, &spans, table, &held.name) {
        let (container, entries) = definitions(&xml, &spans);
        if let Some((definition, _)) = entries.iter().find(|(_, name)| *name == held.name) {
            let range = match container {
                Some(container) if entries.len() == 1 => {
                    spans[container].start..spans[container].end
                },
                _ => spans[*definition].start..spans[*definition].end,
            };
            edits.push((range, Vec::new()));
        }
    }
    splice_part(source, "content.xml", edits, max_output)
}

// ---------------------------------------------------------------------------
// Auto-filter

fn spreadsheet(spans: &[Span]) -> Result<usize> {
    spans
        .iter()
        .position(|span| is_element(span, OFFICE, "spreadsheet"))
        .ok_or_else(|| invalid_error("ODS content has no office:spreadsheet"))
}

/// The sheet's auto-filter database range: a range with filter buttons on
/// the sheet, or the sheet's anonymous database range.
fn auto_filter_span(
    xml: &str,
    spans: &[Span],
    sheet: &str,
    anonymous: &mut String,
) -> Result<(Option<usize>, Option<usize>, usize)> {
    let container = descendants_of(spans, OFFICE, "spreadsheet", TABLE, "database-ranges")
        .first()
        .copied();
    let mut found = None;
    let mut count = 0;
    let mut collision = false;
    let mut largest = 0_u64;
    if let Some(container) = container {
        for index in children(spans, container, TABLE, "database-range") {
            count += 1;
            let span = &spans[index];
            let name = attribute(xml, span, b"table:name")?;
            if let Some(n) = name
                .as_deref()
                .and_then(|s| s.strip_prefix("__Anonymous_Sheet_DB__"))
                .and_then(|s| s.parse::<u64>().ok())
            {
                largest = largest.max(n);
                collision |= name.as_deref() == Some(anonymous.as_str());
            }
            let owner = attribute(xml, span, b"table:target-range-address")?
                .and_then(|address| parse_address(&address))
                .and_then(|(owner, _)| owner);
            if owner.as_deref() != Some(sheet) {
                continue;
            }
            let buttons = matches!(
                attribute(xml, span, b"table:display-filter-buttons")?.as_deref(),
                Some("true" | "1")
            );
            if buttons || name.as_deref() == Some(anonymous.as_str()) {
                if found.is_some() {
                    return Err(Error::Refused(litchi_core::edit::Refusal::new(
                        litchi_core::edit::RefusalKind::UnsupportedOperation,
                        "ods.advanced.sheet_features",
                        "an ODS sheet with two filtered database ranges has no single auto-filter",
                    )));
                }
                found = Some(index);
            }
        }
    }
    if collision && found.is_none() {
        let next = largest
            .checked_add(1)
            .ok_or_else(|| invalid_error("ODS database range names exhausted"))?;
        *anonymous = format!("__Anonymous_Sheet_DB__{next}");
    }
    Ok((container, found, count))
}

/// Set the sheet's auto-filter database range to `range`, or remove it.
pub(crate) fn set_auto_filter(
    source: &[u8],
    sheet: &str,
    range: Option<(u32, u32, u32, u32)>,
    max_output: usize,
) -> Result<Vec<u8>> {
    let (xml, spans) = content(source)?;
    let root = spreadsheet(&spans)?;
    let table = select_sheet(&xml, &spans, sheet)?;
    let sheet_index = children(&spans, root, TABLE, "table")
        .iter()
        .position(|index| *index == table)
        .unwrap_or(0);
    let mut anonymous = format!("__Anonymous_Sheet_DB__{sheet_index}");
    let (container, existing, count) = auto_filter_span(&xml, &spans, sheet, &mut anonymous)?;
    let edit = match (range, existing) {
        (None, None) => return Ok(source.to_vec()),
        (None, Some(index)) => {
            let container =
                container.ok_or_else(|| invalid_error("ODS database range has no container"))?;
            let removed = if count == 1 {
                &spans[container]
            } else {
                &spans[index]
            };
            (removed.start..removed.end, Vec::new())
        },
        (Some(rect), Some(index)) => {
            let span = &spans[index];
            let tag = xml
                .get(span.start..span.tag_end)
                .ok_or_else(|| invalid_error("ODS database range tag is invalid"))?;
            let tag = set_attr(
                tag,
                "table:target-range-address",
                Some(&address(sheet, rect)),
            )?;
            let tag = set_attr(&tag, "table:display-filter-buttons", Some("true"))?;
            (span.start..span.tag_end, tag.into_bytes())
        },
        (Some(rect), None) => {
            let markup = format!(
                "<table:database-range table:name=\"{anonymous}\" table:target-range-address=\"{}\" table:display-filter-buttons=\"true\"/>",
                escape_xml(&address(sheet, rect))
            );
            if let Some(container) = container {
                let at = spans[container].close_start;
                if is_self_closing_span(&xml, &spans[container])? {
                    let markup = format!("<table:database-ranges>{markup}</table:database-ranges>");
                    (
                        spans[container].start..spans[container].end,
                        markup.into_bytes(),
                    )
                } else {
                    (at..at, markup.into_bytes())
                }
            } else {
                // After the tables and named expressions (ODF 1.3 9.1.2 order).
                let at = spans
                    .iter()
                    .filter(|span| span.parent == Some(root))
                    .filter(|span| {
                        span.namespace.as_deref() == Some(TABLE)
                            && matches!(
                                span.local.as_str(),
                                "table"
                                    | "named-expressions"
                                    | "label-ranges"
                                    | "content-validations"
                                    | "calculation-settings"
                            )
                    })
                    .map(|span| span.end)
                    .max()
                    .unwrap_or(spans[root].close_start);
                let markup = bind(
                    format!("<table:database-ranges>{markup}</table:database-ranges>"),
                    &xml,
                    "table",
                    TABLE,
                );
                (at..at, markup.into_bytes())
            }
        },
    };
    splice_sheet(source, vec![edit], max_output)
}

// ---------------------------------------------------------------------------
// Page breaks

/// The automatic styles element of `content.xml` and the names it holds.
fn automatic_styles(xml: &str, spans: &[Span]) -> (Option<usize>, Vec<String>) {
    let container = spans.iter().position(|span| {
        is_element(span, OFFICE, "automatic-styles")
            && span
                .parent
                .is_some_and(|parent| spans[parent].parent.is_none())
    });
    let names = container.map_or_else(Vec::new, |container| {
        children(spans, container, STYLE, "style")
            .into_iter()
            .filter_map(|index| {
                attributes::field(xml, spans, index, "style:name")
                    .ok()
                    .flatten()
            })
            .collect()
    });
    (container, names)
}

/// The edit that appends `markup` to the content's automatic styles.
fn append_automatic_styles(xml: &str, spans: &[Span], markup: String) -> Result<Splice> {
    let (container, _) = automatic_styles(xml, spans);
    match container {
        Some(container) => {
            drawing::insert(xml, &spans[container], spans[container].close_start, markup)
        },
        None => {
            let body = spans
                .iter()
                .position(|span| is_element(span, OFFICE, "body"))
                .ok_or_else(|| invalid_error("ODS content has no office:body"))?;
            let at = spans[body].start;
            let root = attributes::scope(xml, spans, 0)?;
            let p = root.prefix(OFFICE).unwrap_or("office");
            let mut block = format!("<{p}:automatic-styles>{markup}</{p}:automatic-styles>");
            if root.prefix(OFFICE).is_none() {
                block = bind_local(block, p, OFFICE);
            }
            Ok((at..at, block.into_bytes()))
        },
    }
}

/// The most indexes one break edit restyles.
const MAX_BREAK_INDEXES: usize = 4_096;

/// Replace the manual breaks of one axis: the rows (or columns) of
/// `breaks` get a break style derived from their current one, and every
/// other row (column) whose style breaks gets the twin without the break.
pub(crate) fn set_breaks(
    source: &[u8],
    sheet: &str,
    rows: bool,
    breaks: &[u32],
    max_output: usize,
) -> Result<Vec<u8>> {
    let (xml, spans) = content(source)?;
    let table = select_sheet(&xml, &spans, sheet)?;
    let (family, properties, repeat_name, runs) = if rows {
        (
            "table-row",
            "table-row-properties",
            "table:number-rows-repeated",
            row_runs(&xml, &spans, table)?,
        )
    } else {
        (
            "table-column",
            "table-column-properties",
            "table:number-columns-repeated",
            column_runs(&xml, &spans, table)?,
        )
    };
    let limit = if rows { MAX_ROWS } else { MAX_COLUMNS };
    if breaks.iter().any(|index| *index == 0 || *index >= limit) {
        return invalid("ODS page break is outside the sheet");
    }
    if breaks.len() > MAX_BREAK_INDEXES {
        return invalid("ODS page break count exceeds the edit bound");
    }
    let styles = style_properties(&xml, &spans, family, properties);
    let style_of = |run: &RowRun| -> Result<Option<String>> {
        attributes::field(&xml, &spans, run.span, "table:style-name")
    };
    let breaking = |name: &Option<String>| {
        name.as_ref()
            .and_then(|name| styles.get(name))
            .is_some_and(|tag| attr_in(tag, "fo:break-before").as_deref() == Some("page"))
    };
    let wanted: std::collections::BTreeSet<u32> = breaks.iter().copied().collect();
    let end = runs
        .last()
        .map_or(0, |run| run.first.saturating_add(run.repeat));
    // The indexes whose state changes, with their run's base style; a
    // break past the last row or column appends elements.
    let mut touched: BTreeMap<u32, (Option<String>, bool)> = BTreeMap::new();
    let beyond: Vec<u32> = wanted.range(end..).copied().collect();
    if !beyond.is_empty() && runs.is_empty() && rows {
        return Err(Error::Refused(litchi_core::edit::Refusal::new(
            litchi_core::edit::RefusalKind::UnsupportedOperation,
            "ods.advanced.sheet_features",
            "an ODS sheet without rows takes no row page break",
        )));
    }
    for index in &beyond {
        touched.insert(*index, (None, true));
    }
    for run in &runs {
        let base = style_of(run)?;
        let last = run.first.saturating_add(run.repeat);
        if breaking(&base) {
            if run.repeat as usize > MAX_BREAK_INDEXES {
                return Err(Error::Refused(litchi_core::edit::Refusal::new(
                    litchi_core::edit::RefusalKind::UnsupportedOperation,
                    "ods.advanced.sheet_features",
                    "an ODS run of more than 4096 breaking rows or columns is not restyled",
                )));
            }
            for index in run.first..last {
                if !wanted.contains(&index) {
                    touched.insert(index, (base.clone(), false));
                }
            }
        } else {
            for index in wanted.range(run.first..last) {
                touched.insert(*index, (base.clone(), true));
            }
        }
        if touched.len() > MAX_BREAK_INDEXES * 2 {
            return invalid("ODS page break edit exceeds its bound");
        }
    }
    if touched.is_empty() {
        return Ok(source.to_vec());
    }
    // A derived style per (base, break) pair, reusing an equal one.
    let (_, names) = automatic_styles(&xml, &spans);
    let mut created: BTreeMap<(Option<String>, bool), String> = BTreeMap::new();
    let mut new_styles = String::new();
    let mut next = 1u32;
    for (base, page) in touched.values() {
        if created.contains_key(&(base.clone(), *page)) {
            continue;
        }
        let base_tag = base
            .as_ref()
            .and_then(|name| styles.get(name))
            .cloned()
            .unwrap_or_default();
        let mut attributes: Vec<(String, String)> = if base_tag.is_empty() {
            Vec::new()
        } else {
            tag_parts(&base_tag)?.1
        };
        attributes.retain(|(key, _)| key != "fo:break-before");
        if *page {
            attributes.push(("fo:break-before".to_owned(), "page".to_owned()));
        }
        let wanted_tag = render_tag(&format!("style:{properties}"), &attributes, true);
        let reuse = styles.iter().find(|(name, tag)| {
            name.starts_with(LITCHI_BREAK_STYLE)
                && tag_parts(tag).is_ok_and(|(_, mut held, _)| {
                    let mut expected = attributes.clone();
                    held.sort();
                    expected.sort();
                    held == expected
                })
        });
        let name = if let Some((name, _)) = reuse {
            name.clone()
        } else if !*page && attributes.is_empty() {
            // No properties left: the default style.
            String::new()
        } else {
            let name = loop {
                let candidate = format!("{LITCHI_BREAK_STYLE}{next}");
                next += 1;
                if !names.contains(&candidate) && !styles.contains_key(&candidate) {
                    break candidate;
                }
            };
            new_styles.push_str(&bind(
                bind(
                    format!(
                        "<style:style style:name=\"{name}\" style:family=\"{family}\">{wanted_tag}</style:style>"
                    ),
                    &xml,
                    "style",
                    STYLE,
                ),
                &xml,
                "fo",
                FO,
            ));
            name
        };
        created.insert((base.clone(), *page), name);
    }
    let plan: BTreeMap<u32, String> = touched
        .iter()
        .map(|(index, key)| (*index, created[key].clone()))
        .collect();
    let retag = |i, tag: &str, name: &String| {
        attributes::scope(&xml, &spans, i)?.set(
            tag,
            TABLE,
            "table:style-name",
            (!name.is_empty()).then_some(name.as_str()),
        )
    };
    let mut edits = retag_runs(&xml, &spans, &runs, repeat_name, &plan, &retag)?;
    if !beyond.is_empty() {
        let element = |count: u32, style: Option<&str>| -> String {
            let style =
                style.map_or_else(String::new, |name| format!(" table:style-name=\"{name}\""));
            let repeat = if count > 1 {
                format!(" {repeat_name}=\"{count}\"")
            } else {
                String::new()
            };
            if rows {
                format!("<table:table-row{style}{repeat}><table:table-cell/></table:table-row>")
            } else {
                format!("<table:table-column{style}{repeat}/>")
            }
        };
        let mut markup = String::new();
        let mut cursor = end;
        for index in &beyond {
            if *index > cursor {
                markup.push_str(&element(index - cursor, None));
            }
            markup.push_str(&element(
                1,
                plan.get(index)
                    .map(String::as_str)
                    .filter(|name| !name.is_empty()),
            ));
            cursor = index + 1;
        }
        let at = match runs.last() {
            Some(last) => spans[last.span].end,
            // Columns precede the rows.
            None => spans
                .iter()
                .filter(|span| span.parent == Some(table))
                .find(|span| {
                    span.namespace.as_deref() == Some(TABLE)
                        && matches!(
                            span.local.as_str(),
                            "table-row" | "table-row-group" | "table-header-rows" | "table-rows"
                        )
                })
                .map_or(spans[table].close_start, |span| span.start),
        };
        let owner = runs
            .last()
            .and_then(|run| spans[run.span].parent)
            .unwrap_or(table);
        let scope = attributes::scope(&xml, &spans, owner)?;
        edits.push((at..at, attributes::grid_markup(&scope, markup).into_bytes()));
    }
    if !new_styles.is_empty() {
        edits.push(append_automatic_styles(&xml, &spans, new_styles)?);
    }
    let bytes = splice_part(source, "content.xml", edits, max_output)?;
    drop_unreferenced_break_styles(&bytes, max_output)
}

/// Remove this editor's break styles no row or column references any more.
fn drop_unreferenced_break_styles(source: &[u8], max_output: usize) -> Result<Vec<u8>> {
    let (xml, spans) = content(source)?;
    let Some(container) = spans
        .iter()
        .position(|s| is_element(s, OFFICE, "automatic-styles") && s.parent == Some(0))
    else {
        return Ok(source.to_vec());
    };
    let mut candidates = BTreeMap::new();
    for i in children(&spans, container, STYLE, "style") {
        if let Some(name) = attribute(&xml, &spans[i], b"style:name")?
            && name.starts_with(LITCHI_BREAK_STYLE)
            && attribute(&xml, &spans[i], b"style:display-name")?.is_none()
        {
            candidates.insert(name, i);
        }
    }
    let styles = part_xml(source, "styles.xml")?.unwrap_or_default();
    let mut edits = maps::unused(&xml, &styles, &spans, candidates)?;
    let all = spans
        .iter()
        .filter(|span| span.parent == Some(container))
        .count();
    if !edits.is_empty() && edits.len() == all {
        edits = vec![(spans[container].start..spans[container].end, Vec::new())];
    }
    splice_part(source, "content.xml", edits, max_output)
}

// ---------------------------------------------------------------------------
// Drawings

#[inline(never)]
fn cm(value: f64) -> String {
    // Retain a whole EMU through centimetres, including inch values from Excel.
    let rounded = (value * 1_000_000.0).round() / 1_000_000.0 + 0.0;
    format!("{rounded}cm")
}

// The page-only writer historically rounded lengths to thousandths.
fn drawing_cm(value: f64, standard: bool) -> String {
    if standard {
        cm(value)
    } else {
        format!("{}cm", (value * 1_000.).round() / 1_000.)
    }
}

/// The sheet's drawings of `kind`, in path order.
fn drawing_spans(
    xml: &str,
    spans: &[Span],
    sheet: &str,
    kind: DrawingKind,
) -> Result<Vec<drawing::Location>> {
    let table = select_sheet(xml, spans, sheet)?;
    let positions = cell_positions(xml, spans, table)?;
    Ok(drawing::locations(xml, spans, table, &positions)
        .filter(|loc| kind == loc.kind)
        .collect())
}

fn validate_geometry(frame: &[f64; 4]) -> Result<()> {
    if frame
        .iter()
        .any(|value| !value.is_finite() || value.abs() > 10_000.0)
        || frame[2] <= 0.0
        || frame[3] <= 0.0
    {
        return invalid("ODS drawing geometry is invalid");
    }
    Ok(())
}

/// Every `draw:name` of the sheet's drawings.
fn drawing_names(xml: &str, spans: &[Span], sheet: &str) -> Result<Vec<String>> {
    let table = select_sheet(xml, spans, sheet)?;
    Ok(spans
        .iter()
        .enumerate()
        .filter(|(index, span)| {
            span.namespace.as_deref() == Some(DRAW) && super::is_descendant(spans, *index, table)
        })
        .filter_map(|(_, span)| attribute(xml, span, b"draw:name").ok().flatten())
        .collect())
}

/// Add a picture frame or custom shape to the sheet's `table:shapes`;
/// returns the package and its position among the sheet's drawings of its
/// kind.
#[inline(never)]
pub(crate) fn add_drawing(
    source: &[u8],
    sheet: &str,
    spec: &DrawingSpec,
    placement: &drawing::Placement,
    standard: bool,
    max_output: usize,
) -> Result<(Vec<u8>, usize)> {
    let (xml, spans) = content(source)?;
    let table = select_sheet(&xml, &spans, sheet)?;
    validate_geometry(&spec.frame)?;
    if spec.name.is_empty() || drawing_names(&xml, &spans, sheet)?.contains(&spec.name) {
        return invalid("ODS drawing name is empty or already used on the sheet");
    }
    let picture = spec.image.is_some();
    let kind = if picture {
        DrawingKind::Picture
    } else {
        DrawingKind::Shape
    };
    let positions = drawing_spans(&xml, &spans, sheet, kind)?;
    let mut edits = Vec::new();
    let element = drawing_element(&xml, &spans, sheet, spec, placement, standard, &mut edits)?;
    let insertion = match placement.cell {
        Some(cell) => drawing::anchor::insert(&xml, &spans, table, cell, element, None)?,
        None => drawing::insert_drawing(&xml, &spans, table, element)?,
    };
    let position = positions.partition_point(|loc| {
        loc.role != drawing::Role::Nested && spans[loc.span].start < insertion.0.start
    });
    let split = positions.get(position).is_some_and(|loc| {
        loc.role != drawing::Role::Nested && spans[loc.span].start < insertion.0.end
    });
    edits.push(insertion);
    let bytes = splice_sheet(source, edits, max_output)?;
    let position = if split {
        drawing::inserted(&bytes, sheet, kind, &spec.name)?
    } else {
        position
    };
    Ok((bytes, position))
}

fn drawing_element(
    xml: &str,
    spans: &[Span],
    sheet: &str,
    spec: &DrawingSpec,
    placement: &drawing::Placement,
    standard: bool,
    edits: &mut Vec<Splice>,
) -> Result<String> {
    let cm = |v| drawing_cm(v, standard);
    let bind_local = |markup, prefix, uri| {
        if standard {
            bind_local(markup, prefix, uri)
        } else {
            bind(markup, xml, prefix, uri)
        }
    };
    let mut attributes = format!(
        " draw:name=\"{}\" svg:x=\"{}\" svg:y=\"{}\" svg:width=\"{}\" svg:height=\"{}\"",
        escape_xml(&spec.name),
        cm(spec.frame[0]),
        cm(spec.frame[1]),
        cm(spec.frame[2]),
        cm(spec.frame[3])
    );
    if let Some((row, column)) = spec.end_cell {
        attributes.push_str(&format!(
            " table:end-cell-address=\"{}\"",
            escape_xml(&address(sheet, (row, column, row, column)))
        ));
    }
    if placement.cell.is_some() && spec.end_cell.is_some() {
        attributes.push_str(r#" table:end-x="0cm" table:end-y="0cm""#);
    }
    if spec.image.is_none() && (spec.fill.is_some() || spec.line.is_some()) {
        let (_, names) = automatic_styles(xml, spans);
        let mut number = 1;
        let name = loop {
            let candidate = format!("{LITCHI_SHAPE_STYLE}{number}");
            number += 1;
            if !names.contains(&candidate) {
                break candidate;
            }
        };
        let mut graphic = String::new();
        match &spec.fill {
            Some(Some(color)) => graphic.push_str(&format!(
                " draw:fill=\"solid\" draw:fill-color=\"{}\"",
                escape_xml(color)
            )),
            Some(None) => graphic.push_str(" draw:fill=\"none\""),
            None => {},
        }
        match &spec.line {
            Some(Some((color, width))) => graphic.push_str(&format!(
                " draw:stroke=\"solid\" svg:stroke-color=\"{}\" svg:stroke-width=\"{}\"",
                escape_xml(color),
                escape_xml(width)
            )),
            Some(None) => graphic.push_str(" draw:stroke=\"none\""),
            None => {},
        }
        let markup = bind_local(
            bind_local(
                format!(
                    "<style:style style:name=\"{name}\" style:family=\"graphic\"><style:graphic-properties{graphic}/></style:style>"
                ),
                "draw",
                DRAW,
            ),
            "svg",
            SVG,
        );
        let markup = bind_local(markup, "style", STYLE);
        edits.push(append_automatic_styles(xml, spans, markup)?);
        attributes.push_str(&format!(" draw:style-name=\"{name}\""));
    }
    let mut body = String::new();
    if let Some(title) = &spec.title {
        body.push_str(&format!("<svg:title>{}</svg:title>", escape_xml(title)));
    }
    if let Some(description) = &spec.description {
        body.push_str(&format!("<svg:desc>{}</svg:desc>", escape_xml(description)));
    }
    let element = if let Some(image) = &spec.image {
        crate::document::validate_detached_resource_path(image)?;
        format!(
            "<draw:frame{attributes}><draw:image xlink:href=\"{}\" xlink:type=\"simple\" xlink:show=\"embed\" xlink:actuate=\"onLoad\"/>{body}</draw:frame>",
            escape_xml(image)
        )
    } else {
        let mut text = String::new();
        if let Some(value) = &spec.text {
            for line in value.split('\n') {
                if line.is_empty() {
                    text.push_str("<text:p/>");
                } else {
                    text.push_str(&format!(
                        "<text:p>{}</text:p>",
                        litchi_odf_common::text::inline(line)
                    ));
                }
            }
        }
        format!(
            "<draw:custom-shape{attributes}>{body}{text}{}</draw:custom-shape>",
            geometry::markup(spec.geometry.as_deref().unwrap_or("rectangle"))
        )
    };
    let mut element = element;
    for (prefix, namespace) in [
        ("draw", DRAW),
        ("svg", SVG),
        ("xlink", XLINK),
        ("text", TEXT),
        ("table", TABLE),
    ] {
        element = bind_local(element, prefix, namespace);
    }
    Ok(element)
}

/// Change a drawing's frame, end cell, name or alternative text.
#[inline(never)]
pub(crate) fn set_drawing(
    source: &[u8],
    sheet: &str,
    target: (DrawingKind, usize),
    change: &DrawingChange,
    picture: &drawing::Update,
    standard: bool,
    max_output: usize,
) -> Result<Vec<u8>> {
    let (xml, spans) = content(source)?;
    let (kind, index) = target;
    let drawings = drawing_spans(&xml, &spans, sheet, kind)?;
    let loc = drawings
        .get(index)
        .ok_or_else(|| invalid_error("ODS drawing is missing"))?;
    let standard = standard && loc.role != drawing::Role::Preview;
    let at = loc.span;
    if loc.role == drawing::Role::Preview
        && (picture.resource.is_some() || picture.title.is_some() || change.end_cell.is_some())
    {
        return Err(Error::Unsupported(drawing::PREVIEW.into()));
    }
    let span = &spans[at];
    let mut tag = xml
        .get(span.start..span.tag_end)
        .ok_or_else(|| invalid_error("ODS drawing tag is invalid"))?
        .to_owned();
    let original = tag.clone();
    let mut set = |key: &str, value: Option<&str>| -> Result<()> {
        let present = attribute(&xml, span, key.as_bytes())?.is_some();
        if !standard && !present && drawing::fields::has_alias(&xml, &spans, at, key)? {
            // Appending a second spelling of the same attribute corrupts XML.
            return Err(drawing::unsupported_prefixes());
        }
        tag = match value {
            Some(value) if standard && present => {
                super::replace_attribute_value(&tag, key, &escape_xml(value))?
            },
            _ => set_attr(&tag, key, value)?,
        };
        Ok(())
    };
    if let Some(frame) = change.frame {
        validate_geometry(&frame)?;
        for (name, value) in ["svg:x", "svg:y", "svg:width", "svg:height"]
            .iter()
            .zip(frame)
        {
            set(name, Some(&drawing_cm(value, standard)))?;
        }
    }
    if let Some(end) = change.end_cell {
        let value = end.map(|(row, column)| address(sheet, (row, column, row, column)));
        set("table:end-cell-address", value.as_deref())?;
        if end.is_none() {
            set("table:end-x", None)?;
            set("table:end-y", None)?;
        }
    }
    if let Some(name) = &change.name {
        let current = attribute(&xml, span, b"draw:name")?;
        if name.is_empty()
            || (current.as_deref() != Some(name.as_str())
                && drawing_names(&xml, &spans, sheet)?.contains(name))
        {
            return invalid("ODS drawing name is empty or already used on the sheet");
        }
        set("draw:name", Some(name))?;
    }
    let mut edits = Vec::new();
    if tag != original {
        edits.push((span.start..span.tag_end, tag.into_bytes()));
    }
    let mut append = String::new();
    for (local, change) in [("title", &picture.title), ("desc", &change.description)] {
        let Some(value) = change else { continue };
        let existing = drawing::direct(&spans, at, SVG, local).first().copied();
        if let Some(i) = existing {
            let child = &spans[i];
            if !standard {
                let markup = value.as_ref().map(|text| {
                    bind(
                        format!("<svg:desc>{}</svg:desc>", escape_xml(text)),
                        &xml,
                        "svg",
                        SVG,
                    )
                });
                edits.push((
                    child.start..child.end,
                    markup.unwrap_or_default().into_bytes(),
                ));
                continue;
            }
            edits.push(match value {
                None => (child.start..child.end, Vec::new()),
                Some(text) if is_self_closing_span(&xml, child)? => {
                    drawing::insert(&xml, child, child.close_start, escape_xml(text))?
                },
                Some(text) => (
                    child.start..child.end,
                    format!(
                        "{}{}{}",
                        &xml[child.start..child.tag_end],
                        escape_xml(text),
                        &xml[child.close_start..child.end]
                    )
                    .into_bytes(),
                ),
            });
        } else if let Some(text) = value {
            if is_self_closing_span(&xml, span)? {
                return invalid("ODS drawing element is empty");
            }
            let element = format!("<svg:{local}>{}</svg:{local}>", escape_xml(text));
            append.push_str(&if standard {
                bind_local(element, "svg", SVG)
            } else {
                bind(element, &xml, "svg", SVG)
            });
        }
    }
    if !append.is_empty() {
        // Excel reads a shape's description before the text and geometry.
        // Frame descriptions follow the image instead.
        let position = if !standard || kind == DrawingKind::Shape {
            drawing::direct(&spans, at, SVG, "title")
                .first()
                .map_or(span.tag_end, |&index| spans[index].end)
        } else {
            span.close_start
        };
        edits.push((position..position, append.into_bytes()));
    }
    if let Some(resource) = &picture.resource {
        return drawing::replace(source, &xml, &spans, at, resource.path(), edits, max_output);
    }
    splice_sheet(source, edits, max_output)
}

/// Remove a drawing (and the shapes container with its last child) and the
/// graphic style this editor wrote for it; return every representation for
/// the package-wide reference check.
pub(crate) fn remove_drawing(
    source: &[u8],
    sheet: &str,
    kind: DrawingKind,
    index: usize,
    standard: bool,
    max_output: usize,
) -> Result<(Vec<u8>, Vec<String>, bool)> {
    let (xml, spans) = content(source)?;
    let drawings = drawing_spans(&xml, &spans, sheet, kind)?;
    let loc = drawings
        .get(index)
        .ok_or_else(|| invalid_error("ODS drawing is missing"))?;
    let standard = standard && loc.role != drawing::Role::Preview;
    let at = loc.span;
    let span = &spans[at];
    let mut images = Vec::new();
    if !standard {
        if let Some(&i) = children(&spans, at, DRAW, "image").first()
            && let Some(href) = attribute(&xml, &spans[i], b"xlink:href")?
            && xml
                .matches(&format!(r#"xlink:href="{}""#, escape_xml(&href)))
                .nth(1)
                .is_none()
        {
            images.push(href);
        }
    } else {
        for (index, child) in drawing::descendants(&spans, at) {
            if is_element(child, DRAW, "image")
                && let Some(href) = super::resolved_attribute(&xml, &spans, index, XLINK, "href")?
            {
                images.push(href);
            }
        }
    }
    let parent = span
        .parent
        .ok_or_else(|| invalid_error("ODS drawing has no parent"))?;
    let siblings = spans
        .iter()
        .filter(|candidate| candidate.parent == Some(parent))
        .count();
    let range = if is_element(&spans[parent], TABLE, "shapes") && siblings == 1 {
        spans[parent].start..spans[parent].end
    } else {
        span.start..span.end
    };
    let mut edits = vec![(range, Vec::new())];
    drawing::release_styles(&xml, &spans, at, &mut edits);
    Ok((splice_sheet(source, edits, max_output)?, images, standard))
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn addresses_round_trip() {
        assert_eq!(
            parse_address("Sheet1.A1:Sheet1.C9"),
            Some((Some("Sheet1".to_owned()), (0, 0, 8, 2)))
        );
        assert_eq!(
            parse_address("'My Sheet'.B2"),
            Some((Some("My Sheet".to_owned()), (1, 1, 1, 1)))
        );
        assert_eq!(
            address("My Sheet", (0, 0, 8, 2)),
            "'My Sheet'.A1:'My Sheet'.C9"
        );
        assert_eq!(
            rectangles(&[(0, 0, 1), (1, 0, 1), (3, 2, 2)]),
            vec![(0, 0, 1, 1), (3, 2, 3, 2)]
        );
    }
}
