//! Streaming ODF worksheet parser and canonical table writer.

mod bands;
mod filters;
pub(crate) mod objects;

use super::{Cell, CellValue, Row, Sheet};
use super::{model::Merge, validation};
use crate::advanced::escape_attribute;
use crate::model::hyperlink::{Actuate, Link, Show};
use crate::model::source::CellRange;
use crate::model::structure::Visibility;
use litchi_core::{Error, Result, xml::escape_xml};
use litchi_odf_common::leniency::{ContentDefect, DefectLocation, ToleranceReport};
use litchi_odf_common::text::{push_control, space_count};
use litchi_odf_common::{ResolvedReader, XmlStreamLimits};
use quick_xml::{
    XmlVersion,
    encoding::Decoder,
    events::{BytesStart, Event},
    name::{Namespace, NamespaceResolver, ResolveResult},
    reader::NsReader,
};
use std::borrow::Cow;
use std::num::NonZeroUsize;

pub(crate) const OFFICE_NAMESPACE: &str = "urn:oasis:names:tc:opendocument:xmlns:office:1.0";
pub(crate) const TABLE_NAMESPACE: &str = "urn:oasis:names:tc:opendocument:xmlns:table:1.0";
pub(crate) const CALCEXT_NAMESPACE: &str =
    "urn:org:documentfoundation:names:experimental:calc:xmlns:calcext:1.0";
pub(crate) const TEXT_NAMESPACE: &str = "urn:oasis:names:tc:opendocument:xmlns:text:1.0";
pub(crate) const XLINK_NAMESPACE: &str = "http://www.w3.org/1999/xlink";
const MAX_XML_DEPTH: usize = 1_024;

#[derive(Clone, Copy, Debug, PartialEq, Eq)]
enum Kind {
    Root,
    Body,
    Workbook,
    DdeLink,
    DdeCache,
    Table,
    Row,
    Cell,
    ListItem,
    Text,
    ImageParent,
    Other,
}

#[derive(Clone, Copy, Debug, PartialEq, Eq, Hash)]
pub(crate) enum NamespaceKind {
    Office,
    Table,
    Text,
    Other,
}

struct Attributes {
    hidden: bool,
    validation: bool,
    name: Option<String>,
    style_name: Option<String>,
    template_name: Option<String>,
    style_usage: crate::model::structure::StyleUsage,
    default_cell_style_name: Option<String>,
    value: CellValue,
    degraded: Option<u16>,
    formula: Option<String>,
    range_source: Option<CellRange>,
    rows_repeated: usize,
    columns_repeated: usize,
    rows_spanned: usize,
    columns_spanned: usize,
    covered: bool,
}

impl Default for Attributes {
    fn default() -> Self {
        Self {
            hidden: false,
            validation: false,
            name: None,
            style_name: None,
            template_name: None,
            style_usage: crate::model::structure::StyleUsage::default(),
            default_cell_style_name: None,
            value: CellValue::Empty,
            degraded: None,
            formula: None,
            range_source: None,
            rows_repeated: 1,
            columns_repeated: 1,
            rows_spanned: 1,
            columns_spanned: 1,
            covered: false,
        }
    }
}

impl Attributes {
    /// Decode from a standalone reader; used by the historical inline loop in
    /// `parse_impl`, which predates the extracted handler.
    fn from_element(
        element: &BytesStart<'_>,
        reader: &NsReader<&[u8]>,
        covered: bool,
    ) -> Result<Self> {
        Self::from_resolved::<true>(element, reader.resolver(), reader.decoder(), covered)
    }

    fn from_resolved<const CHECK_DUPLICATES: bool>(
        element: &BytesStart<'_>,
        resolver: &NamespaceResolver,
        decoder: Decoder,
        covered: bool,
    ) -> Result<Self> {
        let mut result = Self {
            covered,
            ..Self::default()
        };
        let mut lexical = ValueAttributes::default();
        // OpenParse's ResolvedReader has checked the complete attribute list
        // before delivering this event. The standalone NsReader path performs
        // its duplicate check here. Both still decode and resolve every value.
        for raw in element.attributes().with_checks(CHECK_DUPLICATES) {
            let raw = raw
                .map_err(|error| Error::InvalidFormat(format!("invalid ODS attribute: {error}")))?;
            let (namespace, local) = resolver.resolve_attribute(raw.key);
            let local = local.as_ref();
            // Decode and normalize every attribute value, including values of
            // attributes this codec ignores: malformed entity and character
            // references are rejected here, ahead of the unknown-prefix error,
            // regardless of whether the value is consumed.  Only consumed
            // values are copied into an owned `String`.
            let value = raw
                .decoded_and_normalized_value(XmlVersion::Explicit1_0, decoder)
                .map_err(|error| {
                    Error::InvalidFormat(format!("invalid ODS attribute value: {error}"))
                })?;
            let namespace: &[u8] = match namespace {
                ResolveResult::Bound(Namespace(uri)) => uri,
                ResolveResult::Unbound => b"",
                ResolveResult::Unknown(prefix) => {
                    return Err(Error::InvalidFormat(format!(
                        "unbound ODS attribute prefix '{}'",
                        String::from_utf8_lossy(prefix.as_ref())
                    )));
                },
            };
            if namespace == TABLE_NAMESPACE.as_bytes() {
                match local {
                    b"content-validation-name" => result.validation = !value.is_empty(),
                    b"visibility" => {
                        result.hidden = matches!(value.as_ref(), "collapse" | "filter")
                    },
                    b"name" => set_unique(&mut result.name, value.into_owned(), "table:name")?,
                    b"style-name" => set_unique(
                        &mut result.style_name,
                        value.into_owned(),
                        "table:style-name",
                    )?,
                    b"template-name" => set_unique(
                        &mut result.template_name,
                        value.into_owned(),
                        "table:template-name",
                    )?,
                    b"use-first-row-styles" => set_unique(
                        &mut result.style_usage.use_first_row_styles,
                        parse_bool(&value, "table:use-first-row-styles")?,
                        "table:use-first-row-styles",
                    )?,
                    b"use-last-row-styles" => set_unique(
                        &mut result.style_usage.use_last_row_styles,
                        parse_bool(&value, "table:use-last-row-styles")?,
                        "table:use-last-row-styles",
                    )?,
                    b"use-first-column-styles" => set_unique(
                        &mut result.style_usage.use_first_column_styles,
                        parse_bool(&value, "table:use-first-column-styles")?,
                        "table:use-first-column-styles",
                    )?,
                    b"use-last-column-styles" => set_unique(
                        &mut result.style_usage.use_last_column_styles,
                        parse_bool(&value, "table:use-last-column-styles")?,
                        "table:use-last-column-styles",
                    )?,
                    b"use-banding-rows-styles" => set_unique(
                        &mut result.style_usage.use_banding_row_styles,
                        parse_bool(&value, "table:use-banding-rows-styles")?,
                        "table:use-banding-rows-styles",
                    )?,
                    b"use-banding-columns-styles" => set_unique(
                        &mut result.style_usage.use_banding_column_styles,
                        parse_bool(&value, "table:use-banding-columns-styles")?,
                        "table:use-banding-columns-styles",
                    )?,
                    b"default-cell-style-name" => {
                        result.default_cell_style_name = Some(value.into_owned())
                    },
                    b"formula" => result.formula = Some(value.into_owned()),
                    b"number-rows-repeated" => {
                        result.rows_repeated = positive(&value, "number-rows-repeated")?;
                    },
                    b"number-columns-repeated" => {
                        result.columns_repeated = positive(&value, "number-columns-repeated")?;
                    },
                    b"number-rows-spanned" => {
                        result.rows_spanned = positive(&value, "number-rows-spanned")?;
                    },
                    b"number-columns-spanned" => {
                        result.columns_spanned = positive(&value, "number-columns-spanned")?;
                    },
                    _ => {},
                }
            } else if namespace == OFFICE_NAMESPACE.as_bytes() {
                match local {
                    b"string-value" => lexical.string_value = Some(value),
                    b"value-type" => lexical.value_type = Some(value),
                    b"value" => lexical.value = Some(value),
                    b"date-value" => lexical.date_value = Some(value),
                    b"time-value" => lexical.time_value = Some(value),
                    b"boolean-value" => lexical.boolean_value = Some(value),
                    b"currency" => lexical.currency = Some(value),
                    _ => {},
                }
            }
        }
        (result.value, result.degraded) = lexical.decode();
        Ok(result)
    }

    fn cell(self, text: String, hyperlinks: Vec<Link>) -> Result<(Cell, Option<u16>)> {
        // Keep the explicit value separate from the displayed paragraphs.
        // A set of the displayed text must also fix a stale string-value.
        let mut text = text;
        let value = match self.value {
            CellValue::Text(value) if !value.is_empty() => {
                if text.is_empty() {
                    text.clone_from(&value);
                }
                CellValue::Text(value)
            },
            CellValue::Empty if !text.is_empty() => CellValue::Text(text.clone()),
            CellValue::Text(_) => CellValue::Text(text.clone()),
            value => value,
        };
        let mut cell = Cell::repeated(value, text, self.columns_repeated)?;
        cell.formula = self.formula;
        cell.style_name = self.style_name;
        cell.hyperlinks = hyperlinks;
        cell.range_source = self.range_source;
        cell.merge = if self.covered {
            Merge::Covered
        } else if self.rows_spanned != 1 || self.columns_spanned != 1 {
            Merge::Span {
                rows: NonZeroUsize::new(self.rows_spanned).ok_or_else(|| {
                    Error::InvalidFormat("table:number-rows-spanned must be positive".to_string())
                })?,
                columns: NonZeroUsize::new(self.columns_spanned).ok_or_else(|| {
                    Error::InvalidFormat(
                        "table:number-columns-spanned must be positive".to_string(),
                    )
                })?,
            }
        } else {
            Merge::None
        };
        Ok((cell, self.degraded))
    }
}

/// Keep normalized values borrowed until the whole tag has been checked.
/// This preserves attribute order independence and the last alias of each
/// value. Only lexical values retained by the model need an owned string.
#[derive(Default)]
struct ValueAttributes<'a> {
    value_type: Option<Cow<'a, str>>,
    string_value: Option<Cow<'a, str>>,
    value: Option<Cow<'a, str>>,
    date_value: Option<Cow<'a, str>>,
    time_value: Option<Cow<'a, str>>,
    boolean_value: Option<Cow<'a, str>>,
    currency: Option<Cow<'a, str>>,
}

impl ValueAttributes<'_> {
    fn decode(self) -> (CellValue, Option<u16>) {
        let mut degraded = None;
        let mut degrade = |kind: &str, raw: Option<Cow<'_, str>>, context: u16| {
            degraded = Some(context);
            CellValue::Unknown {
                kind: kind.to_string(),
                value: raw.map(Cow::into_owned),
            }
        };
        let value_type = self.value_type.as_deref();
        let value = match value_type {
            None if self.string_value.is_none() => CellValue::Empty,
            None | Some("string") => {
                CellValue::Text(self.string_value.unwrap_or_default().into_owned())
            },
            Some(kind @ ("float" | "double" | "decimal")) => {
                match finite_float(self.value.as_deref()) {
                    Some(value) => CellValue::Number(value),
                    None => degrade(kind, self.value, CELL_VALUE_FLOAT),
                }
            },
            Some(kind @ "currency") => match finite_float(self.value.as_deref()) {
                Some(value) => CellValue::Currency {
                    value,
                    currency: self.currency.map(Cow::into_owned).unwrap_or_default(),
                },
                None => degrade(kind, self.value, CELL_VALUE_CURRENCY),
            },
            Some(kind @ "percentage") => match finite_float(self.value.as_deref()) {
                Some(value) => CellValue::Percentage(value),
                None => degrade(kind, self.value, CELL_VALUE_PERCENTAGE),
            },
            Some(kind @ "boolean") => {
                let raw = self.boolean_value.or(self.value);
                match raw.as_deref().and_then(boolean_lexical) {
                    Some(value) => CellValue::Boolean(value),
                    None => degrade(kind, raw, CELL_VALUE_BOOLEAN),
                }
            },
            Some(kind @ "date") => match self.date_value.or(self.value) {
                Some(value) => CellValue::Date(value.into_owned()),
                None => degrade(kind, None, CELL_VALUE_DATE),
            },
            Some(kind @ "time") => match self.time_value.or(self.value) {
                Some(value) => CellValue::Time(value.into_owned()),
                None => degrade(kind, None, CELL_VALUE_TIME),
            },
            Some(kind) => CellValue::Unknown {
                kind: kind.to_string(),
                value: self
                    .value
                    .or(self.date_value)
                    .or(self.time_value)
                    .map(Cow::into_owned),
            },
        };
        (value, degraded)
    }
}

/// [`ContentDefect::CellValueUnparseable`] contexts: the declared value type.
const CELL_VALUE_FLOAT: u16 = 0;
const CELL_VALUE_CURRENCY: u16 = 1;
const CELL_VALUE_PERCENTAGE: u16 = 2;
const CELL_VALUE_BOOLEAN: u16 = 3;
const CELL_VALUE_DATE: u16 = 4;
const CELL_VALUE_TIME: u16 = 5;

/// Read a finite `xsd:double` cell value, or `None` when it is absent or
/// unreadable.
fn finite_float(value: Option<&str>) -> Option<f64> {
    value
        .and_then(|value| value.parse::<f64>().ok())
        .filter(|value| value.is_finite())
}

/// Read an `xsd:boolean` cell value, or `None` when it is unreadable.
fn boolean_lexical(value: &str) -> Option<bool> {
    match value {
        "true" | "1" => Some(true),
        "false" | "0" => Some(false),
        _ => None,
    }
}

/// The logical location of the next cell appended to `row`, which is the
/// next row of `sheet`, itself sheet number `sheet_index`.
fn next_cell_location(
    sheet_index: usize,
    sheet: Option<&Sheet>,
    row: Option<&Row>,
) -> DefectLocation {
    let saturate = |value: usize| u64::try_from(value).unwrap_or(u64::MAX);
    let row_index = sheet.map_or(0, |sheet| {
        sheet
            .rows
            .iter()
            .fold(0usize, |total, row| total.saturating_add(row.repeat()))
    });
    DefectLocation::Cell {
        sheet: u32::try_from(sheet_index).unwrap_or(u32::MAX),
        row: saturate(row_index),
        column: saturate(row.map_or(0, Row::logical_cell_count)),
    }
}

/// Record a degraded cell value at the location of the cell being appended.
fn record_degraded_cell(
    tolerance: &mut ToleranceReport,
    degraded: Option<u16>,
    sheet_index: usize,
    sheet: Option<&Sheet>,
    row: Option<&Row>,
) {
    if let Some(context) = degraded {
        tolerance.record_at(
            ContentDefect::CellValueUnparseable,
            context,
            next_cell_location(sheet_index, sheet, row),
        );
    }
}

struct OpenCell {
    attributes: Attributes,
    text: String,
    paragraph_count: usize,
    paragraph_open: bool,
    text_depth: usize,
    hyperlinks: Vec<Link>,
    open_hyperlink: Option<OpenHyperlink>,
    ignored_anchor_depth: usize,
    /// The elements open inside an `office:annotation` of the cell, the
    /// annotation itself included: an annotation's creator, date and
    /// paragraphs are the note, not the cell's text.
    annotation_depth: usize,
    /// Elements inside a `text:note` are a footnote/endnote story, not the
    /// cell's displayed text. The worksheet model has no note projection, so
    /// this subtree is validated and skipped.
    note_depth: usize,
}

struct OpenHyperlink {
    link: Link,
    start: usize,
}

impl OpenCell {
    /// Track an element opened inside the cell.
    fn enter(&mut self, namespace: NamespaceKind, local: &[u8]) -> Result<()> {
        if self.annotation_depth > 0
            || (namespace == NamespaceKind::Office && local == b"annotation")
        {
            self.annotation_depth = self.annotation_depth.checked_add(1).ok_or_else(|| {
                Error::InvalidFormat("ODS cell annotation depth overflows usize".to_string())
            })?;
        }
        if self.note_depth > 0 || (namespace == NamespaceKind::Text && local == b"note") {
            self.note_depth = self.note_depth.checked_add(1).ok_or_else(|| {
                Error::InvalidFormat("ODS cell note depth overflows usize".to_string())
            })?;
        }
        Ok(())
    }

    /// Track an element closed inside the cell.
    fn leave(&mut self) {
        self.annotation_depth = self.annotation_depth.saturating_sub(1);
        self.note_depth = self.note_depth.saturating_sub(1);
    }

    fn start_text(
        &mut self,
        local: &[u8],
        parent: Option<Kind>,
        element: &BytesStart<'_>,
        resolver: &NamespaceResolver,
        decoder: Decoder,
        expansion: &mut usize,
    ) -> Result<()> {
        if self.annotation_depth > 0 || self.note_depth > 0 {
            return Ok(());
        }
        if matches!(local, b"p" | b"h") {
            if matches!(parent, Some(Kind::Cell | Kind::ListItem)) {
                if self.paragraph_count > 0 {
                    self.reserve(1)?;
                    self.text.push('\n');
                }
                self.paragraph_count = self.paragraph_count.checked_add(1).ok_or_else(|| {
                    Error::InvalidFormat("ODS cell paragraph count overflows usize".to_string())
                })?;
                self.paragraph_open = true;
            } else if self.paragraph_open {
                return Err(Error::InvalidFormat(
                    "ODS cell paragraphs cannot be nested".to_string(),
                ));
            }
        } else if local == b"a" {
            if self.open_hyperlink.is_some() {
                return Err(Error::InvalidFormat(
                    "ODS cell hyperlinks must be direct text:p children and cannot nest"
                        .to_string(),
                ));
            }
            if self.paragraph_open
                && self.ignored_anchor_depth == 0
                && parent == Some(Kind::Text)
                && self.text_depth == 1
            {
                let link = parse_link(element, resolver, decoder)?;
                self.open_hyperlink = Some(OpenHyperlink {
                    link,
                    start: self.text.len(),
                });
            } else {
                self.ignored_anchor_depth =
                    self.ignored_anchor_depth.checked_add(1).ok_or_else(|| {
                        Error::InvalidFormat(
                            "ODS cell ignored hyperlink nesting overflows usize".to_string(),
                        )
                    })?;
            }
        } else if self.paragraph_open && matches!(local, b"s" | b"tab" | b"line-break") {
            self.control(local, element, resolver, decoder, expansion)?;
        } else if self.open_hyperlink.is_some() && local != b"span" {
            return Err(Error::InvalidFormat(
                "ODS cell hyperlinks may contain only text and spans".to_string(),
            ));
        }
        self.text_depth = self.text_depth.checked_add(1).ok_or_else(|| {
            Error::InvalidFormat("ODS cell inline text depth overflows usize".to_string())
        })?;
        Ok(())
    }

    fn control(
        &mut self,
        local: &[u8],
        element: &BytesStart<'_>,
        resolver: &NamespaceResolver,
        decoder: Decoder,
        expansion: &mut usize,
    ) -> Result<()> {
        let (ch, count) = match local {
            // A damaged count stands for a single space.
            b"s" => (' ', space_count(element, resolver, decoder).unwrap_or(1)),
            b"tab" => ('\t', 1),
            _ => ('\n', 1),
        };
        if count > *expansion {
            return Err(Error::InvalidFormat(
                "ODS space expansion exceeds the document limit".into(),
            ));
        }
        self.reserve(count)?;
        push_control(&mut self.text, ch, count, expansion)
    }

    fn handle_empty_text(
        &mut self,
        local: &[u8],
        parent: Option<Kind>,
        element: &BytesStart<'_>,
        resolver: &NamespaceResolver,
        decoder: Decoder,
        expansion: &mut usize,
    ) -> Result<()> {
        if self.paragraph_open
            && self.annotation_depth == 0
            && self.note_depth == 0
            && matches!(local, b"s" | b"tab" | b"line-break")
        {
            return self.control(local, element, resolver, decoder, expansion);
        }
        self.start_text(local, parent, element, resolver, decoder, expansion)?;
        self.end_text(local)
    }

    fn reserve(&mut self, extra: usize) -> Result<()> {
        if extra > validation::MAX_TEXT_BYTES.saturating_sub(self.text.len()) {
            return Err(Error::InvalidFormat(
                "ODS cell text exceeds the worksheet text safety limit".to_string(),
            ));
        }
        // A short initial fragment is often followed by inline controls.
        // Reserve enough for the rest of a small cell on its first allocation.
        let extra = if self.text.capacity() == 0 {
            extra.max(16)
        } else {
            extra
        };
        self.text
            .try_reserve(extra)
            .map_err(|_| Error::InvalidFormat("ODS cell text allocation failed".to_string()))
    }

    /// Append character data of a paragraph. Calc keeps the raw white space
    /// of a cell and so does this; indentation between the paragraphs is not
    /// text. Both readers consume UTF-8 XML, where only CR and CRLF need XML
    /// line ending normalization.
    fn append_data(&mut self, raw: &[u8]) -> Result<()> {
        if !self.in_paragraph_text() {
            return Ok(());
        }
        self.reserve(raw.len())?;
        if let [byte @ b' '..=b'~'] = raw {
            self.text.push(char::from(*byte));
            return Ok(());
        }
        let value = std::str::from_utf8(raw)
            .map_err(|error| Error::InvalidFormat(format!("invalid ODS cell text: {error}")))?;
        let mut lines = value.split('\r');
        self.text.push_str(lines.next().unwrap_or_default());
        for line in lines {
            self.text.push('\n');
            self.text.push_str(line.strip_prefix('\n').unwrap_or(line));
        }
        Ok(())
    }

    fn append_reference(&mut self, reference: &[u8]) -> Result<()> {
        let character = crate::xml_reference::decode(reference).map_err(|error| {
            Error::InvalidFormat(format!("invalid ODS XML character reference: {error}"))
        })?;
        // A referenced CR is data, not a line ending to normalize.
        if self.in_paragraph_text() {
            self.reserve(character.len_utf8())?;
            self.text.push(character);
        }
        Ok(())
    }

    fn in_paragraph_text(&self) -> bool {
        self.paragraph_open && self.annotation_depth == 0 && self.note_depth == 0
    }

    fn end_text(&mut self, local: &[u8]) -> Result<()> {
        if self.annotation_depth > 0 || self.note_depth > 0 {
            return Ok(());
        }
        if local == b"a" {
            if let Some(mut open) = self.open_hyperlink.take() {
                let range = open.start..self.text.len();
                let anchor = self.text.get(range.clone()).ok_or_else(|| {
                    Error::InvalidFormat("ODS hyperlink range is not valid UTF-8".to_string())
                })?;
                open.link.text = anchor.to_owned();
                open.link.set_range(range);
                open.link.validate_storage()?;
                if self.hyperlinks.len() >= validation::MAX_PHYSICAL_RUNS {
                    return Err(Error::InvalidFormat(format!(
                        "ODS cell exceeds the {} hyperlink safety limit",
                        validation::MAX_PHYSICAL_RUNS
                    )));
                }
                self.hyperlinks.try_reserve(1).map_err(|_error| {
                    Error::InvalidFormat("ODS cell hyperlink allocation failed".to_string())
                })?;
                self.hyperlinks.push(open.link);
            } else if self.ignored_anchor_depth > 0 {
                self.ignored_anchor_depth -= 1;
            }
        }
        if self.text_depth == 0 {
            return Err(Error::InvalidFormat(
                "ODS cell text element depth underflow".to_string(),
            ));
        }
        self.text_depth -= 1;
        if matches!(local, b"p" | b"h") && self.paragraph_open {
            if self.open_hyperlink.is_some() {
                return Err(Error::InvalidFormat(
                    "ODS cell paragraph closed while a hyperlink is open".to_string(),
                ));
            }
            self.paragraph_open = false;
        }
        Ok(())
    }
}

fn reserve_parser_push<T>(
    collection: &mut Vec<T>,
    kind: &str,
    allocation_error: &str,
) -> Result<()> {
    let limit = validation::MAX_PHYSICAL_RUNS;
    if collection.len() >= limit {
        return Err(Error::InvalidFormat(format!(
            "ODS {kind} count exceeds the {limit} safety limit"
        )));
    }
    collection
        .try_reserve(1)
        .map_err(|_| Error::InvalidFormat(allocation_error.to_string()))?;
    Ok(())
}

/// Parse all direct spreadsheet tables from an ODS content part.
///
/// The content repairs (unparseable cell values) are not returned: callers
/// re-read content whose repairs the owning document already recorded at
/// open, or an editor's own output. A read that owns no such report uses
/// [`parse_recording`].
pub(crate) fn parse(xml: &str) -> Result<Vec<Sheet>> {
    parse_with_xml_limits(xml, XmlStreamLimits::owner_default_value())
}

/// Parse a worksheet graph under the raw XML policy retained by an opened
/// package owner.
pub(crate) fn parse_with_xml_limits(xml: &str, xml_limits: XmlStreamLimits) -> Result<Vec<Sheet>> {
    parse_impl(xml, &mut ToleranceReport::default(), xml_limits, false)
}

/// Parse a worksheet graph and retain content repairs under the owner's XML
/// policy.
pub(crate) fn parse_recording_with_xml_limits(
    xml: &str,
    tolerance: &mut ToleranceReport,
    xml_limits: XmlStreamLimits,
) -> Result<Vec<Sheet>> {
    parse_impl(xml, tolerance, xml_limits, false)
}

/// Display cells for an export which renders the drawings separately.
///
/// # Errors
///
/// Returns worksheet XML, value and resource errors.
pub fn display_sheets(xml: &str, limits: XmlStreamLimits) -> Result<Vec<Sheet>> {
    parse_impl(xml, &mut ToleranceReport::default(), limits, true)
}

/// Shared worksheet parse over one dedicated reader.
///
/// This standalone path intentionally keeps the historical inline event loop
/// for latency parity on non-fused callers (eager open, commit readback); the
/// fused open parse drives the equivalent [`WorksheetHandler`] instead.
fn parse_impl(
    xml: &str,
    tolerance: &mut ToleranceReport,
    xml_limits: XmlStreamLimits,
    skip_picture_text: bool,
) -> Result<Vec<Sheet>> {
    validation::validate_content_xml_size(xml)?;
    let mut reader = NsReader::from_str(xml);
    reader.config_mut().check_end_names = true;
    reader.config_mut().trim_text(false);
    let mut stack = Vec::<Kind>::new();
    let mut dde_cache_depth = None;
    let mut sheets = Vec::new();
    let mut current_sheet: Option<Sheet> = None;
    let mut current_row: Option<Row> = None;
    let mut current_cell: Option<OpenCell> = None;
    let mut expansion = validation::MAX_CONTENT_XML_BYTES;

    loop {
        let (namespace, event) = reader
            .read_resolved_event()
            .map_err(|error| Error::InvalidFormat(format!("invalid ODS XML: {error}")))?;
        if skip_picture_text
            && current_cell.is_some()
            && let Event::Start(tag) = &event
            && let ResolveResult::Bound(Namespace(ns)) = &namespace
            && ((*ns == OFFICE_NAMESPACE.as_bytes() && tag.local_name().as_ref() == b"binary-data")
                || (*ns == litchi_odf_common::namespace::SVGNS.as_bytes()
                    && matches!(tag.local_name().as_ref(), b"title" | b"desc")))
        {
            reader
                .read_to_end(tag.name())
                .map_err(|error| Error::InvalidFormat(error.to_string()))?;
            continue;
        }
        let namespace = namespace_kind(&namespace);
        match event {
            Event::Start(element) => {
                if stack.len() >= MAX_XML_DEPTH {
                    return Err(Error::InvalidFormat(format!(
                        "ODS worksheet XML nesting exceeds {MAX_XML_DEPTH} elements"
                    )));
                }
                let local = element.local_name();
                let parent = stack.last().copied();
                if is_cell_range_source(namespace, local.as_ref()) {
                    return Err(Error::InvalidFormat(
                        "table:cell-range-source must be an empty direct cell child".to_string(),
                    ));
                }
                if let Some(cell) = current_cell.as_mut() {
                    cell.enter(namespace, local.as_ref())?;
                }
                let mut kind = classify(namespace, local.as_ref());
                if dde_cache_depth.is_some() {
                    kind = Kind::Other;
                } else if kind == Kind::Table && stack.last() == Some(&Kind::DdeLink) {
                    kind = Kind::DdeCache;
                    dde_cache_depth = Some(stack.len() + 1);
                }
                match kind {
                    Kind::Root => {},
                    Kind::Body | Kind::Workbook | Kind::DdeLink | Kind::DdeCache => {},
                    Kind::Other | Kind::ImageParent | Kind::ListItem => {
                        if current_cell
                            .as_ref()
                            .is_some_and(|cell| cell.open_hyperlink.is_some())
                        {
                            return Err(Error::InvalidFormat(
                                "ODS cell refuses foreign or unsupported markup".to_string(),
                            ));
                        }
                    },
                    Kind::Text => {
                        if let Some(cell) = current_cell.as_mut() {
                            cell.start_text(
                                local.as_ref(),
                                parent,
                                &element,
                                reader.resolver(),
                                reader.decoder(),
                                &mut expansion,
                            )?;
                        }
                    },
                    Kind::Table => {
                        if stack.last() != Some(&Kind::Workbook) {
                            return Err(Error::InvalidFormat(
                                "table:table must be a direct child of office:spreadsheet"
                                    .to_string(),
                            ));
                        }
                        if current_sheet.is_some() {
                            return Err(Error::InvalidFormat(
                                "ODS worksheet parser encountered a nested table".to_string(),
                            ));
                        }
                        let attributes = Attributes::from_element(&element, &reader, false)?;
                        current_sheet = Some(Sheet {
                            name: attributes.name.unwrap_or_else(|| "Sheet1".to_string()),
                            rows: Vec::new(),
                            style_name: attributes.style_name,
                            template_name: attributes.template_name,
                            style_usage: attributes.style_usage,
                            title: None,
                            description: None,
                        });
                    },
                    Kind::Row => {
                        if current_sheet.is_none() || current_row.is_some() {
                            return Err(Error::InvalidFormat(
                                "table:table-row is outside a worksheet row context".to_string(),
                            ));
                        }
                        let attributes = Attributes::from_element(&element, &reader, false)?;
                        current_row = Some(Row {
                            cells: Vec::new(),
                            style_name: attributes.style_name,
                            default_cell_style_name: attributes.default_cell_style_name,
                            repeat: NonZeroUsize::new(attributes.rows_repeated).ok_or_else(
                                || {
                                    Error::InvalidFormat(
                                        "table:number-rows-repeated must be positive".to_string(),
                                    )
                                },
                            )?,
                        });
                    },
                    Kind::Cell => {
                        if current_row.is_none() || current_cell.is_some() {
                            return Err(Error::InvalidFormat(
                                "table cell is outside a worksheet row context".to_string(),
                            ));
                        }
                        current_cell = Some(OpenCell {
                            attributes: Attributes::from_element(
                                &element,
                                &reader,
                                is_covered(namespace, local.as_ref()),
                            )?,
                            text: String::new(),
                            paragraph_count: 0,
                            paragraph_open: false,
                            text_depth: 0,
                            hyperlinks: Vec::new(),
                            open_hyperlink: None,
                            ignored_anchor_depth: 0,
                            annotation_depth: 0,
                            note_depth: 0,
                        });
                    },
                }
                stack.try_reserve(1).map_err(|_| {
                    Error::InvalidFormat("ODS worksheet XML stack allocation failed".to_string())
                })?;
                stack.push(kind);
            },
            Event::Empty(element) => {
                if stack.len() >= MAX_XML_DEPTH {
                    return Err(Error::InvalidFormat(format!(
                        "ODS worksheet XML nesting exceeds {MAX_XML_DEPTH} elements"
                    )));
                }
                let local = element.local_name();
                if is_cell_range_source(namespace, local.as_ref()) {
                    if stack.last() != Some(&Kind::Cell) {
                        return Err(Error::InvalidFormat(
                            "table:cell-range-source must be a direct cell child".to_string(),
                        ));
                    }
                    let source =
                        parse_cell_range_source(&element, reader.resolver(), reader.decoder())?;
                    let cell = current_cell.as_mut().ok_or_else(|| {
                        Error::InvalidFormat("table:cell-range-source has no open cell".to_string())
                    })?;
                    if cell.attributes.range_source.replace(source).is_some() {
                        return Err(Error::InvalidFormat(
                            "ODS cell has duplicate table:cell-range-source declarations"
                                .to_string(),
                        ));
                    }
                    continue;
                }
                let mut kind = classify(namespace, local.as_ref());
                if dde_cache_depth.is_some() {
                    kind = Kind::Other;
                } else if kind == Kind::Table && stack.last() == Some(&Kind::DdeLink) {
                    kind = Kind::DdeCache;
                }
                match kind {
                    Kind::Table => {
                        if stack.last() != Some(&Kind::Workbook) {
                            return Err(Error::InvalidFormat(
                                "table:table must be a direct child of office:spreadsheet"
                                    .to_string(),
                            ));
                        }
                        let attributes = Attributes::from_element(&element, &reader, false)?;
                        let sheet = Sheet {
                            name: attributes.name.unwrap_or_else(|| "Sheet1".to_string()),
                            rows: Vec::new(),
                            style_name: attributes.style_name,
                            template_name: attributes.template_name,
                            style_usage: attributes.style_usage,
                            title: None,
                            description: None,
                        };
                        reserve_parser_push(
                            &mut sheets,
                            "sheet",
                            "ODS worksheet sheet allocation failed",
                        )?;
                        sheets.push(sheet);
                    },
                    Kind::Row => {
                        let attributes = Attributes::from_element(&element, &reader, false)?;
                        let sheet = current_sheet.as_mut().ok_or_else(|| {
                            Error::InvalidFormat(
                                "empty table row is outside a worksheet".to_string(),
                            )
                        })?;
                        let row = Row {
                            cells: Vec::new(),
                            style_name: attributes.style_name,
                            default_cell_style_name: attributes.default_cell_style_name,
                            repeat: NonZeroUsize::new(attributes.rows_repeated).ok_or_else(
                                || {
                                    Error::InvalidFormat(
                                        "table:number-rows-repeated must be positive".to_string(),
                                    )
                                },
                            )?,
                        };
                        reserve_parser_push(
                            &mut sheet.rows,
                            "sheet row",
                            "ODS worksheet row allocation failed",
                        )?;
                        sheet.rows.push(row);
                    },
                    Kind::Cell => {
                        if current_row.is_none() {
                            return Err(Error::InvalidFormat(
                                "empty table cell is outside a worksheet row".to_string(),
                            ));
                        }
                        let attributes = Attributes::from_element(
                            &element,
                            &reader,
                            is_covered(namespace, local.as_ref()),
                        )?;
                        let (cell, degraded) = attributes.cell(String::new(), Vec::new())?;
                        record_degraded_cell(
                            tolerance,
                            degraded,
                            sheets.len(),
                            current_sheet.as_ref(),
                            current_row.as_ref(),
                        );
                        let row = current_row.as_mut().ok_or_else(|| {
                            Error::InvalidFormat(
                                "empty table cell is outside a worksheet row".to_string(),
                            )
                        })?;
                        reserve_parser_push(
                            &mut row.cells,
                            "row cell",
                            "ODS worksheet cell allocation failed",
                        )?;
                        row.cells.push(cell);
                    },
                    Kind::Text if current_cell.is_some() => {
                        let parent = stack.last().copied();
                        if let Some(cell) = current_cell.as_mut() {
                            cell.handle_empty_text(
                                local.as_ref(),
                                parent,
                                &element,
                                reader.resolver(),
                                reader.decoder(),
                                &mut expansion,
                            )?;
                        }
                    },
                    Kind::Other | Kind::ImageParent | Kind::ListItem => {
                        if current_cell
                            .as_ref()
                            .is_some_and(|cell| cell.open_hyperlink.is_some())
                        {
                            return Err(Error::InvalidFormat(
                                "ODS cell refuses foreign or unsupported markup".to_string(),
                            ));
                        }
                    },
                    Kind::Root
                    | Kind::Body
                    | Kind::Workbook
                    | Kind::DdeLink
                    | Kind::DdeCache
                    | Kind::Text => {},
                }
            },
            Event::Text(text) => {
                if let Some(cell) = current_cell.as_mut() {
                    cell.append_data(text.as_ref())?;
                }
            },
            Event::CData(text) => {
                if let Some(cell) = current_cell.as_mut() {
                    cell.append_data(text.as_ref())?;
                }
            },
            Event::GeneralRef(reference) => {
                if let Some(cell) = current_cell.as_mut() {
                    cell.append_reference(reference.as_ref())?;
                } else {
                    crate::xml_reference::decode(reference.as_ref()).map_err(|error| {
                        Error::InvalidFormat(format!(
                            "invalid ODS XML character reference: {error}"
                        ))
                    })?;
                }
            },
            Event::End(element) => {
                let kind = stack.pop().ok_or_else(|| {
                    Error::InvalidFormat("ODS XML element stack underflow".to_string())
                })?;
                if kind == Kind::DdeCache {
                    dde_cache_depth = None;
                }
                if kind == Kind::Text
                    && let Some(cell) = current_cell.as_mut()
                {
                    cell.end_text(element.local_name().as_ref())?;
                }
                if kind != Kind::Cell
                    && let Some(cell) = current_cell.as_mut()
                {
                    cell.leave();
                }
                match kind {
                    Kind::Cell => {
                        let open = current_cell.take().ok_or_else(|| {
                            Error::InvalidFormat("ODS cell close has no open cell".to_string())
                        })?;
                        if current_row.is_none() {
                            return Err(Error::InvalidFormat(
                                "ODS cell closed outside a row".to_string(),
                            ));
                        }
                        let (cell, degraded) = open.attributes.cell(open.text, open.hyperlinks)?;
                        record_degraded_cell(
                            tolerance,
                            degraded,
                            sheets.len(),
                            current_sheet.as_ref(),
                            current_row.as_ref(),
                        );
                        let row = current_row.as_mut().ok_or_else(|| {
                            Error::InvalidFormat("ODS cell closed outside a row".to_string())
                        })?;
                        reserve_parser_push(
                            &mut row.cells,
                            "row cell",
                            "ODS worksheet cell allocation failed",
                        )?;
                        row.cells.push(cell);
                    },
                    Kind::Row => {
                        let row = current_row.take().ok_or_else(|| {
                            Error::InvalidFormat("ODS row close has no open row".to_string())
                        })?;
                        let sheet = current_sheet.as_mut().ok_or_else(|| {
                            Error::InvalidFormat("ODS row closed outside a sheet".to_string())
                        })?;
                        reserve_parser_push(
                            &mut sheet.rows,
                            "sheet row",
                            "ODS worksheet row allocation failed",
                        )?;
                        sheet.rows.push(row);
                    },
                    Kind::Table => {
                        let sheet = current_sheet.take().ok_or_else(|| {
                            Error::InvalidFormat("ODS table close has no open table".to_string())
                        })?;
                        reserve_parser_push(
                            &mut sheets,
                            "sheet",
                            "ODS worksheet sheet allocation failed",
                        )?;
                        sheets.push(sheet);
                    },
                    Kind::Root
                    | Kind::Body
                    | Kind::Workbook
                    | Kind::DdeLink
                    | Kind::DdeCache
                    | Kind::Text
                    | Kind::Other
                    | Kind::ImageParent
                    | Kind::ListItem => {},
                }
                let _ = element;
            },
            Event::Eof => break,
            Event::Comment(_) | Event::Decl(_) | Event::PI(_) | Event::DocType(_) => {},
        }
    }

    if !stack.is_empty()
        || current_sheet.is_some()
        || current_row.is_some()
        || current_cell.is_some()
    {
        return Err(Error::InvalidFormat(
            "ODS content ended with an unfinished worksheet object".to_string(),
        ));
    }
    apply_table_metadata(xml, &mut sheets, xml_limits)?;
    validation::validate_sheets(&sheets)?;
    Ok(sheets)
}

#[derive(Clone, Copy, Debug, PartialEq, Eq)]
enum TableMetadataKind {
    Title,
    Description,
}

struct OpenTableMetadata {
    sheet_index: usize,
    kind: TableMetadataKind,
    depth: usize,
    value: String,
}

/// Read direct `table:title` and `table:desc` children and report whether
/// this stream also contains an `office:meta` start tag.
///
/// The worksheet event loop deliberately treats unknown table children as
/// inert so that the old row model can continue to read producer documents.
/// These two text-only children are nevertheless part of the public worksheet
/// model, so they get a small bounded pass of their own.  The pass is strict
/// about the ODF shape and never evaluates or otherwise interprets text.
pub(crate) fn apply_table_metadata(
    xml: &str,
    sheets: &mut [Sheet],
    xml_limits: XmlStreamLimits,
) -> Result<bool> {
    // Keep metadata admission on the same normalized namespace reader as the
    // fused worksheet pass.  In particular, escaped namespace declaration
    // values must resolve semantically while the original source bytes remain
    // untouched for source-backed publication.
    let mut reader = ResolvedReader::from_xml(xml, xml_limits)?;
    reader.config_mut().check_end_names = true;
    reader.config_mut().trim_text(false);
    let mut stack = Vec::<Kind>::new();
    let mut has_document_metadata = false;
    let mut direct_table_count = 0usize;
    let mut open = None::<OpenTableMetadata>;

    loop {
        let (resolved, event) = reader.read_resolved_event().map_err(|error| {
            litchi_odf_common::map_resolved_reader_error(error, "invalid ODS XML")
        })?;
        let namespace = namespace_kind(&resolved);
        match event {
            Event::Start(element) => {
                let local = element.local_name();
                has_document_metadata |=
                    namespace == NamespaceKind::Office && local.as_ref() == b"meta";
                if open.is_some() {
                    return Err(Error::InvalidFormat(
                        "table:title and table:desc must contain text only".to_string(),
                    ));
                }
                let parent_is_spreadsheet = stack.last() == Some(&Kind::Workbook);
                let direct_table = namespace == NamespaceKind::Table
                    && local.as_ref() == b"table"
                    && parent_is_spreadsheet;
                if direct_table {
                    direct_table_count = direct_table_count.checked_add(1).ok_or_else(|| {
                        Error::InvalidFormat(
                            "ODS worksheet table count overflows usize".to_string(),
                        )
                    })?;
                }

                if namespace == NamespaceKind::Table && matches!(local.as_ref(), b"title" | b"desc")
                {
                    if !stack.ends_with(&[Kind::Workbook, Kind::Table]) {
                        return Err(Error::InvalidFormat(
                            "table:title and table:desc must be direct table children".to_string(),
                        ));
                    }
                    for raw in element.attributes().with_checks(true) {
                        let raw = raw.map_err(|error| {
                            Error::InvalidFormat(format!(
                                "invalid ODS table metadata attribute: {error}"
                            ))
                        })?;
                        if raw.key.as_ref() == b"xmlns" || raw.key.as_ref().starts_with(b"xmlns:") {
                            continue;
                        }
                        // Decode rejected attributes as well, matching the
                        // worksheet attribute policy before reporting shape.
                        raw.decoded_and_normalized_value(XmlVersion::Explicit1_0, reader.decoder())
                            .map_err(|error| {
                                Error::InvalidFormat(format!(
                                    "invalid ODS table metadata attribute value: {error}"
                                ))
                            })?;
                        return Err(Error::InvalidFormat(
                            "table:title and table:desc do not accept attributes".to_string(),
                        ));
                    }
                    let sheet_index = direct_table_count.checked_sub(1).ok_or_else(|| {
                        Error::InvalidFormat("ODS table metadata has no owning table".to_string())
                    })?;
                    if sheet_index >= sheets.len() {
                        return Err(Error::InvalidFormat(
                            "ODS table metadata has no parsed owning worksheet".to_string(),
                        ));
                    }
                    let kind = if local.as_ref() == b"title" {
                        TableMetadataKind::Title
                    } else {
                        TableMetadataKind::Description
                    };
                    let already_present = match kind {
                        TableMetadataKind::Title => sheets[sheet_index].title.is_some(),
                        TableMetadataKind::Description => sheets[sheet_index].description.is_some(),
                    };
                    if already_present {
                        return Err(Error::InvalidFormat(
                            "ODS worksheet has duplicate table:title or table:desc".to_string(),
                        ));
                    }
                    open = Some(OpenTableMetadata {
                        sheet_index,
                        kind,
                        depth: stack.len() + 1,
                        value: String::new(),
                    });
                }
                let kind = classify(namespace, local.as_ref());
                stack.try_reserve(1).map_err(|_| {
                    Error::InvalidFormat("ODS table metadata stack allocation failed".to_string())
                })?;
                stack.push(kind);
            },
            Event::Empty(element) => {
                let local = element.local_name();
                let parent_is_spreadsheet = stack.last() == Some(&Kind::Workbook);
                if namespace == NamespaceKind::Table
                    && local.as_ref() == b"table"
                    && parent_is_spreadsheet
                {
                    direct_table_count = direct_table_count.checked_add(1).ok_or_else(|| {
                        Error::InvalidFormat(
                            "ODS worksheet table count overflows usize".to_string(),
                        )
                    })?;
                }
                if open.is_some() {
                    return Err(Error::InvalidFormat(
                        "table:title and table:desc must contain text only".to_string(),
                    ));
                }
                if namespace == NamespaceKind::Table && matches!(local.as_ref(), b"title" | b"desc")
                {
                    if !stack.ends_with(&[Kind::Workbook, Kind::Table]) {
                        return Err(Error::InvalidFormat(
                            "table:title and table:desc must be direct table children".to_string(),
                        ));
                    }
                    for raw in element.attributes().with_checks(true) {
                        let raw = raw.map_err(|error| {
                            Error::InvalidFormat(format!(
                                "invalid ODS table metadata attribute: {error}"
                            ))
                        })?;
                        if raw.key.as_ref() == b"xmlns" || raw.key.as_ref().starts_with(b"xmlns:") {
                            continue;
                        }
                        raw.decoded_and_normalized_value(XmlVersion::Explicit1_0, reader.decoder())
                            .map_err(|error| {
                                Error::InvalidFormat(format!(
                                    "invalid ODS table metadata attribute value: {error}"
                                ))
                            })?;
                        return Err(Error::InvalidFormat(
                            "table:title and table:desc do not accept attributes".to_string(),
                        ));
                    }
                    let sheet_index = direct_table_count.checked_sub(1).ok_or_else(|| {
                        Error::InvalidFormat("ODS table metadata has no owning table".to_string())
                    })?;
                    if sheet_index >= sheets.len() {
                        return Err(Error::InvalidFormat(
                            "ODS table metadata has no parsed owning worksheet".to_string(),
                        ));
                    }
                    let kind = if local.as_ref() == b"title" {
                        TableMetadataKind::Title
                    } else {
                        TableMetadataKind::Description
                    };
                    let value = String::new();
                    match kind {
                        TableMetadataKind::Title => {
                            if sheets[sheet_index].title.replace(value).is_some() {
                                return Err(Error::InvalidFormat(
                                    "ODS worksheet has duplicate table:title".to_string(),
                                ));
                            }
                        },
                        TableMetadataKind::Description => {
                            if sheets[sheet_index].description.replace(value).is_some() {
                                return Err(Error::InvalidFormat(
                                    "ODS worksheet has duplicate table:desc".to_string(),
                                ));
                            }
                        },
                    }
                }
            },
            Event::Text(text) => {
                if let Some(metadata) = open.as_mut() {
                    let value = text.xml_content(XmlVersion::Explicit1_0).map_err(|error| {
                        Error::InvalidFormat(format!("invalid ODS table metadata text: {error}"))
                    })?;
                    append_table_metadata_text(&mut metadata.value, &value)?;
                }
            },
            Event::CData(text) => {
                if let Some(metadata) = open.as_mut() {
                    let value = text.decode().map_err(|error| {
                        Error::InvalidFormat(format!("invalid ODS table metadata text: {error}"))
                    })?;
                    append_table_metadata_text(&mut metadata.value, &value)?;
                }
            },
            Event::GeneralRef(reference) => {
                if let Some(metadata) = open.as_mut() {
                    let character =
                        crate::xml_reference::decode(reference.as_ref()).map_err(|error| {
                            Error::InvalidFormat(format!(
                                "invalid ODS table metadata character reference: {error}"
                            ))
                        })?;
                    let mut encoded = [0_u8; 4];
                    append_table_metadata_text(
                        &mut metadata.value,
                        character.encode_utf8(&mut encoded),
                    )?;
                } else {
                    crate::xml_reference::decode(reference.as_ref()).map_err(|error| {
                        Error::InvalidFormat(format!(
                            "invalid ODS XML character reference: {error}"
                        ))
                    })?;
                }
            },
            Event::End(element) => {
                stack.pop().ok_or_else(|| {
                    Error::InvalidFormat("ODS table metadata element stack underflow".to_string())
                })?;
                if let Some(metadata) = open.as_ref()
                    && metadata.depth == stack.len() + 1
                    && namespace == NamespaceKind::Table
                    && matches!(element.local_name().as_ref(), b"title" | b"desc")
                {
                    let metadata = open.take().expect("metadata was checked above");
                    validation::validate_text(
                        &metadata.value,
                        match metadata.kind {
                            TableMetadataKind::Title => "table title",
                            TableMetadataKind::Description => "table description",
                        },
                    )?;
                    match metadata.kind {
                        TableMetadataKind::Title => {
                            sheets[metadata.sheet_index].title = Some(metadata.value)
                        },
                        TableMetadataKind::Description => {
                            sheets[metadata.sheet_index].description = Some(metadata.value)
                        },
                    }
                }
            },
            Event::Eof => break,
            Event::Comment(_) | Event::Decl(_) | Event::PI(_) | Event::DocType(_) => {},
        }
    }
    if open.is_some() || !stack.is_empty() {
        return Err(Error::InvalidFormat(
            "ODS table metadata ended with an unfinished XML object".to_string(),
        ));
    }
    Ok(has_document_metadata)
}

fn append_table_metadata_text(output: &mut String, value: &str) -> Result<()> {
    let next = output.len().checked_add(value.len()).ok_or_else(|| {
        Error::InvalidFormat("ODS table metadata text length overflows usize".to_string())
    })?;
    if next > validation::MAX_TEXT_BYTES {
        return Err(Error::InvalidFormat(
            "ODS table metadata text exceeds the worksheet text safety limit".to_string(),
        ));
    }
    output.try_reserve(value.len()).map_err(|_| {
        Error::InvalidFormat("ODS table metadata text allocation failed".to_string())
    })?;
    output.push_str(value);
    Ok(())
}

/// Sparse logical column ranges with an explicit default style. Invalid
/// runs leave ordinary reads intact but cannot supply a formatting base.
#[derive(Clone, Debug, Default)]
pub(crate) struct ColumnDefaults {
    pub(crate) layout: LayoutIndex,
    runs: Vec<(usize, usize, usize, Option<String>)>,
}

// Sheet, logical start and end (exclusive), direct style and hidden flag.
type ColumnLayout = (usize, usize, usize, Option<String>, bool);

/// Sheet attributes, hidden physical rows and styled or hidden column runs
/// captured during the worksheet pass. Repetitions remain compact.
#[derive(Clone, Debug, Default)]
pub struct LayoutIndex {
    sheets: Vec<SheetLayout>,
    hidden: Vec<(usize, usize)>,
    columns: Vec<ColumnLayout>,
    filters: filters::Filters,
    maps: bool,
}

#[derive(Clone, Debug)]
struct SheetLayout {
    axes: Option<Box<[bands::Axis; 2]>>,
    protected: Option<bool>,
    print_ranges: Option<String>,
    column_layout: bool,
    /// Physical row and cell of each cell holding character spans, ascending.
    rich_cells: Vec<(u32, u32)>,
    objects: Vec<Option<String>>,
    drawings: bool,
    pictures: u32,
    conditional: bool,
    validation: bool,
}

impl LayoutIndex {
    /// Explicit sheet protection and print ranges, in ODF address notation.
    pub fn sheet(&self, sheet: usize) -> (Option<bool>, Option<&str>) {
        self.sheets
            .get(sheet)
            .map(|s| (s.protected, s.print_ranges.as_deref()))
            .unwrap_or_default()
    }

    /// Whether a sheet has column formatting or hidden rows.
    pub fn has_line_attributes(&self, sheet: usize) -> bool {
        self.sheets.get(sheet).is_some_and(|s| s.column_layout)
            || self
                .hidden
                .binary_search_by_key(&sheet, |&(s, _)| s)
                .is_ok()
    }

    /// Physical row and cell positions of the cells whose paragraphs contain
    /// character spans, in ascending order.
    pub fn rich_cells(&self, sheet: usize) -> &[(u32, u32)] {
        self.sheets.get(sheet).map_or(&[], |s| &s.rich_cells)
    }

    /// Whether a physical row run is collapsed or filtered.
    pub fn row_hidden(&self, sheet: usize, physical: usize) -> bool {
        self.hidden.binary_search(&(sheet, physical)).is_ok()
    }

    /// Direct column style and hidden state for a logical column.
    pub fn column(&self, sheet: usize, column: usize) -> (Option<&str>, bool) {
        let i = self
            .columns
            .partition_point(|&(s, _, end, ..)| (s, end) <= (sheet, column));
        match self.columns.get(i) {
            Some((s, start, _, name, hidden)) if *s == sheet && *start <= column => {
                (name.as_deref(), *hidden)
            },
            _ => (None, false),
        }
    }

    fn push_sheet(&mut self, tag: &BytesStart<'_>, resolver: &NamespaceResolver, decoder: Decoder) {
        let get = |name| {
            crate::model::protection::optional_attribute_resolved(
                resolver,
                decoder,
                tag,
                TABLE_NAMESPACE.as_bytes(),
                name,
            )
            .ok()
            .flatten()
        };
        let protected = match get(b"protected").as_deref() {
            Some("true" | "1") => Some(true),
            Some("false" | "0") => Some(false),
            _ => None,
        };
        self.sheets.push(SheetLayout {
            axes: None,
            protected,
            print_ranges: get(b"print-ranges"),
            column_layout: false,
            rich_cells: Vec::new(),
            objects: Vec::new(),
            drawings: false,
            pictures: 0,
            conditional: false,
            validation: false,
        });
    }
}

impl ColumnDefaults {
    pub(crate) fn get(&self, sheet: usize, column: usize) -> Result<Option<&str>> {
        let index = self
            .runs
            .partition_point(|&(s, _, end, _)| (s, end) <= (sheet, column));
        match self.runs.get(index) {
            Some((s, start, _, style)) if *s == sheet && *start <= column => style
                .as_deref()
                .map(Some)
                .ok_or_else(|| Error::InvalidFormat("invalid ODS column repetition".to_owned())),
            _ => Ok(None),
        }
    }
}

/// Streaming event handler holding the [`parse_impl`] state.
///
/// The fused open parse ([`crate::open_parse`]) drives one shared tokenizer
/// through this handler, while [`parse_impl`] keeps its historical inline
/// loop for latency parity on non-fused callers; both apply the same checks,
/// limits, and error messages at the same events.
pub(crate) struct WorksheetHandler {
    stack: Vec<Kind>,
    has_table_metadata: bool,
    dde_cache_depth: Option<usize>,
    sheets: Vec<Sheet>,
    columns: ColumnDefaults,
    column: usize,
    column_depth: usize,
    cursor: bands::Cursor,
    current_sheet: Option<Sheet>,
    current_row: Option<Row>,
    current_cell: Option<OpenCell>,
    expansion: usize,
    tolerance: ToleranceReport,
}

impl WorksheetHandler {
    /// Create a handler with the [`parse_impl`] validation mode.
    pub(crate) fn new() -> Self {
        Self {
            stack: Vec::new(),
            has_table_metadata: false,
            dde_cache_depth: None,
            sheets: Vec::new(),
            columns: ColumnDefaults::default(),
            column: 0,
            column_depth: 0,
            cursor: bands::Cursor::default(),
            current_sheet: None,
            current_row: None,
            current_cell: None,
            expansion: validation::MAX_CONTENT_XML_BYTES,
            tolerance: ToleranceReport::default(),
        }
    }

    // Index declarations on the existing worksheet event stream. Only
    // the runs carrying defaults occupy space, regardless of repetition.
    fn column_header(
        &mut self,
        local: &[u8],
        tag: &BytesStart<'_>,
        resolver: &NamespaceResolver,
        decoder: Decoder,
        open: bool,
    ) {
        if matches!(local, b"named-expression" | b"named-range")
            && matches!(self.stack.as_slice(), [.., Kind::Table, Kind::Other])
        {
            self.print_titles(tag, resolver, decoder);
        }
        if self.current_sheet.is_none()
            && local == b"database-range"
            && self.stack.len() == 4
            && self.stack[2] == Kind::Workbook
        {
            self.columns
                .layout
                .index_filter(tag, resolver, decoder, open);
        }
        if self.stack.len() != self.column_depth
            || self.current_sheet.is_none()
            || self.column == usize::MAX
        {
            return;
        }
        match local {
            b"table-rows" | b"table-columns" if open => self.column_depth += 1,
            b"table-row-group" | b"table-column-group" if open => {
                let collapsed = bands::collapsed(tag, resolver, decoder);
                self.start_band(local == b"table-row-group", Some(collapsed));
                self.column_depth += 1;
            },
            b"table-header-rows" | b"table-header-columns" if open => {
                self.start_band(local == b"table-header-rows", None);
                self.column_depth += 1;
            },
            b"table-column" => {
                let start = self.column;
                let mut repeat = Some(1_usize);
                let mut style = None;
                let mut layout = None;
                let mut hidden = false;
                // Attribute syntax was already checked by the structural pass.
                for attr in tag.attributes().with_checks(false).flatten() {
                    let (ns, key) = resolver.resolve_attribute(attr.key);
                    if ns != ResolveResult::Bound(Namespace(TABLE_NAMESPACE.as_bytes())) {
                        continue;
                    }
                    let value = || {
                        attr.decoded_and_normalized_value(XmlVersion::Explicit1_0, decoder)
                            .ok()
                    };
                    match key.as_ref() {
                        b"number-columns-repeated" => {
                            repeat = value().and_then(|v| v.trim().parse().ok())
                        },
                        b"style-name" => layout = value().map(Cow::into_owned),
                        b"visibility" => {
                            hidden = matches!(value().as_deref(), Some("collapse" | "filter"))
                        },
                        b"default-cell-style-name" => style = value().map(Cow::into_owned),
                        _ => {},
                    }
                }
                let end = repeat.filter(|n| *n > 0).and_then(|n| start.checked_add(n));
                self.column = end.unwrap_or(usize::MAX);
                if let Some(sheet) = self.columns.layout.sheets.last_mut() {
                    sheet.column_layout |= layout.is_some() || hidden || style.is_some();
                }
                if layout.is_some() || hidden || self.columns.layout.maps && style.is_some() {
                    self.columns.layout.columns.push((
                        self.sheets.len(),
                        start,
                        self.column,
                        layout,
                        hidden,
                    ));
                }
                if end.is_none() || style.is_some() {
                    self.columns
                        .runs
                        .push((self.sheets.len(), start, self.column, end.and(style)));
                }
            },
            _ => {},
        }
    }

    fn record_span(&mut self, local: &[u8]) {
        if local == b"span"
            && self
                .current_cell
                .as_ref()
                .is_some_and(|c| c.paragraph_open && c.annotation_depth == 0 && c.note_depth == 0)
            && let (Some(sheet), Some(row)) = (&self.current_sheet, &self.current_row)
            && let Some(layout) = self.columns.layout.sheets.last_mut()
        {
            // Both counts are bounded by the element limits of the parser.
            let at = (sheet.rows.len() as u32, row.cells.len() as u32);
            if layout.rich_cells.last() != Some(&at) {
                layout.rich_cells.push(at);
            }
        }
    }

    /// Process one resolved event after its attribute list was checked.
    ///
    /// `namespace` is the caller-classified resolution of the event's
    /// namespace; the resolved value borrows the reader mutably, so callers
    /// classify it immediately after the read exactly as the historical loop
    /// body did.
    pub(crate) fn on_event(
        &mut self,
        namespace: NamespaceKind,
        event: &Event<'_>,
        resolver: &NamespaceResolver,
        decoder: Decoder,
    ) -> Result<()> {
        match event {
            Event::Start(element) => {
                if self.stack.len() >= MAX_XML_DEPTH {
                    return Err(Error::InvalidFormat(format!(
                        "ODS worksheet XML nesting exceeds {MAX_XML_DEPTH} elements"
                    )));
                }
                let local = element.local_name();
                self.has_table_metadata |= namespace == NamespaceKind::Table
                    && matches!(local.as_ref(), b"title" | b"desc");
                if is_cell_range_source(namespace, local.as_ref()) {
                    return Err(Error::InvalidFormat(
                        "table:cell-range-source must be an empty direct cell child".to_string(),
                    ));
                }
                if let Some(cell) = self.current_cell.as_mut() {
                    cell.enter(namespace, local.as_ref())?;
                }
                let mut kind = classify(namespace, local.as_ref());
                if self.dde_cache_depth.is_some() {
                    kind = Kind::Other;
                } else if kind == Kind::Table && self.stack.last() == Some(&Kind::DdeLink) {
                    kind = Kind::DdeCache;
                    self.dde_cache_depth = Some(self.stack.len() + 1);
                }
                match kind {
                    Kind::Root => {},
                    Kind::Body | Kind::Workbook | Kind::DdeLink | Kind::DdeCache => {},
                    Kind::Other | Kind::ImageParent | Kind::ListItem => {
                        if namespace == NamespaceKind::Table {
                            self.column_header(local.as_ref(), element, resolver, decoder, true);
                        } else {
                            self.object_link(element, resolver, decoder);
                        }
                        if self
                            .current_cell
                            .as_ref()
                            .is_some_and(|cell| cell.open_hyperlink.is_some())
                        {
                            return Err(Error::InvalidFormat(
                                "ODS cell refuses foreign or unsupported markup".to_string(),
                            ));
                        }
                    },
                    Kind::Text => {
                        self.record_span(local.as_ref());
                        if let Some(cell) = self.current_cell.as_mut() {
                            cell.start_text(
                                local.as_ref(),
                                self.stack.last().copied(),
                                element,
                                resolver,
                                decoder,
                                &mut self.expansion,
                            )?;
                        }
                    },
                    Kind::Table => {
                        if self.stack.last() != Some(&Kind::Workbook) {
                            return Err(Error::InvalidFormat(
                                "table:table must be a direct child of office:spreadsheet"
                                    .to_string(),
                            ));
                        }
                        if self.current_sheet.is_some() {
                            return Err(Error::InvalidFormat(
                                "ODS worksheet parser encountered a nested table".to_string(),
                            ));
                        }
                        let attributes =
                            Attributes::from_resolved::<false>(element, resolver, decoder, false)?;
                        self.columns.layout.push_sheet(element, resolver, decoder);
                        self.column_depth = self.stack.len() + 1;
                        self.column = 0;
                        self.cursor.row = 0;
                        self.current_sheet = Some(Sheet {
                            name: attributes.name.unwrap_or_else(|| "Sheet1".to_string()),
                            rows: Vec::new(),
                            style_name: attributes.style_name,
                            template_name: attributes.template_name,
                            style_usage: attributes.style_usage,
                            title: None,
                            description: None,
                        });
                    },
                    Kind::Row => {
                        if self.current_sheet.is_none() || self.current_row.is_some() {
                            return Err(Error::InvalidFormat(
                                "table:table-row is outside a worksheet row context".to_string(),
                            ));
                        }
                        let attributes =
                            Attributes::from_resolved::<false>(element, resolver, decoder, false)?;
                        if attributes.hidden
                            && let Some(sheet) = &self.current_sheet
                        {
                            self.columns
                                .layout
                                .hidden
                                .push((self.sheets.len(), sheet.rows.len()));
                        }
                        self.current_row = Some(Row {
                            cells: Vec::new(),
                            style_name: attributes.style_name,
                            default_cell_style_name: attributes.default_cell_style_name,
                            repeat: NonZeroUsize::new(attributes.rows_repeated).ok_or_else(
                                || {
                                    Error::InvalidFormat(
                                        "table:number-rows-repeated must be positive".to_string(),
                                    )
                                },
                            )?,
                        });
                    },
                    Kind::Cell => {
                        if self.current_row.is_none() || self.current_cell.is_some() {
                            return Err(Error::InvalidFormat(
                                "table cell is outside a worksheet row context".to_string(),
                            ));
                        }
                        self.current_cell = Some(OpenCell {
                            attributes: self.cell_attributes(
                                element,
                                resolver,
                                decoder,
                                is_covered(namespace, local.as_ref()),
                            )?,
                            text: String::new(),
                            paragraph_count: 0,
                            paragraph_open: false,
                            text_depth: 0,
                            hyperlinks: Vec::new(),
                            open_hyperlink: None,
                            ignored_anchor_depth: 0,
                            annotation_depth: 0,
                            note_depth: 0,
                        });
                    },
                }
                self.stack.try_reserve(1).map_err(|_| {
                    Error::InvalidFormat("ODS worksheet XML stack allocation failed".to_string())
                })?;
                self.stack.push(kind);
            },
            Event::Empty(element) => {
                if self.stack.len() >= MAX_XML_DEPTH {
                    return Err(Error::InvalidFormat(format!(
                        "ODS worksheet XML nesting exceeds {MAX_XML_DEPTH} elements"
                    )));
                }
                let local = element.local_name();
                self.has_table_metadata |= namespace == NamespaceKind::Table
                    && matches!(local.as_ref(), b"title" | b"desc");
                if is_cell_range_source(namespace, local.as_ref()) {
                    if self.stack.last() != Some(&Kind::Cell) {
                        return Err(Error::InvalidFormat(
                            "table:cell-range-source must be a direct cell child".to_string(),
                        ));
                    }
                    let source = parse_cell_range_source(element, resolver, decoder)?;
                    let cell = self.current_cell.as_mut().ok_or_else(|| {
                        Error::InvalidFormat("table:cell-range-source has no open cell".to_string())
                    })?;
                    if cell.attributes.range_source.replace(source).is_some() {
                        return Err(Error::InvalidFormat(
                            "ODS cell has duplicate table:cell-range-source declarations"
                                .to_string(),
                        ));
                    }
                    return Ok(());
                }
                let mut kind = classify(namespace, local.as_ref());
                if self.dde_cache_depth.is_some() {
                    kind = Kind::Other;
                } else if kind == Kind::Table && self.stack.last() == Some(&Kind::DdeLink) {
                    kind = Kind::DdeCache;
                }
                match kind {
                    Kind::Table => {
                        if self.stack.last() != Some(&Kind::Workbook) {
                            return Err(Error::InvalidFormat(
                                "table:table must be a direct child of office:spreadsheet"
                                    .to_string(),
                            ));
                        }
                        let attributes =
                            Attributes::from_resolved::<false>(element, resolver, decoder, false)?;
                        self.columns.layout.push_sheet(element, resolver, decoder);
                        let sheet = Sheet {
                            name: attributes.name.unwrap_or_else(|| "Sheet1".to_string()),
                            rows: Vec::new(),
                            style_name: attributes.style_name,
                            template_name: attributes.template_name,
                            style_usage: attributes.style_usage,
                            title: None,
                            description: None,
                        };
                        reserve_parser_push(
                            &mut self.sheets,
                            "sheet",
                            "ODS worksheet sheet allocation failed",
                        )?;
                        self.sheets.push(sheet);
                    },
                    Kind::Row => {
                        let attributes =
                            Attributes::from_resolved::<false>(element, resolver, decoder, false)?;
                        let sheet = self.current_sheet.as_mut().ok_or_else(|| {
                            Error::InvalidFormat(
                                "empty table row is outside a worksheet".to_string(),
                            )
                        })?;
                        if attributes.hidden {
                            self.columns
                                .layout
                                .hidden
                                .push((self.sheets.len(), sheet.rows.len()));
                        }
                        let row = Row {
                            cells: Vec::new(),
                            style_name: attributes.style_name,
                            default_cell_style_name: attributes.default_cell_style_name,
                            repeat: NonZeroUsize::new(attributes.rows_repeated).ok_or_else(
                                || {
                                    Error::InvalidFormat(
                                        "table:number-rows-repeated must be positive".to_string(),
                                    )
                                },
                            )?,
                        };
                        reserve_parser_push(
                            &mut sheet.rows,
                            "sheet row",
                            "ODS worksheet row allocation failed",
                        )?;
                        self.cursor.row = self.cursor.row.saturating_add(row.repeat());
                        sheet.rows.push(row);
                    },
                    Kind::Cell => {
                        if self.current_row.is_none() {
                            return Err(Error::InvalidFormat(
                                "empty table cell is outside a worksheet row".to_string(),
                            ));
                        }
                        let attributes = self.cell_attributes(
                            element,
                            resolver,
                            decoder,
                            is_covered(namespace, local.as_ref()),
                        )?;
                        let (cell, degraded) = attributes.cell(String::new(), Vec::new())?;
                        record_degraded_cell(
                            &mut self.tolerance,
                            degraded,
                            self.sheets.len(),
                            self.current_sheet.as_ref(),
                            self.current_row.as_ref(),
                        );
                        let row = self.current_row.as_mut().ok_or_else(|| {
                            Error::InvalidFormat(
                                "empty table cell is outside a worksheet row".to_string(),
                            )
                        })?;
                        reserve_parser_push(
                            &mut row.cells,
                            "row cell",
                            "ODS worksheet cell allocation failed",
                        )?;
                        row.cells.push(cell);
                    },
                    Kind::Text if self.current_cell.is_some() => {
                        self.record_span(local.as_ref());
                        let parent = self.stack.last().copied();
                        if let Some(cell) = self.current_cell.as_mut() {
                            cell.handle_empty_text(
                                local.as_ref(),
                                parent,
                                element,
                                resolver,
                                decoder,
                                &mut self.expansion,
                            )?;
                        }
                    },
                    Kind::Other | Kind::ImageParent | Kind::ListItem => {
                        if namespace == NamespaceKind::Table {
                            self.column_header(local.as_ref(), element, resolver, decoder, false);
                        } else {
                            self.object_link(element, resolver, decoder);
                        }
                        if self
                            .current_cell
                            .as_ref()
                            .is_some_and(|cell| cell.open_hyperlink.is_some())
                        {
                            return Err(Error::InvalidFormat(
                                "ODS cell refuses foreign or unsupported markup".to_string(),
                            ));
                        }
                    },
                    Kind::Root
                    | Kind::Body
                    | Kind::Workbook
                    | Kind::DdeLink
                    | Kind::DdeCache
                    | Kind::Text => {},
                }
            },
            Event::Text(text) => {
                if let Some(cell) = self.current_cell.as_mut() {
                    cell.append_data(text.as_ref())?;
                }
            },
            Event::CData(text) => {
                if let Some(cell) = self.current_cell.as_mut() {
                    cell.append_data(text.as_ref())?;
                }
            },
            Event::GeneralRef(reference) => {
                if let Some(cell) = self.current_cell.as_mut() {
                    cell.append_reference(reference.as_ref())?;
                } else {
                    crate::xml_reference::decode(reference.as_ref()).map_err(|error| {
                        Error::InvalidFormat(format!(
                            "invalid ODS XML character reference: {error}"
                        ))
                    })?;
                }
            },
            Event::End(element) => {
                let kind = self.stack.pop().ok_or_else(|| {
                    Error::InvalidFormat("ODS XML element stack underflow".to_string())
                })?;
                if kind == Kind::DdeCache {
                    self.dde_cache_depth = None;
                }
                if kind == Kind::Text
                    && let Some(cell) = self.current_cell.as_mut()
                {
                    cell.end_text(element.local_name().as_ref())?;
                }
                if kind != Kind::Cell
                    && let Some(cell) = self.current_cell.as_mut()
                {
                    cell.leave();
                }
                match kind {
                    Kind::Cell => {
                        let open = self.current_cell.take().ok_or_else(|| {
                            Error::InvalidFormat("ODS cell close has no open cell".to_string())
                        })?;
                        if self.current_row.is_none() {
                            return Err(Error::InvalidFormat(
                                "ODS cell closed outside a row".to_string(),
                            ));
                        }
                        let (cell, degraded) = open.attributes.cell(open.text, open.hyperlinks)?;
                        record_degraded_cell(
                            &mut self.tolerance,
                            degraded,
                            self.sheets.len(),
                            self.current_sheet.as_ref(),
                            self.current_row.as_ref(),
                        );
                        let row = self.current_row.as_mut().ok_or_else(|| {
                            Error::InvalidFormat("ODS cell closed outside a row".to_string())
                        })?;
                        reserve_parser_push(
                            &mut row.cells,
                            "row cell",
                            "ODS worksheet cell allocation failed",
                        )?;
                        row.cells.push(cell);
                    },
                    Kind::Row => {
                        let row = self.current_row.take().ok_or_else(|| {
                            Error::InvalidFormat("ODS row close has no open row".to_string())
                        })?;
                        let sheet = self.current_sheet.as_mut().ok_or_else(|| {
                            Error::InvalidFormat("ODS row closed outside a sheet".to_string())
                        })?;
                        reserve_parser_push(
                            &mut sheet.rows,
                            "sheet row",
                            "ODS worksheet row allocation failed",
                        )?;
                        self.cursor.row = self.cursor.row.saturating_add(row.repeat());
                        sheet.rows.push(row);
                    },
                    Kind::Table => {
                        let sheet = self.current_sheet.take().ok_or_else(|| {
                            Error::InvalidFormat("ODS table close has no open table".to_string())
                        })?;
                        reserve_parser_push(
                            &mut self.sheets,
                            "sheet",
                            "ODS worksheet sheet allocation failed",
                        )?;
                        self.sheets.push(sheet);
                    },
                    Kind::Root
                    | Kind::Body
                    | Kind::Workbook
                    | Kind::DdeLink
                    | Kind::DdeCache
                    | Kind::Text => {},
                    Kind::Other | Kind::ImageParent | Kind::ListItem => {
                        if self.column_depth > self.stack.len() {
                            self.end_band();
                            self.column_depth = self.stack.len();
                        }
                    },
                }
                let _ = element;
            },
            Event::Eof => {},
            Event::Comment(_) | Event::Decl(_) | Event::PI(_) | Event::DocType(_) => {},
        }
        Ok(())
    }

    pub(crate) fn has_table_metadata(&self) -> bool {
        self.has_table_metadata
    }

    /// Validate the package worksheet graph, including name uniqueness.
    pub(crate) fn finish(self) -> Result<(Vec<Sheet>, ToleranceReport, ColumnDefaults)> {
        self.check_complete()?;
        validation::validate_sheets(&self.sheets)?;
        Ok((self.sheets, self.tolerance, self.columns))
    }

    /// Project only after the entire flat document passes structural validation.
    /// Its first pass already checked all attributes, including duplicate keys.
    pub(crate) fn parse_flat(
        xml: &str,
        bindings_unchanged: bool,
    ) -> Result<(Vec<Sheet>, ToleranceReport, bool, ColumnDefaults)> {
        validation::validate_content_xml_size(xml)?;
        let limits = XmlStreamLimits::owner_default_value();
        let (mut worksheet, metadata) = if bindings_unchanged
            && let Some((worksheet, has_meta)) = Self::project_normalized(xml, limits)?
        {
            let metadata = (!worksheet.has_table_metadata).then_some(has_meta);
            (worksheet, metadata)
        } else {
            (Self::project_lexical(xml)?, None)
        };
        worksheet.check_complete()?;
        // Metadata errors precede worksheet graph errors, including when
        // the producer used distinct lexical and normalized bindings.
        let has_meta = match metadata {
            Some(present) => present,
            None => apply_table_metadata(xml, &mut worksheet.sheets, limits)?,
        };
        if worksheet.sheets.len() > validation::MAX_PHYSICAL_RUNS {
            return Err(Error::InvalidFormat(format!(
                "ODS sheet count exceeds the {} safety limit",
                validation::MAX_PHYSICAL_RUNS
            )));
        }
        for sheet in &worksheet.sheets {
            validation::validate_sheet(sheet)?;
        }
        Ok((
            worksheet.sheets,
            worksheet.tolerance,
            has_meta,
            worksheet.columns,
        ))
    }

    /// When the bindings agree, the metadata reader can drive the worksheet
    /// projection too. On a raw reader refusal fall back to the lexical
    /// worksheet pass so any worksheet error still wins over metadata.
    pub(crate) fn project_normalized(
        xml: &str,
        limits: XmlStreamLimits,
    ) -> Result<Option<(Self, bool)>> {
        let mut reader = ResolvedReader::from_xml(xml, limits)?;
        let mut worksheet = Self::new();
        let mut has_meta = false;
        loop {
            let Ok((namespace, event)) = reader.read_resolved_event() else {
                return Ok(None);
            };
            if matches!(event, Event::Eof) {
                return Ok(Some((worksheet, has_meta)));
            }
            let kind = namespace_kind(&namespace);
            if kind == NamespaceKind::Office
                && let Event::Start(element) = &event
                && element.local_name().as_ref() == b"meta"
            {
                has_meta = true;
            }
            worksheet.on_event(kind, &event, reader.resolver(), reader.decoder())?;
        }
    }

    fn project_lexical(xml: &str) -> Result<Self> {
        let mut reader = NsReader::from_str(xml);
        let mut worksheet = Self::new();
        loop {
            let (namespace, event) = reader
                .read_resolved_event()
                .map_err(|error| Error::InvalidFormat(format!("invalid ODS XML: {error}")))?;
            if matches!(event, Event::Eof) {
                break;
            }
            let kind = namespace_kind(&namespace);
            worksheet.on_event(kind, &event, reader.resolver(), reader.decoder())?;
        }
        Ok(worksheet)
    }

    fn check_complete(&self) -> Result<()> {
        if !self.stack.is_empty()
            || self.current_sheet.is_some()
            || self.current_row.is_some()
            || self.current_cell.is_some()
        {
            return Err(Error::InvalidFormat(
                "ODS content ended with an unfinished worksheet object".to_string(),
            ));
        }
        Ok(())
    }
}

#[cfg(test)]
mod bounded_depth_tests {
    use super::{MAX_XML_DEPTH, parse};

    const PREFIX: &str = r#"<office:document-content xmlns:office="urn:oasis:names:tc:opendocument:xmlns:office:1.0" xmlns:table="urn:oasis:names:tc:opendocument:xmlns:table:1.0" xmlns:x="urn:litchi:test"><office:body><office:spreadsheet>"#;
    const SUFFIX: &str = "</office:spreadsheet></office:body></office:document-content>";

    fn nested_unknown(total_depth: usize) -> String {
        let nested = total_depth - 3;
        let mut xml = String::with_capacity(PREFIX.len() + SUFFIX.len() + nested * 7);
        xml.push_str(PREFIX);
        for _ in 0..nested {
            xml.push_str("<x:n>");
        }
        for _ in 0..nested {
            xml.push_str("</x:n>");
        }
        xml.push_str(SUFFIX);
        xml
    }

    fn nested_dde_cache(total_depth: usize) -> String {
        const CACHE_PREFIX: &str = "<table:dde-links><table:dde-link><office:dde-source office:dde-application=\"app\" office:dde-topic=\"topic\" office:dde-item=\"item\"/><table:table>";
        const CACHE_SUFFIX: &str = "</table:table></table:dde-link></table:dde-links>";
        let nested = total_depth - 6;
        let mut xml = String::with_capacity(
            PREFIX.len() + CACHE_PREFIX.len() + CACHE_SUFFIX.len() + SUFFIX.len() + nested * 7,
        );
        xml.push_str(PREFIX);
        xml.push_str(CACHE_PREFIX);
        for _ in 0..nested {
            xml.push_str("<x:n>");
        }
        for _ in 0..nested {
            xml.push_str("</x:n>");
        }
        xml.push_str(CACHE_SUFFIX);
        xml.push_str(SUFFIX);
        xml
    }

    #[test]
    fn accepts_exact_depth_and_rejects_next_depth_outside_dde() {
        assert!(parse(&nested_unknown(MAX_XML_DEPTH)).is_ok());
        assert!(parse(&nested_unknown(MAX_XML_DEPTH + 1)).is_err());
    }

    #[test]
    fn accepts_exact_depth_and_rejects_next_depth_inside_inert_dde_cache() {
        assert!(parse(&nested_dde_cache(MAX_XML_DEPTH)).is_ok());
        assert!(parse(&nested_dde_cache(MAX_XML_DEPTH + 1)).is_err());
    }
}

#[cfg(test)]
mod attribute_error_order_tests {
    use super::parse;

    const PREFIX: &str = r#"<office:document-content xmlns:office="urn:oasis:names:tc:opendocument:xmlns:office:1.0" xmlns:table="urn:oasis:names:tc:opendocument:xmlns:table:1.0" xmlns:text="urn:oasis:names:tc:opendocument:xmlns:text:1.0" xmlns:x="urn:litchi:test"><office:body><office:spreadsheet><table:table table:name="S"><table:table-row>"#;
    const SUFFIX: &str = "</table:table-row></table:table></office:spreadsheet></office:body></office:document-content>";

    fn document(cell: &str) -> String {
        format!("{PREFIX}{cell}{SUFFIX}")
    }

    #[test]
    fn values_decode_after_the_last_alias_and_preserve_degraded_lexicals() {
        let xml = document(
            r#"<table:table-cell xmlns:o="urn:oasis:names:tc:opendocument:xmlns:office:1.0" office:value="0" o:value="1&#x32;" office:value-type="float"/><table:table-cell office:value="A&amp;B" office:value-type="decimal"/><table:table-cell office:value-type="string"/>"#,
        );
        let sheets = parse(&xml).unwrap();
        let cells = &sheets[0].rows[0].cells;
        assert_eq!(cells[0].value, super::CellValue::Number(12.0));
        assert_eq!(
            cells[1].value,
            super::CellValue::Unknown {
                kind: "decimal".into(),
                value: Some("A&B".into())
            }
        );
        assert_eq!(cells[2].value, super::CellValue::Text(String::new()));
    }

    #[test]
    fn ignored_attributes_with_clean_values_are_accepted() {
        // Bound-but-foreign and unbound attribute namespaces are ignored.
        let xml = document(r#"<table:table-cell x:ignored="1" plain="2"/>"#);
        parse(&xml).expect("ignored attributes are inert");
    }

    #[test]
    fn malformed_entity_in_ignored_attribute_is_rejected() {
        // The value decode runs for ignored attributes as well.
        for value in ["&bogus;", "&bogus", "&#xD800;", "&#x110000;"] {
            let xml = document(&format!(r#"<table:table-cell x:ignored="{value}"/>"#));
            let error = parse(&xml).expect_err("malformed value must fail: {value}");
            assert!(
                error
                    .to_string()
                    .starts_with("Invalid format: invalid ODS attribute value: "),
                "unexpected error for {value}: {error}"
            );
        }
    }

    #[test]
    fn value_decode_error_beats_unknown_prefix_error() {
        // Historical per-attribute order is syntax, then value decode, then
        // the unknown-prefix check; an attribute failing both must report the
        // decode error.
        let xml = document(r#"<table:table-cell undeclared:ignored="&bogus;"/>"#);
        let error = parse(&xml).expect_err("malformed value must fail");
        assert!(
            error
                .to_string()
                .starts_with("Invalid format: invalid ODS attribute value: "),
            "unexpected error: {error}"
        );
    }

    #[test]
    fn unknown_prefix_on_ignored_attribute_is_rejected() {
        let xml = document(r#"<table:table-cell undeclared:ignored="clean"/>"#);
        let error = parse(&xml).expect_err("undeclared prefix must fail");
        assert_eq!(
            error.to_string(),
            "Invalid format: unbound ODS attribute prefix 'undeclared'"
        );
    }

    #[test]
    fn cell_paragraph_breaks_preserve_empty_paragraphs_and_link_offsets() {
        let xml = document(concat!(
            r#"<table:table-cell office:value-type="string"><text:p><text:span>début</text:span></text:p>"#,
            r#"<office:annotation><text:p>note</text:p></office:annotation><text:p/>"#,
            r##"<text:p><text:a xmlns:xlink="http://www.w3.org/1999/xlink" xlink:type="simple" xlink:href="#S.B1">東京</text:a></text:p>"##,
            r#"<text:p/></table:table-cell>"#,
        ));
        let sheets = parse(&xml).expect("multiline cell parses");
        let cell = &sheets[0].rows[0].cells[0];
        let expected = "début\n\n東京\n";
        assert_eq!(cell.text, expected);
        assert_eq!(cell.value, super::CellValue::Text(expected.to_owned()));
        let [link] = cell.hyperlinks.as_slice() else {
            panic!("expected one hyperlink");
        };
        assert_eq!(link.range(), "début\n\n".len().."début\n\n東京".len());
        assert_eq!(&cell.text[link.range()], link.text());
    }

    #[test]
    fn cell_text_writes_one_paragraph_per_line_and_splits_spanning_links() {
        let xml = document(concat!(
            r#"<table:table-cell office:value-type="string"><text:p>ab</text:p>"#,
            r##"<text:p><text:a xmlns:xlink="http://www.w3.org/1999/xlink" xlink:type="simple" xlink:href="#S.B1">cd</text:a>e</text:p></table:table-cell>"##,
        ));
        let sheets = parse(&xml).expect("multiline cell parses");
        let mut cell = sheets[0].rows[0].cells[0].clone();
        assert_eq!(cell.text, "ab\ncde");
        let anchor = r##"<text:a xlink:type="simple" xlink:href="#S.B1">"##;
        let written = super::write_cell_fragment(&cell, None).expect("writes");
        assert!(
            written.contains(&format!(
                "<text:p>ab</text:p><text:p>{anchor}cd</text:a>e</text:p>"
            )),
            "{written}"
        );
        // An anchor over the break is written once in each paragraph.
        cell.hyperlinks[0].set_range(1..5);
        cell.hyperlinks[0].text = "b\ncd".to_owned();
        let written = super::write_cell_fragment(&cell, None).expect("writes");
        assert!(
            written.contains(&format!(
                "<text:p>a{anchor}b</text:a></text:p><text:p>{anchor}cd</text:a>e</text:p>"
            )),
            "{written}"
        );
    }

    #[test]
    fn an_annotation_is_not_cell_text() {
        let xml = document(
            r#"<table:table-cell office:value-type="string"><office:annotation xmlns:dc="http://purl.org/dc/elements/1.1/"><dc:creator>me</dc:creator><text:p>NOTE</text:p></office:annotation><text:p>visible</text:p></table:table-cell>"#,
        );
        let sheets = parse(&xml).expect("an annotated cell parses");
        let cell = &sheets[0].rows[0].cells[0];
        assert_eq!(cell.text, "visible");
    }

    #[test]
    fn only_indentation_directly_in_a_cell_is_dropped() {
        let spans = "<text:span>Hello</text:span> <text:span>world</text:span>";
        for block in [
            format!("<text:h>{spans}</text:h>"),
            format!(
                "<text:list><text:list-item><text:p>{spans}</text:p></text:list-item></text:list>"
            ),
            format!(
                "<text:list><text:list-item><text:h>{spans}</text:h></text:list-item></text:list>"
            ),
            format!("<text:p>{spans}</text:p>"),
        ] {
            let xml = document(&format!(
                "<table:table-cell office:value-type=\"string\">\n  {block}\n</table:table-cell>"
            ));
            let sheets = parse(&xml).expect("the cell parses");
            assert_eq!(sheets[0].rows[0].cells[0].text, "Hello world", "{block}");
            let projected =
                super::WorksheetHandler::project_lexical(&xml).expect("the cell projects");
            let (sheets, ..) = projected.finish().expect("the projection finishes");
            assert_eq!(sheets[0].rows[0].cells[0].text, "Hello world", "{block}");
        }
    }

    #[test]
    fn a_footnote_inside_a_cell_is_not_cell_text() {
        let xml = document(
            r#"<table:table-cell office:value-type="string"><text:p>Before<text:note text:note-class="footnote"><text:note-citation>1</text:note-citation><text:note-body><text:p>Body</text:p></text:note-body></text:note>After</text:p></table:table-cell>"#,
        );
        let sheets = parse(&xml).expect("footnote-containing cell parses");
        let cell = &sheets[0].rows[0].cells[0];
        assert_eq!(cell.text, "BeforeAfter");
    }

    #[test]
    fn consumed_values_keep_entity_normalization() {
        let xml = document(
            r#"<table:table-cell office:value-type="string" table:style-name="a&#x20;b"><text:p>x</text:p></table:table-cell>"#,
        );
        let sheets = parse(&xml).expect("consumed values decode");
        assert_eq!(
            sheets[0].rows[0].cells[0].style_name.as_deref(),
            Some("a b")
        );
    }
}

pub(crate) fn namespace_kind(namespace: &ResolveResult<'_>) -> NamespaceKind {
    match namespace {
        ResolveResult::Bound(Namespace(value)) if *value == OFFICE_NAMESPACE.as_bytes() => {
            NamespaceKind::Office
        },
        ResolveResult::Bound(Namespace(value)) if *value == TABLE_NAMESPACE.as_bytes() => {
            NamespaceKind::Table
        },
        ResolveResult::Bound(Namespace(value)) if *value == TEXT_NAMESPACE.as_bytes() => {
            NamespaceKind::Text
        },
        ResolveResult::Unbound | ResolveResult::Bound(_) | ResolveResult::Unknown(_) => {
            NamespaceKind::Other
        },
    }
}

fn classify(namespace: NamespaceKind, local: &[u8]) -> Kind {
    if namespace == NamespaceKind::Office && local == b"document-content" {
        Kind::Root
    } else if namespace == NamespaceKind::Office && local == b"body" {
        Kind::Body
    } else if namespace == NamespaceKind::Office && local == b"spreadsheet" {
        Kind::Workbook
    } else if namespace == NamespaceKind::Table && local == b"dde-link" {
        Kind::DdeLink
    } else if namespace == NamespaceKind::Table && local == b"table" {
        Kind::Table
    } else if namespace == NamespaceKind::Table && local == b"table-row" {
        Kind::Row
    } else if namespace == NamespaceKind::Table
        && (local == b"table-cell" || local == b"covered-table-cell")
    {
        Kind::Cell
    } else if namespace == NamespaceKind::Text && matches!(local, b"list-item" | b"list-header") {
        Kind::ListItem
    } else if namespace == NamespaceKind::Text
        && (matches!(local, b"p" | b"h")
            || local == b"span"
            || local == b"a"
            || local == b"line-break"
            || local == b"tab"
            || local == b"s")
    {
        Kind::Text
    } else {
        Kind::Other
    }
}

fn is_covered(namespace: NamespaceKind, local: &[u8]) -> bool {
    namespace == NamespaceKind::Table && local == b"covered-table-cell"
}

fn is_cell_range_source(namespace: NamespaceKind, local: &[u8]) -> bool {
    namespace == NamespaceKind::Table && local == b"cell-range-source"
}

pub(crate) fn parse_cell_range_source(
    element: &BytesStart<'_>,
    resolver: &NamespaceResolver,
    decoder: Decoder,
) -> Result<CellRange> {
    let mut name = None;
    let mut href = None;
    let mut rows = None;
    let mut columns = None;
    let mut filter_name = None;
    let mut filter_options = None;
    let mut refresh_delay = None;
    let mut actuate_on_request = false;
    let mut actuate_seen = false;
    let mut link_type = None;
    for raw in element.attributes().with_checks(true) {
        let raw = raw.map_err(|error| {
            Error::InvalidFormat(format!("invalid ODS cell-range-source attribute: {error}"))
        })?;
        if raw.key.as_ref() == b"xmlns" || raw.key.as_ref().starts_with(b"xmlns:") {
            continue;
        }
        if raw.value.len() > validation::MAX_TEXT_BYTES {
            return Err(Error::InvalidFormat(
                "ODS cell-range-source attribute exceeds the worksheet text safety limit"
                    .to_string(),
            ));
        }
        let value = raw
            .decoded_and_normalized_value(XmlVersion::Explicit1_0, decoder)
            .map_err(|error| {
                Error::InvalidFormat(format!(
                    "invalid ODS cell-range-source attribute value: {error}"
                ))
            })?
            .into_owned();
        if value.len() > validation::MAX_TEXT_BYTES {
            return Err(Error::InvalidFormat(
                "ODS cell-range-source attribute exceeds the worksheet text safety limit"
                    .to_string(),
            ));
        }
        let (namespace, local) = resolver.resolve_attribute(raw.key);
        let namespace = match namespace {
            ResolveResult::Bound(Namespace(uri)) => uri,
            ResolveResult::Unbound => {
                return Err(Error::InvalidFormat(format!(
                    "unbound ODS cell-range-source attribute prefix for '{}'",
                    String::from_utf8_lossy(local.as_ref())
                )));
            },
            ResolveResult::Unknown(prefix) => {
                return Err(Error::InvalidFormat(format!(
                    "unbound ODS cell-range-source attribute prefix '{}'",
                    String::from_utf8_lossy(prefix.as_ref())
                )));
            },
        };
        let local = local.as_ref();
        let slot = if namespace == TABLE_NAMESPACE.as_bytes() {
            match local {
                b"name" => &mut name,
                b"last-row-spanned" => {
                    let parsed = positive(&value, "last-row-spanned")?;
                    if rows.replace(parsed).is_some() {
                        return Err(Error::InvalidFormat(
                            "duplicate table:last-row-spanned".to_string(),
                        ));
                    }
                    continue;
                },
                b"last-column-spanned" => {
                    let parsed = positive(&value, "last-column-spanned")?;
                    if columns.replace(parsed).is_some() {
                        return Err(Error::InvalidFormat(
                            "duplicate table:last-column-spanned".to_string(),
                        ));
                    }
                    continue;
                },
                b"filter-name" => &mut filter_name,
                b"filter-options" => &mut filter_options,
                b"refresh-delay" => &mut refresh_delay,
                _ => {
                    return Err(Error::InvalidFormat(format!(
                        "ODS cell-range-source refuses unknown table attribute '{}'",
                        String::from_utf8_lossy(local)
                    )));
                },
            }
        } else if namespace == XLINK_NAMESPACE.as_bytes() {
            match local {
                b"href" => &mut href,
                b"type" => &mut link_type,
                b"actuate" => {
                    if actuate_seen {
                        return Err(Error::InvalidFormat(
                            "duplicate ODS cell-range-source attribute 'actuate'".to_string(),
                        ));
                    }
                    if value != "onRequest" {
                        return Err(Error::InvalidFormat(
                            "ODS cell-range-source xlink:actuate must be 'onRequest'".to_string(),
                        ));
                    }
                    actuate_seen = true;
                    actuate_on_request = true;
                    continue;
                },
                _ => {
                    return Err(Error::InvalidFormat(format!(
                        "ODS cell-range-source refuses unknown xlink attribute '{}'",
                        String::from_utf8_lossy(local)
                    )));
                },
            }
        } else {
            return Err(Error::InvalidFormat(format!(
                "ODS cell-range-source refuses attribute '{}' in an unsupported namespace",
                String::from_utf8_lossy(local)
            )));
        };
        if slot.replace(value).is_some() {
            return Err(Error::InvalidFormat(format!(
                "duplicate ODS cell-range-source attribute '{}'",
                String::from_utf8_lossy(local)
            )));
        }
    }
    if link_type.as_deref() != Some("simple") {
        return Err(Error::InvalidFormat(
            "ODS cell-range-source requires xlink:type='simple'".to_string(),
        ));
    }
    let mut source = CellRange::new(
        name.ok_or_else(|| {
            Error::InvalidFormat("ODS cell-range-source requires table:name".to_string())
        })?,
        href.ok_or_else(|| {
            Error::InvalidFormat("ODS cell-range-source requires xlink:href".to_string())
        })?,
        rows.ok_or_else(|| {
            Error::InvalidFormat(
                "ODS cell-range-source requires table:last-row-spanned".to_string(),
            )
        })?,
        columns.ok_or_else(|| {
            Error::InvalidFormat(
                "ODS cell-range-source requires table:last-column-spanned".to_string(),
            )
        })?,
    )?;
    source.set_actuate_on_request(actuate_on_request);
    source.set_filter_name(filter_name);
    source.set_filter_options(filter_options);
    source.set_refresh_delay(refresh_delay)?;
    Ok(source)
}

fn parse_link(
    element: &BytesStart<'_>,
    resolver: &NamespaceResolver,
    decoder: Decoder,
) -> Result<Link> {
    let mut href = None;
    let mut link_type = None;
    let mut show = None;
    let mut actuate = None;
    let mut name = None;
    let mut title = None;
    let mut target_frame_name = None;
    let mut style_name = None;
    let mut visited_style_name = None;

    for raw in element.attributes().with_checks(true) {
        let raw = raw.map_err(|error| {
            Error::InvalidFormat(format!("invalid ODS text:a attribute: {error}"))
        })?;
        if raw.key.as_ref() == b"xmlns" || raw.key.as_ref().starts_with(b"xmlns:") {
            continue;
        }
        if raw.value.len() > validation::MAX_TEXT_BYTES {
            return Err(Error::InvalidFormat(
                "ODS text:a attribute value exceeds the worksheet text safety limit".to_string(),
            ));
        }
        let value = raw
            .decoded_and_normalized_value(XmlVersion::Explicit1_0, decoder)
            .map_err(|error| {
                Error::InvalidFormat(format!("invalid ODS text:a attribute value: {error}"))
            })?;
        if value.len() > validation::MAX_TEXT_BYTES {
            return Err(Error::InvalidFormat(
                "ODS text:a attribute value exceeds the worksheet text safety limit".to_string(),
            ));
        }
        let value = value.into_owned();
        let (namespace, local) = resolver.resolve_attribute(raw.key);
        let namespace = match namespace {
            ResolveResult::Bound(Namespace(uri)) => uri,
            ResolveResult::Unbound => {
                return Err(Error::InvalidFormat(format!(
                    "ODS text:a attribute '{}' is unbound",
                    String::from_utf8_lossy(local.as_ref())
                )));
            },
            ResolveResult::Unknown(prefix) => {
                return Err(Error::InvalidFormat(format!(
                    "unbound ODS text:a attribute prefix '{}'",
                    String::from_utf8_lossy(prefix.as_ref())
                )));
            },
        };
        if namespace == XLINK_NAMESPACE.as_bytes() {
            match local.as_ref() {
                b"href" => href = Some(value),
                b"type" => link_type = Some(value),
                b"show" => {
                    show = Some(Show::parse(&value).ok_or_else(|| {
                        Error::InvalidFormat(
                            "ODS text:a xlink:show must be 'new' or 'replace'".to_string(),
                        )
                    })?);
                },
                b"actuate" => {
                    actuate = Some(Actuate::parse(&value).ok_or_else(|| {
                        Error::InvalidFormat(
                            "ODS text:a xlink:actuate must be 'onRequest'".to_string(),
                        )
                    })?);
                },
                _ => {
                    return Err(Error::InvalidFormat(format!(
                        "ODS text:a refuses unknown xlink attribute '{}'",
                        String::from_utf8_lossy(local.as_ref())
                    )));
                },
            }
        } else if namespace == OFFICE_NAMESPACE.as_bytes() {
            match local.as_ref() {
                b"name" => name = Some(value),
                b"title" => title = Some(value),
                b"target-frame-name" => target_frame_name = Some(value),
                _ => {
                    return Err(Error::InvalidFormat(format!(
                        "ODS text:a refuses unknown office attribute '{}'",
                        String::from_utf8_lossy(local.as_ref())
                    )));
                },
            }
        } else if namespace == TEXT_NAMESPACE.as_bytes() {
            match local.as_ref() {
                b"style-name" => style_name = Some(value),
                b"visited-style-name" => visited_style_name = Some(value),
                _ => {
                    return Err(Error::InvalidFormat(format!(
                        "ODS text:a refuses unknown text attribute '{}'",
                        String::from_utf8_lossy(local.as_ref())
                    )));
                },
            }
        } else {
            return Err(Error::InvalidFormat(format!(
                "ODS text:a refuses unknown attribute '{}'",
                String::from_utf8_lossy(local.as_ref())
            )));
        }
    }

    let href =
        href.ok_or_else(|| Error::InvalidFormat("ODS text:a requires xlink:href".to_string()))?;
    if link_type
        .as_deref()
        .is_some_and(|link_type| link_type != "simple")
    {
        return Err(Error::InvalidFormat(
            "ODS text:a requires xlink:type='simple'".to_string(),
        ));
    }
    let mut link = Link::new(href);
    link.show = show;
    link.actuate = actuate;
    link.name = name;
    link.title = title;
    link.target_frame_name = target_frame_name;
    link.style_name = style_name;
    link.visited_style_name = visited_style_name;
    link.validate_storage()?;
    Ok(link)
}

fn positive(value: &str, name: &str) -> Result<usize> {
    let value = value
        .parse::<usize>()
        .map_err(|_error| Error::InvalidFormat(format!("ODS {name} must be a positive integer")))?;
    NonZeroUsize::new(value)
        .map(NonZeroUsize::get)
        .ok_or_else(|| Error::InvalidFormat(format!("ODS {name} must be positive")))
}

fn parse_bool(value: &str, name: &str) -> Result<bool> {
    boolean_lexical(value)
        .ok_or_else(|| Error::InvalidFormat(format!("ODS {name} has invalid Boolean value")))
}

fn set_unique<T>(slot: &mut Option<T>, value: T, name: &str) -> Result<()> {
    if slot.replace(value).is_some() {
        return Err(Error::InvalidFormat(format!(
            "ODS attribute '{name}' is duplicated by expanded name"
        )));
    }
    Ok(())
}

/// Render one worksheet as a standalone table fragment.
pub(crate) fn write_sheet(sheet: &Sheet) -> Result<String> {
    validation::validate_sheet(sheet)?;
    let mut output = String::new();
    output.push_str("<table:table xmlns:table=\"");
    output.push_str(TABLE_NAMESPACE);
    output.push_str("\" xmlns:office=\"");
    output.push_str(OFFICE_NAMESPACE);
    output.push_str("\" xmlns:text=\"");
    output.push_str(TEXT_NAMESPACE);
    output.push_str("\" xmlns:xlink=\"");
    output.push_str(XLINK_NAMESPACE);
    output.push_str("\" table:name=\"");
    output.push_str(&escape_attribute(&sheet.name));
    output.push('"');
    if let Some(style_name) = &sheet.style_name {
        output.push_str(" table:style-name=\"");
        output.push_str(&escape_attribute(style_name));
        output.push('"');
    }
    if let Some(template_name) = &sheet.template_name {
        output.push_str(" table:template-name=\"");
        output.push_str(&escape_attribute(template_name));
        output.push('\"');
    }
    write_style_usage(&mut output, &sheet.style_usage);
    if sheet.rows.is_empty() && sheet.title.is_none() && sheet.description.is_none() {
        output.push_str("/>");
        return Ok(output);
    }
    output.push('>');
    write_table_metadata(&mut output, sheet);
    for row in &sheet.rows {
        write_row(&mut output, row)?;
    }
    output.push_str("</table:table>");
    Ok(output)
}

/// Render one worksheet under an exact allocation and output byte bound.
pub(crate) fn write_sheet_bounded(sheet: &Sheet, max_bytes: usize) -> Result<String> {
    validation::validate_sheet(sheet)?;
    let mut output = String::new();
    bounded_push(&mut output, "<table:table xmlns:table=\"", max_bytes)?;
    bounded_push(&mut output, TABLE_NAMESPACE, max_bytes)?;
    bounded_push(&mut output, "\" xmlns:office=\"", max_bytes)?;
    bounded_push(&mut output, OFFICE_NAMESPACE, max_bytes)?;
    bounded_push(&mut output, "\" xmlns:text=\"", max_bytes)?;
    bounded_push(&mut output, TEXT_NAMESPACE, max_bytes)?;
    bounded_push(&mut output, "\" xmlns:xlink=\"", max_bytes)?;
    bounded_push(&mut output, XLINK_NAMESPACE, max_bytes)?;
    bounded_push(&mut output, "\" table:name=\"", max_bytes)?;
    bounded_push(&mut output, &escape_attribute(&sheet.name), max_bytes)?;
    bounded_push(&mut output, "\"", max_bytes)?;
    if let Some(style_name) = &sheet.style_name {
        bounded_push(&mut output, " table:style-name=\"", max_bytes)?;
        bounded_push(&mut output, &escape_attribute(style_name), max_bytes)?;
        bounded_push(&mut output, "\"", max_bytes)?;
    }
    if let Some(template_name) = &sheet.template_name {
        bounded_push(&mut output, " table:template-name=\"", max_bytes)?;
        bounded_push(&mut output, &escape_attribute(template_name), max_bytes)?;
        bounded_push(&mut output, "\"", max_bytes)?;
    }
    write_style_usage_bounded(&mut output, &sheet.style_usage, max_bytes)?;
    if sheet.rows.is_empty() && sheet.title.is_none() && sheet.description.is_none() {
        bounded_push(&mut output, "/>", max_bytes)?;
        return Ok(output);
    }
    bounded_push(&mut output, ">", max_bytes)?;
    write_table_metadata_bounded(&mut output, sheet, max_bytes)?;
    for row in &sheet.rows {
        write_row_bounded(&mut output, row, max_bytes, false)?;
    }
    bounded_push(&mut output, "</table:table>", max_bytes)?;
    Ok(output)
}

/// A visibility boundary can split a staged run into several physical rows.
/// Every part must retain the full row contents and their total repetition.
pub(crate) fn matches_staged_sheet(actual: &Sheet, staged: &Sheet) -> bool {
    if actual.rows.len() <= staged.rows.len() {
        return actual == staged;
    }
    let mut rows = actual.rows.iter();
    for expected in &staged.rows {
        let mut remaining = expected.repeat();
        while remaining > 0 {
            let Some(row) = rows.next() else { return false };
            if row.repeat() > remaining || !row.equivalent_run(expected) {
                return false;
            }
            remaining -= row.repeat();
        }
    }
    rows.next().is_none()
        && actual.name == staged.name
        && actual.style_name == staged.style_name
        && actual.template_name == staged.template_name
        && actual.style_usage == staged.style_usage
        && actual.title == staged.title
        && actual.description == staged.description
}

/// Render row fragments under an exact allocation and output byte bound.
pub(crate) fn write_rows_bounded(rows: &[Row], max_bytes: usize) -> Result<String> {
    write_rows_with_calcext_bounded(rows, max_bytes, SourceAttributes::default(), &[])
}

/// Attributes seen in the source rows that a rewrite of them has to restate.
#[derive(Clone, Copy, Default)]
pub(crate) struct SourceAttributes {
    /// LibreOffice's `calcext:value-type` on typed cells.
    pub(crate) calcext: bool,
    /// An `office:string-value`, which can differ from the paragraphs.
    pub(crate) string_value: bool,
}

/// Render rows for a provenance splice. With `source.calcext`, every typed cell
/// also carries LibreOffice's `calcext:value-type` restatement of its
/// `office:value-type`, as the source rows did; the row binds the
/// namespace itself.
pub(crate) fn write_rows_with_calcext_bounded(
    rows: &[Row],
    max_bytes: usize,
    source: SourceAttributes,
    mut visibility: &[(std::ops::Range<usize>, Visibility)],
) -> Result<String> {
    let mut output = String::new();
    let mut start = 0;
    for row in rows {
        let end = start + row.repeat();
        // Compaction compares cell contents, but visibility belongs to the
        // source row ranges. Emit one run per intersection without expanding it.
        while start < end {
            let (stop, flag) = match visibility.first() {
                Some((range, _)) if start < range.start => (end.min(range.start), None),
                Some((range, value)) => {
                    let stop = end.min(range.end);
                    if stop == range.end {
                        visibility = &visibility[1..];
                    }
                    (stop, Some(*value))
                },
                None => (end, None),
            };
            write_row_with_calcext_bounded(
                &mut output,
                row,
                stop - start,
                max_bytes,
                true,
                source,
                flag,
            )?;
            start = stop;
        }
    }
    if !visibility.is_empty() {
        return Err(Error::InvalidFormat(
            "ODS row replacement would discard visibility".to_owned(),
        ));
    }
    Ok(output)
}

/// The `calcext:value-type` token the row writer re-emits for an
/// `office:value-type`, or `None` for one it does not restate (`error`,
/// unknown producer tokens).
pub(crate) fn calcext_value_type_token(office: &str) -> Option<&'static str> {
    Some(match office {
        "string" => "string",
        "float" => "float",
        "currency" => "currency",
        "percentage" => "percentage",
        "boolean" => "boolean",
        "date" => "date",
        "time" => "time",
        _ => return None,
    })
}

fn calcext_token(value: &CellValue) -> Option<&'static str> {
    Some(match value {
        CellValue::Text(_) => "string",
        CellValue::Number(_) => "float",
        CellValue::Currency { .. } => "currency",
        CellValue::Percentage(_) => "percentage",
        CellValue::Boolean(_) => "boolean",
        CellValue::Date(_) => "date",
        CellValue::Time(_) => "time",
        CellValue::Empty | CellValue::Unknown { .. } => return None,
    })
}

fn bounded_push(output: &mut String, value: &str, max_bytes: usize) -> Result<()> {
    let next = output.len().checked_add(value.len()).ok_or_else(|| {
        Error::InvalidFormat("flat ODS rendered size overflows usize".to_string())
    })?;
    if next > max_bytes {
        return Err(Error::InvalidFormat(format!(
            "flat ODS rendered worksheet content exceeds the {max_bytes} byte limit"
        )));
    }
    output.try_reserve(value.len()).map_err(|_error| {
        Error::InvalidFormat("flat ODS worksheet rendering allocation failed".to_string())
    })?;
    output.push_str(value);
    Ok(())
}

fn write_style_usage(output: &mut String, usage: &crate::model::structure::StyleUsage) {
    write_optional_bool_attribute(
        output,
        "table:use-first-row-styles",
        usage.use_first_row_styles,
    );
    write_optional_bool_attribute(
        output,
        "table:use-last-row-styles",
        usage.use_last_row_styles,
    );
    write_optional_bool_attribute(
        output,
        "table:use-first-column-styles",
        usage.use_first_column_styles,
    );
    write_optional_bool_attribute(
        output,
        "table:use-last-column-styles",
        usage.use_last_column_styles,
    );
    write_optional_bool_attribute(
        output,
        "table:use-banding-rows-styles",
        usage.use_banding_row_styles,
    );
    write_optional_bool_attribute(
        output,
        "table:use-banding-columns-styles",
        usage.use_banding_column_styles,
    );
}

fn write_optional_bool_attribute(output: &mut String, name: &str, value: Option<bool>) {
    if let Some(value) = value {
        output.push(' ');
        output.push_str(name);
        output.push_str("=\"");
        output.push_str(if value { "true" } else { "false" });
        output.push('"');
    }
}

fn write_style_usage_bounded(
    output: &mut String,
    usage: &crate::model::structure::StyleUsage,
    max_bytes: usize,
) -> Result<()> {
    write_optional_bool_attribute_bounded(
        output,
        "table:use-first-row-styles",
        usage.use_first_row_styles,
        max_bytes,
    )?;
    write_optional_bool_attribute_bounded(
        output,
        "table:use-last-row-styles",
        usage.use_last_row_styles,
        max_bytes,
    )?;
    write_optional_bool_attribute_bounded(
        output,
        "table:use-first-column-styles",
        usage.use_first_column_styles,
        max_bytes,
    )?;
    write_optional_bool_attribute_bounded(
        output,
        "table:use-last-column-styles",
        usage.use_last_column_styles,
        max_bytes,
    )?;
    write_optional_bool_attribute_bounded(
        output,
        "table:use-banding-rows-styles",
        usage.use_banding_row_styles,
        max_bytes,
    )?;
    write_optional_bool_attribute_bounded(
        output,
        "table:use-banding-columns-styles",
        usage.use_banding_column_styles,
        max_bytes,
    )?;
    Ok(())
}

fn write_optional_bool_attribute_bounded(
    output: &mut String,
    name: &str,
    value: Option<bool>,
    max_bytes: usize,
) -> Result<()> {
    if let Some(value) = value {
        bounded_push(output, " ", max_bytes)?;
        bounded_push(output, name, max_bytes)?;
        bounded_push(output, "=\"", max_bytes)?;
        bounded_push(output, if value { "true" } else { "false" }, max_bytes)?;
        bounded_push(output, "\"", max_bytes)?;
    }
    Ok(())
}

fn write_table_metadata(output: &mut String, sheet: &Sheet) {
    if let Some(title) = &sheet.title {
        output.push_str("<table:title>");
        output.push_str(&escape_xml(title));
        output.push_str("</table:title>");
    }
    if let Some(description) = &sheet.description {
        output.push_str("<table:desc>");
        output.push_str(&escape_xml(description));
        output.push_str("</table:desc>");
    }
}

fn write_table_metadata_bounded(
    output: &mut String,
    sheet: &Sheet,
    max_bytes: usize,
) -> Result<()> {
    if let Some(title) = &sheet.title {
        bounded_push(output, "<table:title>", max_bytes)?;
        bounded_push(output, &escape_xml(title), max_bytes)?;
        bounded_push(output, "</table:title>", max_bytes)?;
    }
    if let Some(description) = &sheet.description {
        bounded_push(output, "<table:desc>", max_bytes)?;
        bounded_push(output, &escape_xml(description), max_bytes)?;
        bounded_push(output, "</table:desc>", max_bytes)?;
    }
    Ok(())
}

fn write_row_bounded(
    output: &mut String,
    row: &Row,
    max_bytes: usize,
    bind_namespaces: bool,
) -> Result<()> {
    write_row_with_calcext_bounded(
        output,
        row,
        row.repeat(),
        max_bytes,
        bind_namespaces,
        SourceAttributes::default(),
        None,
    )
}

pub(super) fn write_row_with_calcext_bounded(
    output: &mut String,
    row: &Row,
    repeat: usize,
    max_bytes: usize,
    bind_namespaces: bool,
    source: SourceAttributes,
    visibility: Option<Visibility>,
) -> Result<()> {
    validation::validate_cell_runs(&row.cells)?;
    bounded_push(output, "<table:table-row", max_bytes)?;
    if bind_namespaces {
        write_fragment_namespaces(output, max_bytes, source.calcext)?;
    }
    if let Some(value) = visibility {
        bounded_push(output, " table:visibility=\"", max_bytes)?;
        bounded_push(output, value.as_str(), max_bytes)?;
        bounded_push(output, "\"", max_bytes)?;
    }
    if repeat > 1 {
        bounded_push(output, " table:number-rows-repeated=\"", max_bytes)?;
        bounded_push(output, &repeat.to_string(), max_bytes)?;
        bounded_push(output, "\"", max_bytes)?;
    }
    if let Some(value) = &row.style_name {
        bounded_push(output, " table:style-name=\"", max_bytes)?;
        bounded_push(output, &escape_attribute(value), max_bytes)?;
        bounded_push(output, "\"", max_bytes)?;
    }
    if let Some(value) = &row.default_cell_style_name {
        bounded_push(output, " table:default-cell-style-name=\"", max_bytes)?;
        bounded_push(output, &escape_attribute(value), max_bytes)?;
        bounded_push(output, "\"", max_bytes)?;
    }
    if row.cells.is_empty() {
        return bounded_push(output, "/>", max_bytes);
    }
    bounded_push(output, ">", max_bytes)?;
    for cell in &row.cells {
        write_cell_bounded(output, cell, max_bytes, source, false)?;
    }
    bounded_push(output, "</table:table-row>", max_bytes)
}

fn write_fragment_namespaces(output: &mut String, max_bytes: usize, calcext: bool) -> Result<()> {
    bounded_push(
        output,
        concat!(
            " xmlns:table=\"",
            "urn:oasis:names:tc:opendocument:xmlns:table:1.0",
            "\" xmlns:office=\"",
            "urn:oasis:names:tc:opendocument:xmlns:office:1.0",
            "\" xmlns:text=\"",
            "urn:oasis:names:tc:opendocument:xmlns:text:1.0",
            "\" xmlns:xlink=\"",
            "http://www.w3.org/1999/xlink",
            "\""
        ),
        max_bytes,
    )?;
    if calcext {
        bounded_push(output, " xmlns:calcext=\"", max_bytes)?;
        bounded_push(output, CALCEXT_NAMESPACE, max_bytes)?;
        bounded_push(output, "\"", max_bytes)?;
    }
    Ok(())
}

pub(super) fn write_cell_bounded(
    output: &mut String,
    cell: &Cell,
    max_bytes: usize,
    source: SourceAttributes,
    bind_namespaces: bool,
) -> Result<()> {
    validation::validate_cell(cell)?;
    let covered = matches!(cell.merge, Merge::Covered);
    bounded_push(
        output,
        if covered {
            "<table:covered-table-cell"
        } else {
            "<table:table-cell"
        },
        max_bytes,
    )?;
    if bind_namespaces {
        write_fragment_namespaces(output, max_bytes, source.calcext)?;
    }
    if cell.repeat() > 1 {
        bounded_push(output, " table:number-columns-repeated=\"", max_bytes)?;
        bounded_push(output, &cell.repeat().to_string(), max_bytes)?;
        bounded_push(output, "\"", max_bytes)?;
    }
    if let Merge::Span { rows, columns } = cell.merge {
        bounded_push(output, " table:number-rows-spanned=\"", max_bytes)?;
        bounded_push(output, &rows.to_string(), max_bytes)?;
        bounded_push(output, "\" table:number-columns-spanned=\"", max_bytes)?;
        bounded_push(output, &columns.to_string(), max_bytes)?;
        bounded_push(output, "\"", max_bytes)?;
    }
    if let Some(value) = &cell.formula {
        bounded_push(output, " table:formula=\"", max_bytes)?;
        bounded_push(output, &escape_attribute(value), max_bytes)?;
        bounded_push(output, "\"", max_bytes)?;
    }
    if let Some(value) = &cell.style_name {
        bounded_push(output, " table:style-name=\"", max_bytes)?;
        bounded_push(output, &escape_attribute(value), max_bytes)?;
        bounded_push(output, "\"", max_bytes)?;
    }
    if !covered {
        write_value_attributes_bounded(output, &cell.value, max_bytes)?;
        // Calc shows the explicit value, so a rewritten row must keep the one
        // of a neighboring cell whose paragraphs say something else.
        if source.string_value
            && let CellValue::Text(value) = &cell.value
            && !value.is_empty()
            && *value != cell.text
        {
            bounded_push(output, " office:string-value=\"", max_bytes)?;
            bounded_push(output, &escape_attribute(value), max_bytes)?;
            bounded_push(output, "\"", max_bytes)?;
        }
        if source.calcext
            && let Some(token) = calcext_token(&cell.value)
        {
            bounded_push(output, " calcext:value-type=\"", max_bytes)?;
            bounded_push(output, token, max_bytes)?;
            bounded_push(output, "\"", max_bytes)?;
        }
    }
    if cell.text.is_empty()
        && cell.hyperlinks.is_empty()
        && matches!(cell.value, CellValue::Empty)
        && cell.formula.is_none()
        && cell.range_source.is_none()
    {
        return bounded_push(output, "/>", max_bytes);
    }
    bounded_push(output, ">", max_bytes)?;
    if let Some(source) = &cell.range_source {
        let mut source_xml = String::new();
        crate::model::source::write_cell_range_source(&mut source_xml, source);
        bounded_push(output, &source_xml, max_bytes)?;
    }
    if !cell.text.is_empty()
        || !cell.hyperlinks.is_empty()
        || matches!(cell.value, CellValue::Text(_))
    {
        write_cell_paragraphs(output, &cell.text, &cell.hyperlinks, max_bytes)?;
    }
    bounded_push(
        output,
        if covered {
            "</table:covered-table-cell>"
        } else {
            "</table:table-cell>"
        },
        max_bytes,
    )
}

fn write_value_attributes_bounded(
    output: &mut String,
    value: &CellValue,
    max_bytes: usize,
) -> Result<()> {
    match value {
        CellValue::Empty => Ok(()),
        CellValue::Text(_) => bounded_push(output, " office:value-type=\"string\"", max_bytes),
        CellValue::Number(value) => {
            bounded_push(
                output,
                " office:value-type=\"float\" office:value=\"",
                max_bytes,
            )?;
            bounded_push(output, &value.to_string(), max_bytes)?;
            bounded_push(output, "\"", max_bytes)
        },
        CellValue::Currency { value, currency } => {
            bounded_push(
                output,
                " office:value-type=\"currency\" office:value=\"",
                max_bytes,
            )?;
            bounded_push(output, &value.to_string(), max_bytes)?;
            bounded_push(output, "\" office:currency=\"", max_bytes)?;
            bounded_push(output, &escape_attribute(currency), max_bytes)?;
            bounded_push(output, "\"", max_bytes)
        },
        CellValue::Percentage(value) => {
            bounded_push(
                output,
                " office:value-type=\"percentage\" office:value=\"",
                max_bytes,
            )?;
            bounded_push(output, &value.to_string(), max_bytes)?;
            bounded_push(output, "\"", max_bytes)
        },
        CellValue::Boolean(value) => bounded_push(
            output,
            if *value {
                " office:value-type=\"boolean\" office:boolean-value=\"true\""
            } else {
                " office:value-type=\"boolean\" office:boolean-value=\"false\""
            },
            max_bytes,
        ),
        CellValue::Date(value) => {
            bounded_push(
                output,
                " office:value-type=\"date\" office:date-value=\"",
                max_bytes,
            )?;
            bounded_push(output, &escape_attribute(value), max_bytes)?;
            bounded_push(output, "\"", max_bytes)
        },
        CellValue::Time(value) => {
            bounded_push(
                output,
                " office:value-type=\"time\" office:time-value=\"",
                max_bytes,
            )?;
            bounded_push(output, &escape_attribute(value), max_bytes)?;
            bounded_push(output, "\"", max_bytes)
        },
        CellValue::Unknown { kind, value } => {
            bounded_push(output, " office:value-type=\"", max_bytes)?;
            bounded_push(output, &escape_attribute(kind), max_bytes)?;
            if let Some(value) = value {
                bounded_push(output, "\" office:value=\"", max_bytes)?;
                bounded_push(output, &escape_attribute(value), max_bytes)?;
            }
            bounded_push(output, "\"", max_bytes)
        },
    }
}

fn write_row(output: &mut String, row: &Row) -> Result<()> {
    write_row_inner(output, row, false)
}

fn write_row_inner(output: &mut String, row: &Row, bind_namespaces: bool) -> Result<()> {
    validation::validate_cell_runs(&row.cells)?;
    output.push_str("<table:table-row");
    if bind_namespaces {
        output.push_str(" xmlns:table=\"");
        output.push_str(TABLE_NAMESPACE);
        output.push_str("\" xmlns:office=\"");
        output.push_str(OFFICE_NAMESPACE);
        output.push_str("\" xmlns:text=\"");
        output.push_str(TEXT_NAMESPACE);
        output.push_str("\" xmlns:xlink=\"");
        output.push_str(XLINK_NAMESPACE);
        output.push('"');
    }
    if row.repeat() > 1 {
        output.push_str(" table:number-rows-repeated=\"");
        output.push_str(&row.repeat().to_string());
        output.push('"');
    }
    if let Some(style_name) = &row.style_name {
        output.push_str(" table:style-name=\"");
        output.push_str(&escape_attribute(style_name));
        output.push('"');
    }
    if let Some(style_name) = &row.default_cell_style_name {
        output.push_str(" table:default-cell-style-name=\"");
        output.push_str(&escape_attribute(style_name));
        output.push('"');
    }
    if row.cells.is_empty() {
        output.push_str("/>");
        return Ok(());
    }
    output.push('>');
    for cell in &row.cells {
        write_cell(output, cell)?;
    }
    output.push_str("</table:table-row>");
    Ok(())
}

fn write_cell(output: &mut String, cell: &Cell) -> Result<()> {
    write_cell_inner(output, cell, None, false)
}

pub(crate) fn write_cell_fragment(cell: &Cell, body: Option<&str>) -> Result<String> {
    let mut output = String::new();
    write_cell_inner(&mut output, cell, body, true)?;
    Ok(output)
}

fn write_cell_inner(
    output: &mut String,
    cell: &Cell,
    body: Option<&str>,
    bind_namespaces: bool,
) -> Result<()> {
    validation::validate_cell(cell)?;
    if body.is_some() && !cell.hyperlinks.is_empty() {
        return Err(Error::InvalidFormat(
            "ODS cell fragment refuses to replace modeled hyperlinks with an external body"
                .to_string(),
        ));
    }
    let covered = matches!(cell.merge, Merge::Covered);
    output.push_str(if covered {
        "<table:covered-table-cell"
    } else {
        "<table:table-cell"
    });
    if bind_namespaces {
        output.push_str(" xmlns:table=\"");
        output.push_str(TABLE_NAMESPACE);
        output.push_str("\" xmlns:office=\"");
        output.push_str(OFFICE_NAMESPACE);
        output.push_str("\" xmlns:text=\"");
        output.push_str(TEXT_NAMESPACE);
        output.push_str("\" xmlns:xlink=\"");
        output.push_str(XLINK_NAMESPACE);
        output.push('"');
    }
    if cell.repeat() > 1 {
        output.push_str(" table:number-columns-repeated=\"");
        output.push_str(&cell.repeat().to_string());
        output.push('"');
    }
    if let Merge::Span { rows, columns } = cell.merge {
        output.push_str(" table:number-rows-spanned=\"");
        output.push_str(&rows.get().to_string());
        output.push_str("\" table:number-columns-spanned=\"");
        output.push_str(&columns.get().to_string());
        output.push('"');
    }
    if let Some(formula) = &cell.formula {
        output.push_str(" table:formula=\"");
        output.push_str(&escape_attribute(formula));
        output.push('"');
    }
    if let Some(style_name) = &cell.style_name {
        output.push_str(" table:style-name=\"");
        output.push_str(&escape_attribute(style_name));
        output.push('"');
    }
    if !covered {
        write_value_attributes(output, &cell.value);
    }
    if body.is_none()
        && cell.text.is_empty()
        && cell.hyperlinks.is_empty()
        && matches!(cell.value, CellValue::Empty)
        && cell.formula.is_none()
        && cell.range_source.is_none()
    {
        output.push_str("/>");
        return Ok(());
    }
    output.push('>');
    if let Some(source) = &cell.range_source {
        crate::model::source::write_cell_range_source(output, source);
    }
    if let Some(body) = body {
        output.push_str(body);
    } else if !cell.text.is_empty()
        || !cell.hyperlinks.is_empty()
        || matches!(cell.value, CellValue::Text(_))
    {
        write_cell_paragraphs(output, &cell.text, &cell.hyperlinks, usize::MAX)?;
    }
    output.push_str(if covered {
        "</table:covered-table-cell>"
    } else {
        "</table:table-cell>"
    });
    Ok(())
}

/// Writes cell text as one `text:p` per line: the reader joins a cell's
/// paragraphs with LF, so each LF starts a new paragraph. A hyperlink that
/// spans a break is written as one anchor per paragraph.
fn write_cell_paragraphs(
    output: &mut String,
    text: &str,
    hyperlinks: &[Link],
    max_bytes: usize,
) -> Result<()> {
    let mut links = hyperlinks.iter().peekable();
    let mut start = 0usize;
    for paragraph in text.split('\n') {
        let end = start + paragraph.len();
        bounded_push(
            output,
            if requires_xml_space_preserve(paragraph) {
                "<text:p xml:space=\"preserve\">"
            } else {
                "<text:p>"
            },
            max_bytes,
        )?;
        let mut cursor = start;
        while let Some(link) = links.peek() {
            let range = link.range();
            if range.start > end || (range.start == end && end < text.len() && !range.is_empty()) {
                break;
            }
            let to = range.end.min(end);
            bounded_push(
                output,
                &litchi_odf_common::text::inline(&text[cursor..range.start.max(cursor)]),
                max_bytes,
            )?;
            if range.start >= start && range.end <= end {
                write_link_bounded(output, link, max_bytes)?;
            } else if range.start.max(start) < to {
                let mut piece = (*link).clone();
                piece.text = text[range.start.max(start)..to].to_owned();
                write_link_bounded(output, &piece, max_bytes)?;
            }
            cursor = to;
            if range.end > end {
                break;
            }
            links.next();
        }
        bounded_push(
            output,
            &litchi_odf_common::text::inline(&text[cursor..end]),
            max_bytes,
        )?;
        bounded_push(output, "</text:p>", max_bytes)?;
        start = end + 1;
    }
    Ok(())
}

fn requires_xml_space_preserve(text: &str) -> bool {
    text.bytes()
        .any(|byte| matches!(byte, b' ' | b'\t' | b'\n' | b'\r'))
}

/// Text of a link as plain characters: Calc drops `text:s`, `text:tab` and
/// `text:line-break` inside `text:a` but keeps raw white space there. A literal
/// CR becomes LF during XML input normalization.
pub(crate) fn link_text(text: &str) -> String {
    escape_xml(text).replace('\r', "&#13;")
}

fn write_link_bounded(output: &mut String, link: &Link, max_bytes: usize) -> Result<()> {
    bounded_push(
        output,
        "<text:a xlink:type=\"simple\" xlink:href=\"",
        max_bytes,
    )?;
    bounded_push(output, &escape_attribute(&link.href), max_bytes)?;
    bounded_push(output, "\"", max_bytes)?;
    if let Some(actuate) = link.actuate {
        bounded_push(output, " xlink:actuate=\"", max_bytes)?;
        bounded_push(output, actuate.as_str(), max_bytes)?;
        bounded_push(output, "\"", max_bytes)?;
    }
    if let Some(target_frame_name) = &link.target_frame_name {
        bounded_push(output, " office:target-frame-name=\"", max_bytes)?;
        bounded_push(output, &escape_attribute(target_frame_name), max_bytes)?;
        bounded_push(output, "\"", max_bytes)?;
    }
    if let Some(show) = link.show {
        bounded_push(output, " xlink:show=\"", max_bytes)?;
        bounded_push(output, show.as_str(), max_bytes)?;
        bounded_push(output, "\"", max_bytes)?;
    }
    if let Some(name) = &link.name {
        bounded_push(output, " office:name=\"", max_bytes)?;
        bounded_push(output, &escape_attribute(name), max_bytes)?;
        bounded_push(output, "\"", max_bytes)?;
    }
    if let Some(title) = &link.title {
        bounded_push(output, " office:title=\"", max_bytes)?;
        bounded_push(output, &escape_attribute(title), max_bytes)?;
        bounded_push(output, "\"", max_bytes)?;
    }
    if let Some(style_name) = &link.style_name {
        bounded_push(output, " text:style-name=\"", max_bytes)?;
        bounded_push(output, &escape_attribute(style_name), max_bytes)?;
        bounded_push(output, "\"", max_bytes)?;
    }
    if let Some(visited_style_name) = &link.visited_style_name {
        bounded_push(output, " text:visited-style-name=\"", max_bytes)?;
        bounded_push(output, &escape_attribute(visited_style_name), max_bytes)?;
        bounded_push(output, "\"", max_bytes)?;
    }
    bounded_push(output, ">", max_bytes)?;
    bounded_push(output, &link_text(&link.text), max_bytes)?;
    bounded_push(output, "</text:a>", max_bytes)
}

fn write_value_attributes(output: &mut String, value: &CellValue) {
    match value {
        CellValue::Empty => {},
        CellValue::Text(_) => output.push_str(" office:value-type=\"string\""),
        CellValue::Number(value) => {
            output.push_str(" office:value-type=\"float\" office:value=\"");
            output.push_str(&value.to_string());
            output.push('"');
        },
        CellValue::Currency { value, currency } => {
            output.push_str(" office:value-type=\"currency\" office:value=\"");
            output.push_str(&value.to_string());
            output.push_str("\" office:currency=\"");
            output.push_str(&escape_attribute(currency));
            output.push('"');
        },
        CellValue::Percentage(value) => {
            output.push_str(" office:value-type=\"percentage\" office:value=\"");
            output.push_str(&value.to_string());
            output.push('"');
        },
        CellValue::Boolean(value) => {
            output.push_str(" office:value-type=\"boolean\" office:boolean-value=\"");
            output.push_str(if *value { "true" } else { "false" });
            output.push('"');
        },
        CellValue::Date(value) => {
            output.push_str(" office:value-type=\"date\" office:date-value=\"");
            output.push_str(&escape_attribute(value));
            output.push('"');
        },
        CellValue::Time(value) => {
            output.push_str(" office:value-type=\"time\" office:time-value=\"");
            output.push_str(&escape_attribute(value));
            output.push('"');
        },
        CellValue::Unknown { kind, value } => {
            output.push_str(" office:value-type=\"");
            output.push_str(&escape_attribute(kind));
            output.push('"');
            if let Some(value) = value {
                output.push_str(" office:value=\"");
                output.push_str(&escape_attribute(value));
                output.push('"');
            }
        },
    }
}
