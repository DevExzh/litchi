//! Display fallback for fixed dates and typed cells without cached text.
//! Work on the export projection only. Edits and saves keep the original XML.

use super::attr;
use crate::elements::xml::{
    NUMBER_NAMESPACE, OFFICE_NAMESPACE, STYLE_NAMESPACE, TEXT_NAMESPACE, is_bound,
};
use chrono::{Datelike, NaiveDate};
use litchi_odf_common::namespace::TABLENS;
use quick_xml::{
    NsReader,
    events::{BytesStart, Event},
};
use std::{borrow::Cow, collections::HashMap, fmt::Write};

enum Part {
    Literal(String),
    Decimal {
        places: usize,
        digits: usize,
        grouping: bool,
    },
    Year(bool),
    Month(bool),
    Day(bool),
}

/// Simple numeric and date styles for reconstructing missing displays.
/// Unsupported formats and locales yield no substitute for cached content.
#[derive(Default)]
pub struct ValueStyles {
    formats: HashMap<String, Vec<Part>>,
    cells: HashMap<String, String>,
}

impl ValueStyles {
    /// Read supported declarations from packaged content and optional styles,
    /// or from a flat document. Automatic styles take precedence.
    #[must_use]
    pub fn from_xml(content: &str, styles: Option<&str>) -> Self {
        let mut catalog = Self::default();
        // Other vocabularies also have value attributes. With no supported
        // declarations there is no need to walk either part for cell styles.
        if !styles.into_iter().chain([content]).any(|xml| {
            ["number-style", "date-style", "percentage-style"]
                .iter()
                .any(|tag| memchr::memmem::find(xml.as_bytes(), tag.as_bytes()).is_some())
        }) {
            return catalog;
        }
        if let Some(styles) = styles {
            catalog.read(styles);
        }
        catalog.read(content);
        catalog
    }

    /// Format the stored ISO date of a fixed field using its data style.
    #[must_use]
    pub fn date(&self, data_style: &str, value: &str) -> Option<String> {
        self.render(data_style, value, true)
    }

    /// Format an office value using a named table-cell style. The value
    /// type is the cell's `office:value-type` attribute.
    #[must_use]
    pub fn cell(&self, style: &str, value_type: &str, value: &str) -> Option<String> {
        let data_style = self.cells.get(style)?;
        match value_type {
            "date" => self.date(data_style, value),
            "float" | "percentage" => self.render(data_style, value, false),
            _ => None,
        }
    }

    fn read(&mut self, xml: &str) {
        let mut r = NsReader::from_str(xml);
        r.config_mut().expand_empty_elements = true;
        let mut current = None;
        let mut parts = Vec::new();
        let mut literal = false;
        while let Ok(ev) = r.read_event() {
            if self.cells.len() + self.formats.len() >= crate::list_style::MAX_STYLES {
                break;
            }
            match ev {
                Event::Start(e) => {
                    let ns = r.resolver().resolve_element(e.name()).0;
                    let local = e.local_name();
                    let st = |key: &[u8]| attr(&r, &e, STYLE_NAMESPACE, key);
                    let num = |key: &[u8]| attr(&r, &e, NUMBER_NAMESPACE, key);
                    if is_bound(&ns, OFFICE_NAMESPACE) && local.as_ref() == b"body" {
                        break;
                    }
                    if is_bound(&ns, STYLE_NAMESPACE)
                        && local.as_ref() == b"style"
                        && st(b"family").as_deref() == Some("table-cell")
                        && let (Some(style), Some(name)) = (st(b"name"), st(b"data-style-name"))
                    {
                        self.cells.insert(style, name);
                    }
                    if !is_bound(&ns, NUMBER_NAMESPACE) {
                        current = None;
                        continue;
                    }
                    let long = || num(b"style").as_deref() == Some("long");
                    let integer = |k: &[u8]| num(k).and_then(|v| v.parse::<usize>().ok());
                    match local.as_ref() {
                        b"number-style" | b"percentage-style" | b"date-style" => {
                            parts.clear();
                            current = st(b"name").filter(|_| {
                                num(b"language").is_none_or(|v| v == "en")
                                    && num(b"country").is_none_or(|v| v == "US")
                            });
                        },
                        _ if current.is_none() => {},
                        _ if parts.len() >= 32 => current = None,
                        b"text" => literal = true,
                        b"number" if num(b"display-factor").is_none() => {
                            if let Some(places @ 0..=15) = integer(b"decimal-places")
                                && let digits @ 0..=32 = integer(b"min-integer-digits").unwrap_or(1)
                                && integer(b"min-decimal-places").is_none_or(|min| min == places)
                            {
                                parts.push(Part::Decimal {
                                    places,
                                    digits,
                                    grouping: matches!(
                                        num(b"grouping").as_deref(),
                                        Some("true" | "1")
                                    ),
                                });
                            } else {
                                current = None;
                            }
                        },
                        b"year" => parts.push(Part::Year(long())),
                        b"day" => parts.push(Part::Day(long())),
                        b"month" if !matches!(num(b"textual").as_deref(), Some("true" | "1")) => {
                            parts.push(Part::Month(long()))
                        },
                        _ => current = None,
                    }
                },
                Event::Text(t) if literal && current.is_some() => {
                    if t.len() <= 32 && t.iter().all(|c| b" -./:%,".contains(c)) {
                        parts.push(Part::Literal(String::from_utf8_lossy(&t).into_owned()));
                    } else {
                        current = None;
                    }
                },
                Event::CData(_) | Event::GeneralRef(_) => current = None,
                Event::End(e) => {
                    literal = false;
                    if matches!(
                        e.local_name().as_ref(),
                        b"number-style" | b"percentage-style" | b"date-style"
                    ) && let Some(name) = current.take()
                    {
                        self.formats.insert(name, std::mem::take(&mut parts));
                    }
                },
                Event::Eof => break,
                _ => {},
            }
        }
    }

    fn display(&self, reader: &NsReader<&[u8]>, e: &BytesStart<'_>, cell: bool) -> Option<String> {
        let ns = if cell {
            OFFICE_NAMESPACE
        } else {
            TEXT_NAMESPACE
        };
        let value = |key: &[u8]| attr(reader, e, ns, key);
        if !cell {
            if !matches!(value(b"fixed").as_deref(), Some("true" | "1")) {
                return None;
            }
            // Field styles are referenced directly on the field.
            return self.date(
                &attr(reader, e, STYLE_NAMESPACE, b"data-style-name")?,
                &value(b"date-value")?,
            );
        }
        let kind = value(b"value-type")?;
        let raw = if kind == "date" {
            value(b"date-value")?
        } else {
            value(b"value")?
        };
        self.cell(
            &attr(reader, e, TABLENS.as_bytes(), b"style-name")?,
            &kind,
            &raw,
        )
    }

    fn render(&self, style: &str, raw: &str, date: bool) -> Option<String> {
        let parts = self.formats.get(style)?;
        let day = date
            .then(|| NaiveDate::parse_from_str(raw.split('T').next()?, "%Y-%m-%d").ok())
            .flatten();
        let mut out = String::new();
        let mut displayed = false;
        for part in parts {
            match part {
                Part::Literal(s) => {
                    out.push_str(s);
                    continue;
                },
                Part::Year(long) => {
                    let year = day?.year();
                    if *long {
                        write!(out, "{year:04}").ok()?;
                    } else {
                        write!(out, "{:02}", year.rem_euclid(100)).ok()?;
                    }
                },
                Part::Month(long) => write!(
                    out,
                    "{:0width$}",
                    day?.month(),
                    width = 1 + usize::from(*long)
                )
                .ok()?,
                Part::Day(long) => write!(
                    out,
                    "{:0width$}",
                    day?.day(),
                    width = 1 + usize::from(*long)
                )
                .ok()?,
                Part::Decimal {
                    places,
                    digits,
                    grouping,
                } if !date && !displayed => {
                    let mut n: f64 = raw.parse().ok()?;
                    if parts
                        .iter()
                        .any(|p| matches!(p, Part::Literal(s) if s.contains('%')))
                    {
                        n *= 100.0;
                    }
                    if !n.is_finite() {
                        return None;
                    }
                    if n.is_sign_negative() {
                        out.push('-');
                    }
                    let formatted = format!("{:.*}", *places, n.abs());
                    let whole = formatted.find('.').unwrap_or(formatted.len());
                    let width = whole.max(*digits);
                    for (i, c) in std::iter::repeat_n('0', width - whole)
                        .chain(formatted[..whole].chars())
                        .enumerate()
                    {
                        if *grouping && i > 0 && (width - i).is_multiple_of(3) {
                            out.push(',');
                        }
                        out.push(c);
                    }
                    out.push_str(&formatted[whole..]);
                },
                _ => return None,
            }
            displayed = true;
        }
        displayed.then_some(out)
    }
}

// A stored paragraph is replaceable only when it is the cell's sole
// child, unstyled, and completely empty. Keep styled or rich content intact.
fn empty_paragraph(reader: &NsReader<&[u8]>, rest: &str) -> Option<usize> {
    let stripped = rest.trim_start();
    let mut r = quick_xml::Reader::from_str(stripped);
    let ev = r.read_event().ok()?;
    let tag = match &ev {
        Event::Start(p) | Event::Empty(p) => p,
        _ => return None,
    };
    if tag.local_name().as_ref() != b"p"
        || tag.attributes().next().is_some()
        || !is_bound(
            &reader.resolver().resolve_element(tag.name()).0,
            TEXT_NAMESPACE,
        )
    {
        return None;
    }
    if matches!(ev, Event::Start(_)) && !matches!(r.read_event().ok()?, Event::End(_)) {
        return None;
    }
    let len = rest.len() - stripped.len() + r.buffer_position() as usize;
    rest[len..].trim_start().starts_with("</").then_some(len)
}

/// Supply only missing displays. A nonempty field or cell can contain an
/// intentional cached result or rich content, which always wins.
pub(crate) fn display_source<'a>(xml: &'a str, styles: Option<&str>) -> Cow<'a, str> {
    use memchr::memmem::find;
    if find(xml.as_bytes(), b":date-value").is_none() && find(xml.as_bytes(), b":value=").is_none()
    {
        return Cow::Borrowed(xml);
    }
    let catalog = ValueStyles::from_xml(xml, styles);
    if catalog.formats.is_empty() {
        return Cow::Borrowed(xml);
    }
    let mut r = NsReader::from_str(xml);
    let mut output = String::new();
    let mut copied = 0;
    while let Ok(event) = r.read_event() {
        let empty = matches!(event, Event::Empty(_));
        let e = match event {
            Event::Start(e) | Event::Empty(e) => e,
            Event::Eof => break,
            _ => continue,
        };
        let ns = r.resolver().resolve_element(e.name()).0;
        let cell = match e.local_name().as_ref() {
            b"table-cell" if is_bound(&ns, TABLENS.as_bytes()) => true,
            b"date" if is_bound(&ns, TEXT_NAMESPACE) => false,
            _ => continue,
        };
        let at = r.buffer_position() as usize;
        let rest = &xml[at..];
        let Some(value) = catalog.display(&r, &e, cell) else {
            continue;
        };
        let consumed = if empty || rest.starts_with("</") {
            0
        } else if cell && let Some(len) = empty_paragraph(&r, rest) {
            len
        } else {
            continue;
        };
        // Format tokens emit only digits, sign and validated separators.
        // Keep generated text in an ordinary block for every consumer.
        let start = if empty { at - 2 } else { at };
        output.push_str(&xml[copied..start]);
        if empty {
            output.push('>');
        }
        if cell {
            output.push_str(r#"<p xmlns="urn:oasis:names:tc:opendocument:xmlns:text:1.0">"#);
        }
        output.push_str(&value);
        if cell {
            output.push_str("</p>");
        }
        if empty {
            output.push_str("</");
            output.push_str(&String::from_utf8_lossy(e.name().as_ref()));
            output.push('>');
        }
        copied = at + consumed;
        if output.len().saturating_sub(copied) > super::MAX_TEXT_BYTES {
            return Cow::Borrowed(xml);
        }
    }
    if copied == 0 {
        return Cow::Borrowed(xml);
    }
    output.push_str(&xml[copied..]);
    Cow::Owned(output)
}
