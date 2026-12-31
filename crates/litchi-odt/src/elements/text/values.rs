//! Display fallback for fixed dates and typed cells without cached text.
//! Work on the export projection only. Edits and saves keep the original XML.

use super::attr;
use crate::elements::xml::{
    NUMBER_NAMESPACE, OFFICE_NAMESPACE, STYLE_NAMESPACE, TEXT_NAMESPACE, is_bound,
};
use litchi_core::metadata::WallTime;
use litchi_odf_common::namespace::TABLENS;
use quick_xml::{
    NsReader,
    events::{BytesStart, Event},
};
use std::{borrow::Cow, collections::HashMap, fmt::Write};

#[derive(Clone, Copy, Debug, Default)]
enum Locale {
    #[default]
    English,
    German,
    SwissGerman,
    French,
}

impl Locale {
    fn resolve(
        tag: Option<String>,
        language: Option<String>,
        country: Option<String>,
    ) -> Option<Self> {
        let tag = tag.as_deref().map(str::to_ascii_lowercase);
        let language = language.as_deref().map(str::to_ascii_lowercase);
        let country = country.as_deref().map(str::to_ascii_lowercase);
        match (tag.as_deref(), language.as_deref(), country.as_deref()) {
            (Some("de" | "de-de"), _, _) | (None, Some("de"), None | Some("de")) => {
                Some(Self::German)
            },
            (Some("fr" | "fr-fr"), _, _) | (None, Some("fr"), None | Some("fr")) => {
                Some(Self::French)
            },
            (Some("en" | "en-us"), _, _) | (None, None | Some("en"), None | Some("us")) => {
                Some(Self::English)
            },
            _ => None,
        }
    }

    // An edited cell is formatted again, so it may use other locales with
    // the same separators as well.
    fn resolve_edited(
        tag: Option<String>,
        language: Option<String>,
        country: Option<String>,
    ) -> Option<Self> {
        match (tag.is_none(), language.as_deref(), country.as_deref()) {
            (true, Some("es"), Some("ES"))
            | (true, Some("it"), Some("IT"))
            | (true, Some("nl"), Some("NL")) => Some(Self::German),
            (true, Some("de"), Some("CH")) => Some(Self::SwissGerman),
            (true, Some("en"), Some("GB")) => Some(Self::English),
            _ => Self::resolve(tag, language, country),
        }
    }

    // Round the lexical decimal, before a binary conversion can displace
    // a midpoint. Scaling a percentage just moves the decimal point.
    fn decimal(
        self,
        raw: &str,
        places: usize,
        minimum: usize,
        grouping: bool,
        percent: bool,
    ) -> Option<String> {
        let raw = raw.trim();
        if raw.len() > crate::list_style::MAX_VALUE || !raw.parse::<f64>().ok()?.is_finite() {
            return None;
        }
        let negative = raw.starts_with('-');
        let unsigned = raw.strip_prefix(['+', '-']).unwrap_or(raw);
        let (mantissa, exponent) = match unsigned.split_once(['e', 'E']) {
            Some((m, e)) => (m, e.parse::<i32>().ok()?),
            None => (unsigned, 0),
        };
        let mut digits: Vec<_> = mantissa.bytes().filter(u8::is_ascii_digit).collect();
        let first = digits
            .iter()
            .position(|&v| v != b'0')
            .unwrap_or(digits.len());
        let mut point = mantissa.find('.').unwrap_or(mantissa.len()) as i64
            + i64::from(exponent)
            + if percent { 2 } else { 0 }
            - first as i64;
        if first == digits.len() {
            digits.clear();
        } else {
            if point > 309 {
                return None;
            }
            digits.drain(..first);
            // Writer normalizes to 15 significant digits before applying
            // the requested precision. A carry can shift the decimal point.
            if digits.len() > 15 {
                round_digits(&mut digits, 15);
                point += (digits.len() - 15) as i64;
            }
            round_digits(&mut digits, point + places as i64);
        }
        let (thousands, decimal) = match self {
            Self::English => (',', '.'),
            Self::German => ('.', ','),
            Self::SwissGerman => ('\'', '.'),
            Self::French => ('\u{a0}', ','),
        };
        let width = digits
            .len()
            .saturating_sub(places)
            .max(minimum)
            .max(usize::from(places == 0));
        let mut out = String::new();
        if negative && digits.iter().any(|&b| b != b'0') {
            out.push('-');
        }
        let pad = width + places - digits.len();
        for (i, c) in std::iter::repeat_n(b'0', pad).chain(digits).enumerate() {
            if i == width {
                out.push(decimal);
            } else if grouping && i > 0 && i < width && (width - i).is_multiple_of(3) {
                out.push(thousands);
            }
            out.push(char::from(c));
        }
        Some(out)
    }
}

/// Writer caps fixed decimal styles here even for smaller stored numbers.
pub(crate) const MAX_DECIMALS: usize = 98;

/// An amount with a fixed number of decimal places, as Writer shows it.
pub(crate) fn fixed(value: f64, places: usize) -> Option<String> {
    Locale::English.decimal(&format!("{value:e}"), places, 1, false, false)
}

fn round_digits(digits: &mut Vec<u8>, keep: i64) {
    let round = keep >= 0 && digits.get(keep as usize).is_some_and(|&c| c >= b'5');
    digits.resize(keep.max(0) as usize, b'0');
    if round {
        for d in digits.iter_mut().rev() {
            if *d < b'9' {
                *d += 1;
                return;
            }
            *d = b'0';
        }
        digits.insert(0, b'1');
    }
}

// Unicode Space_Separator (Zs) excludes line breaks and control characters.
fn is_separator(ch: char) -> bool {
    matches!(
        ch,
        '-' | '.' | '/' | ':' | '%' | ',' | ' ' | '\u{a0}' | '\u{1680}' | '\u{2000}'
            ..='\u{200a}' | '\u{202f}' | '\u{205f}' | '\u{3000}'
    )
}

#[derive(Debug)]
enum Part {
    Literal(String),
    Nonnegative(String),
    Decimal {
        places: usize,
        required: usize,
        digits: usize,
        grouping: bool,
        percentage_style: bool,
        locale: Locale,
    },
    Year(bool),
    Month(bool),
    Day(bool),
    Clock(usize, bool),
    AmPm(bool),
}

/// Simple numeric and date styles for reconstructing missing displays.
/// Decimal displays use up to 15 significant digits before rounding to
/// the requested decimal places.
/// Unsupported formats and locales yield no substitute for cached content.
#[derive(Debug, Default)]
pub struct ValueStyles {
    /// Accept every literal and the formats of new values, not only what can
    /// replace a missing display.
    edited: bool,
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

    /// Read the styles that can display a new value of an existing cell.
    pub(crate) fn for_edit(content: &str, styles: &str) -> Self {
        let mut catalog = Self {
            edited: true,
            ..Self::default()
        };
        catalog.read(styles);
        catalog.read(content);
        catalog
    }

    /// Display a new amount, date or clock time. `None` if the style has
    /// parts that cannot be reproduced.
    pub(crate) fn edited(&self, data_style: &str, value: &str, date: bool) -> Option<String> {
        self.render(data_style, value, date)
    }

    /// Read styles only when the document references a display format.
    /// Attribute values and names are resolved by the XML reader, including
    /// legal whitespace around the equals sign.
    #[must_use]
    pub fn for_display(content: &str, styles: Option<&str>) -> Self {
        use memchr::memmem::{find, find_iter};
        // This is only a negative filter. The namespace-aware reader
        // identifies actual attributes and accepts any XML prefix.
        let has_values = find(content.as_bytes(), b":date-value").is_some()
            || find_iter(content.as_bytes(), b":value").any(|at| {
                content.as_bytes()[at + 6..]
                    .trim_ascii_start()
                    .starts_with(b"=")
            });
        if has_values
            && [Some(content), styles]
                .into_iter()
                .flatten()
                .any(|part| find(part.as_bytes(), b":data-style-name").is_some())
        {
            Self::from_xml(content, styles)
        } else {
            Self::default()
        }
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
        let mut percentage_style = false;
        let mut french_date = false;
        let mut german_clock = None;
        let mut locale = Locale::default();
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
                        if self.edited && current.is_some() && is_bound(&ns, STYLE_NAMESPACE) {
                            match local.as_ref() {
                                b"text-properties" => continue,
                                b"map"
                                    if st(b"condition").as_deref() == Some("value()>=0")
                                        && let Some(style) = st(b"apply-style-name")
                                        && parts.len() < 32 =>
                                {
                                    parts.push(Part::Nonnegative(style));
                                    continue;
                                },
                                _ => {},
                            }
                        }
                        current = None;
                        continue;
                    }
                    let long = || num(b"style").as_deref() == Some("long");
                    let integer = |k: &[u8]| num(k).and_then(|v| v.parse::<usize>().ok());
                    match local.as_ref() {
                        b"currency-style" | b"time-style" if !self.edited => {},
                        b"number-style" | b"percentage-style" | b"date-style"
                        | b"currency-style" | b"time-style" => {
                            parts.clear();
                            percentage_style = local.as_ref() == b"percentage-style";
                            current = st(b"name");
                            let resolve = if self.edited {
                                Locale::resolve_edited
                            } else {
                                Locale::resolve
                            };
                            if let Some(selected) =
                                resolve(num(b"rfc-language-tag"), num(b"language"), num(b"country"))
                            {
                                locale = selected;
                            } else {
                                current = None;
                            }
                            if self.edited && local.as_ref() == b"time-style" {
                                german_clock = match num(b"language").as_deref() {
                                    Some("de") => Some(true),
                                    Some("fr" | "en") | None => Some(false),
                                    _ => None,
                                };
                            }
                            // Writer takes these formats from its locale data,
                            // not from the parts written here.
                            french_date =
                                self.edited && num(b"format-source").as_deref() == Some("language");
                            if french_date
                                && !(matches!(locale, Locale::French)
                                    && local.as_ref() == b"date-style"
                                    && num(b"automatic-order").as_deref() == Some("true"))
                            {
                                current = None;
                            }
                        },
                        _ if current.is_none() => {},
                        _ if parts.len() >= 32 => current = None,
                        b"text" => literal = true,
                        b"currency-symbol" if self.edited => literal = true,
                        b"number" if num(b"display-factor").is_none() => {
                            let declared = integer(b"decimal-places");
                            let general = (self.edited && declared.is_none()).then_some(2);
                            let min = integer(b"min-decimal-places");
                            if let Some(places @ 0..=MAX_DECIMALS) = declared.or(general)
                                && let digits @ 0..=64 = integer(b"min-integer-digits").unwrap_or(1)
                                && (self.edited || (places <= 15 && digits <= 32))
                                && let required =
                                    min.unwrap_or(if general.is_some() { 0 } else { places })
                                && (required == places || self.edited && required < places)
                                && !(self.edited && num(b"decimal-replacement").is_some())
                            {
                                parts.push(Part::Decimal {
                                    percentage_style,
                                    places,
                                    required,
                                    digits,
                                    locale,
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
                        b"am-pm"
                            if self.edited
                                && let Some(german) = german_clock =>
                        {
                            parts.push(Part::AmPm(german));
                        },
                        b"hours" | b"minutes" | b"seconds"
                            if self.edited
                                && integer(b"decimal-places").unwrap_or_default() == 0 =>
                        {
                            let at = match local.as_ref() {
                                b"hours" => 0,
                                b"minutes" => 1,
                                _ => 2,
                            };
                            parts.push(Part::Clock(at, long()));
                        },
                        _ => current = None,
                    }
                },
                Event::Text(t) if literal && current.is_some() => {
                    if parts.len() < 32
                        && t.len() <= 32
                        && let Ok(value) = std::str::from_utf8(&t)
                        && (self.edited || value.chars().all(is_separator))
                    {
                        parts.push(Part::Literal(value.to_owned()));
                    } else {
                        current = None;
                    }
                },
                Event::GeneralRef(reference) if literal && current.is_some() => {
                    if parts.len() < 32
                        && let Some(ch) = if self.edited {
                            litchi_odf_common::core::xml::decode_reference(&reference).ok()
                        } else {
                            reference.resolve_char_ref().ok().flatten()
                        }
                        && (self.edited || is_separator(ch))
                    {
                        parts.push(Part::Literal(ch.to_string()));
                    } else {
                        current = None;
                    }
                },
                Event::CData(_) | Event::GeneralRef(_) => current = None,
                Event::End(e) => {
                    literal = false;
                    if matches!(
                        e.local_name().as_ref(),
                        b"number-style"
                            | b"percentage-style"
                            | b"date-style"
                            | b"currency-style"
                            | b"time-style"
                    ) && let Some(name) = current.take()
                    {
                        // French short dates saved with language-dependent
                        // ordering have no explicit field widths in the XML.
                        if french_date {
                            match &mut parts[..] {
                                [
                                    Part::Day(d),
                                    Part::Literal(a),
                                    Part::Month(m),
                                    Part::Literal(b),
                                    Part::Year(y),
                                ] if a == "/" && b == "/" => {
                                    *d = true;
                                    *m = true;
                                    *y = true;
                                },
                                _ => continue,
                            }
                        }
                        // Writer treats a literal French grouping separator
                        // as a plain space. Actual digit groups keep U+00A0.
                        if matches!(locale, Locale::French)
                            && e.local_name().as_ref() != b"date-style"
                        {
                            for part in &mut parts {
                                if let Part::Literal(value) = part
                                    && value.contains('\u{a0}')
                                {
                                    *value = value.replace('\u{a0}', " ");
                                }
                            }
                        }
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
        let parts = self.formats.get(style)?.as_slice();
        // Writer's default currency has a separate style for nonnegative
        // amounts. The negative branch contains the sign as literal text,
        // even when the displayed magnitude rounds to zero.
        let (parts, raw) = match parts {
            [negative @ .., Part::Nonnegative(other)] => match raw.strip_prefix('-') {
                Some(amount) => (negative, amount),
                None => (self.formats.get(other)?.as_slice(), raw),
            },
            _ => (parts, raw),
        };
        let day = date
            .then(|| WallTime::date(raw.split('T').next()?))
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
                    let year = day?.year;
                    if *long {
                        write!(out, "{year:04}").ok()?;
                    } else {
                        write!(out, "{:02}", year.rem_euclid(100)).ok()?;
                    }
                },
                Part::Month(long) => write!(
                    out,
                    "{:0width$}",
                    day?.month,
                    width = 1 + usize::from(*long)
                )
                .ok()?,
                Part::Day(long) => {
                    write!(out, "{:0width$}", day?.day, width = 1 + usize::from(*long)).ok()?
                },
                Part::Clock(0, long) if matches!(parts.last(), Some(Part::AmPm(_))) => {
                    let hour = raw.get(..2)?.parse::<u8>().ok()?;
                    let hour = (hour + 11) % 12 + 1;
                    write!(out, "{hour:0width$}", width = 1 + usize::from(*long)).ok()?;
                },
                Part::AmPm(german) => {
                    let pm = raw.get(..2)? >= "12";
                    out.push_str(match (*german, pm) {
                        (false, false) => "AM",
                        (false, true) => "PM",
                        (true, false) => "vorm.",
                        (true, true) => "nachm.",
                    });
                },
                Part::Clock(at, long) => {
                    let field = raw.split(':').nth(*at)?;
                    out.push_str(if *long {
                        field
                    } else {
                        field.strip_prefix('0').unwrap_or(field)
                    });
                },
                Part::Decimal {
                    places,
                    required,
                    digits,
                    grouping,
                    percentage_style,
                    locale,
                } if !date && !displayed => {
                    let percent = *percentage_style
                        && parts
                            .iter()
                            .any(|p| matches!(p, Part::Literal(s) if s.contains('%')));
                    let text = locale.decimal(raw, *places, *digits, *grouping, percent)?;
                    let mut text = text.as_str();
                    for _ in *required..*places {
                        let Some(short) = text.strip_suffix('0') else {
                            break;
                        };
                        text = short;
                    }
                    if *required == 0 && *places != 0 {
                        text = text.strip_suffix(['.', ',']).unwrap_or(text);
                    }
                    if self.edited
                        && let Some(amount) = text.strip_prefix('-')
                    {
                        // The sign of an amount precedes its currency.
                        out.insert(0, '-');
                        text = amount;
                    }
                    out.push_str(text);
                },
                _ => return None,
            }
            displayed = true;
        }
        displayed.then_some(out)
    }
}

// An empty cell may contain indentation, a paragraph and styled empty
// spans. Preserve every other child, especially explicit space controls.
// Local namespace declarations take the conservative path as well.
fn empty_cell(reader: &NsReader<&[u8]>, rest: &str) -> Option<usize> {
    let offsets = crate::core::private::XmlOffsets::new(rest);
    // This is the inside of a cell. A leading U+FEFF is real content.
    if offsets.start() != 0 {
        return None;
    }
    let mut r = quick_xml::Reader::from_str(rest);
    let mut depth = 0usize;
    let mut paragraph = false;
    loop {
        let at = offsets.position(r.buffer_position()).ok()?;
        if depth == 0 && rest[at..].starts_with("</") {
            return Some(at);
        }
        let event = r.read_event().ok()?;
        match &event {
            Event::Start(tag) | Event::Empty(tag) => {
                let expected = if depth == 0 && !paragraph {
                    paragraph = true;
                    b"p".as_slice()
                } else if depth > 0 {
                    b"span"
                } else {
                    return None;
                };
                if tag.local_name().as_ref() != expected
                    || !is_bound(
                        &reader.resolver().resolve_element(tag.name()).0,
                        TEXT_NAMESPACE,
                    )
                    || tag.attributes().any(|a| {
                        !a.is_ok_and(|a| {
                            a.key.local_name().as_ref() == b"style-name"
                                && is_bound(
                                    &reader.resolver().resolve_attribute(a.key).0,
                                    TEXT_NAMESPACE,
                                )
                        })
                    })
                {
                    return None;
                }
                depth += usize::from(matches!(event, Event::Start(_)));
            },
            Event::End(_) => depth = depth.checked_sub(1)?,
            Event::Text(t) if t.trim_ascii().is_empty() => {},
            Event::Comment(_) => {},
            _ => return None,
        }
    }
}

/// Supply only missing displays. A nonempty field or cell can contain an
/// intentional cached result or rich content, which always wins.
pub(crate) fn display_source<'a>(xml: &'a str, styles: Option<&str>) -> Cow<'a, str> {
    let catalog = ValueStyles::for_display(xml, styles);
    if catalog.formats.is_empty() {
        return Cow::Borrowed(xml);
    }
    let offsets = crate::core::private::XmlOffsets::new(xml);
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
        let Ok(at) = offsets.position(r.buffer_position()) else {
            return Cow::Borrowed(xml);
        };
        let rest = &xml[at..];
        let Some(value) = catalog.display(&r, &e, cell) else {
            continue;
        };
        let consumed = if empty || rest.starts_with("</") {
            0
        } else if cell && let Some(len) = empty_cell(&r, rest) {
            len
        } else {
            continue;
        };
        // Format tokens emit only digits, sign and validated separators.
        // Keep generated text in an ordinary block for every consumer.
        let start = if empty { at.saturating_sub(2) } else { at };
        let Some(before) = xml.get(copied..start) else {
            return Cow::Borrowed(xml);
        };
        output.push_str(before);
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
