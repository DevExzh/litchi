//! Writer stores the cached value, its number style and the displayed paragraph separately.

pub(in crate::body) mod formula;
mod localized;
mod results;

use super::{
    Body, BodyEdits, Claim, Kind, Node, NodeId, Ns, Result, StyleAllocator, node, start_tag_range,
    table::unsupported, xml,
};
use crate::elements::text::{MAX_DECIMALS, fixed};
use std::borrow::Cow;

#[derive(Clone, Copy, Debug, PartialEq, Eq)]
enum Format {
    Number,
    Date,
    Time,
    Percentage,
    Currency,
}

impl Format {
    fn name(self) -> &'static str {
        match self {
            Self::Number => "float",
            Self::Date => "date",
            Self::Time => "time",
            Self::Percentage => "percentage",
            Self::Currency => "currency",
        }
    }

    fn attribute(self) -> &'static str {
        match self {
            Self::Date => "date-value",
            Self::Time => "time-value",
            _ => "value",
        }
    }
}

/// A Writer cell's typed value and optional formula with that cached result.
#[derive(Clone, Debug)]
pub struct CellValue {
    format: Format,
    raw: String,
    display: String,
    currency: Option<String>,
    formula: Option<String>,
    pub(in crate::body::edit) keep_style: bool,
}

pub(super) static VALUE_ATTRIBUTES: &[&str] = &[
    "value",
    "date-value",
    "time-value",
    "boolean-value",
    "string-value",
];

fn number(s: &str) -> Option<f64> {
    let n = s.parse::<f64>().ok().filter(|n| n.is_finite())?;
    // A decimal or exponent spelling must not conceal lost integer
    // digits or a nonzero input that underflowed to zero.
    fn significant(s: &str) -> impl Iterator<Item = u8> + '_ {
        s.bytes()
            .take_while(|&b| b != b'e' && b != b'E')
            .filter(u8::is_ascii_digit)
            .skip_while(|&b| b == b'0')
    }
    if n == 0.0 {
        return significant(s).next().is_none().then_some(0.0);
    }
    if s.len() >= 16 || n.abs() > 9_007_199_254_740_992.0 {
        let stored = n.abs().to_string();
        let mut digits = significant(s);
        let mut actual = significant(&stored);
        let mut count = 0;
        loop {
            let a = digits.next();
            let b = actual.next();
            if a.is_none() && b.is_none() {
                break;
            }
            if a.unwrap_or(b'0') != b.unwrap_or(b'0') {
                return None;
            }
            count += 1;
            if count > 15 && n.abs() > 9_007_199_254_740_992.0 && a.is_some_and(|v| v != b'0') {
                return None;
            }
        }
    }
    Some(n)
}

// Shift the decimal point on the wire. Multiplication by 100 can turn
// a stored 0.29 into 28.999999999999996 percent.
fn percent(n: f64, shift: i32) -> Option<f64> {
    let text = format!("{n:e}");
    let (digits, exponent) = text.split_once('e')?;
    number(&format!(
        "{digits}e{}",
        exponent.parse::<i32>().ok()? + shift
    ))
}

impl CellValue {
    /// Parse a number, calendar date, clock time, percentage or currency amount.
    #[must_use]
    pub fn parse(value: &str) -> Option<Self> {
        use Format::*;
        let mut currency = None;
        let (format, raw, display) = if let Some(s) = value.strip_suffix('%') {
            let n = number(s)?;
            let fraction = percent(n, -2)?;
            if percent(fraction, 2)? != n {
                return None;
            }
            let display = format!("{}%", fixed(n, 2)?);
            (Percentage, fraction.to_string(), display)
        } else if let Some((code, amount)) = value.split_once(' ') {
            if code.len() != 3 || !code.bytes().all(|b| b.is_ascii_uppercase()) {
                return None;
            }
            let n = number(amount)?;
            currency = Some(code.to_owned());
            let amount = fixed(n, 2)?;
            let (sign, amount) = match amount.strip_prefix('-') {
                Some(amount) => ("-", amount),
                None => ("", amount.as_str()),
            };
            let display = if code == "USD" {
                format!("{sign}${amount}")
            } else {
                format!("{sign}{code} {amount}")
            };
            (Currency, n.to_string(), display)
        } else if value.len() == 10 && value.as_bytes()[4] == b'-' {
            let date = litchi_core::metadata::WallTime::date(value)?;
            if value < "1582-10-15" || date.civil().is_none() {
                return None;
            }
            (Date, value.to_owned(), value.to_owned())
        } else if value.contains(':') {
            let mut parts = value.split(':');
            let mut part = |limit| {
                let s = parts.next()?;
                (s.len() == 2
                    && s.bytes().all(|b| b.is_ascii_digit())
                    && s.parse::<u8>().ok()? < limit)
                    .then_some(s)
            };
            let (h, m, s) = (part(24)?, part(60)?, part(60)?);
            if parts.next().is_some() {
                return None;
            }
            (Time, format!("PT{h}H{m}M{s}S"), value.to_owned())
        } else {
            let n = number(value)?;
            let raw = n.to_string();
            let display = if let Some((_, fraction)) = raw.split_once('.') {
                fixed(n, fraction.len().min(MAX_DECIMALS))?
            } else {
                raw.clone()
            };
            (Number, raw, display)
        };
        Some(Self {
            format,
            raw,
            display,
            currency,
            formula: None,
            keep_style: false,
        })
    }

    /// The stored OpenDocument type of this result.
    #[must_use]
    pub fn value_type(&self) -> &'static str {
        self.format.name()
    }

    /// The visible text for the default number style.
    #[must_use]
    pub fn display(&self) -> &str {
        &self.display
    }

    /// Attach a Writer expression. The result is supplied by the caller.
    #[must_use]
    pub fn with_formula(mut self, expression: &str) -> Option<Self> {
        let expression = expression.strip_prefix('=').unwrap_or(expression).trim();
        if !Self::valid_formula(expression) {
            return None;
        }
        self.formula = Some(format!("ooow:{expression}"));
        Some(self)
    }

    /// Whether a Writer expression fits in a cell attribute.
    #[must_use]
    pub fn valid_formula(expression: &str) -> bool {
        !expression.trim().trim_start_matches('=').trim().is_empty()
            && expression.len() <= 8192
            && !expression.chars().any(char::is_control)
            && xml::check_text(expression, "formula").is_ok()
    }

    /// Memory to reserve when staging this assignment.
    #[must_use]
    pub fn staged_bytes(&self) -> usize {
        size_of::<Self>()
            + self.raw.len()
            + self.display.len()
            + self.formula.as_ref().map_or(0, String::len)
            + 3
    }

    /// Whether the cell already holds this cached value, without stale attributes.
    ///
    /// # Errors
    /// Returns an error when the displayed text cannot be read.
    pub fn matches(&self, cell: Node<'_>) -> Result<bool> {
        let attr = |key| cell.raw_attribute(Ns::Office, key);
        if attr("value-type").as_deref() != Some(self.format.name())
            || attr("currency").as_deref() != self.currency.as_deref()
        {
            return Ok(false);
        }
        for &name in VALUE_ATTRIBUTES {
            if name != self.format.attribute() && attr(name).is_some() {
                return Ok(false);
            }
        }
        let Some(raw) = attr(self.format.attribute()) else {
            return Ok(false);
        };
        if raw != self.raw
            && (matches!(self.format, Format::Date | Format::Time)
                || number(&raw) != number(&self.raw))
        {
            return Ok(false);
        }
        let text = cell.text()?;
        Ok(text == self.display
            || !text.is_empty()
                && Self::parse(&text).is_none_or(|visible| {
                    visible.format == self.format
                        && visible.raw == self.raw
                        && visible.currency == self.currency
                }))
    }

    pub(super) fn attributes(&self, changes: &mut Vec<(Ns, &'static str, Option<String>)>) {
        changes.push((Ns::Office, "value-type", Some(self.format.name().into())));
        for &key in VALUE_ATTRIBUTES {
            changes.push((
                Ns::Office,
                key,
                (key == self.format.attribute()).then(|| self.raw.clone()),
            ));
        }
        changes.push((Ns::Office, "currency", self.currency.clone()));
        changes.push((Ns::Table, "formula", self.formula.clone()));
    }
}

impl<'a> Node<'a> {
    /// The cached cell value in the spelling accepted by [CellValue::parse].
    #[must_use]
    pub fn cell_value(self) -> Option<Cow<'a, str>> {
        if !self.start_tag().contains("value")
            || self.start_tag().contains(r#":value-type="string""#)
        {
            return None;
        }
        let attr = |key| self.raw_attribute(Ns::Office, key);
        let kind = attr("value-type")?;
        match kind.as_ref() {
            "float" => attr("value"),
            "date" => attr("date-value"),
            "time" => {
                let raw = attr("time-value")?;
                let (h, rest) = raw.strip_prefix("PT")?.split_once('H')?;
                let (m, s) = rest.strip_suffix('S')?.split_once('M')?;
                Some(
                    format!(
                        "{:02}:{:02}:{:02}",
                        h.parse::<u8>().ok()?,
                        m.parse::<u8>().ok()?,
                        s.parse::<u8>().ok()?
                    )
                    .into(),
                )
            },
            "currency" => Some(format!("{} {}", attr("currency")?, attr("value")?).into()),
            "percentage" => Some(format!("{}%", percent(number(&attr("value")?)?, 2)?).into()),
            _ => None,
        }
    }

    /// The expression of a Writer table formula, without its namespace prefix.
    #[must_use]
    pub fn cell_formula(self) -> Option<Cow<'a, str>> {
        if !self.start_tag().contains(":formula") || !self.accepts_writer_formula() {
            return None;
        }
        match self.raw_attribute(Ns::Table, "formula")? {
            Cow::Borrowed(s) => Some(s.strip_prefix("ooow:")?.into()),
            Cow::Owned(s) => Some(Cow::Owned(s.strip_prefix("ooow:")?.to_owned())),
        }
    }

    /// Whether the cell carries a formula, including those in other dialects.
    #[must_use]
    pub fn has_cell_formula(self) -> bool {
        self.raw_attribute(Ns::Table, "formula").is_some()
    }

    /// Whether one stored Writer cell can receive an individual value.
    ///
    /// # Errors
    /// Returns the grid constraint for a covered or repeated cell.
    pub fn check_value_target(self) -> Result<()> {
        self.check_table_target(Kind::Cell)
    }

    pub(super) fn protected_cell(self) -> bool {
        self.table_base()
            .and_then(|base| {
                self.body()
                    .table_attribute(&base, "table-cell", Ns::Style, "cell-protect")
            })
            .is_some_and(|p| p.split_ascii_whitespace().any(|v| v == "protected"))
            || self
                .raw_attribute(Ns::Table, "protected")
                .is_some_and(|p| p != "false" && p != "0")
    }

    /// Whether a note in the cell keeps it from holding a value. Writer drops
    /// such a note when it imports a numeric cell.
    #[must_use]
    pub fn has_cell_note(self) -> bool {
        self.cell_nodes()
            .any(|child| matches!(child.kind(), Kind::Footnote | Kind::Endnote))
    }

    /// Whether the Writer formula prefix is available on this cell.
    #[must_use]
    pub fn accepts_writer_formula(self) -> bool {
        !xml::attributes(self.start_tag()).any(|(k, v)| {
            k == "xmlns:ooow" && xml::unescape(v) != litchi_odf_common::namespace::OOOWNS
        })
    }

    /// Whether the cell has non-text content to account for on replay.
    #[must_use]
    pub fn has_cell_value(self) -> bool {
        let tag = self.start_tag();
        tag.contains(":formula")
            || (tag.contains("value")
                && !tag.contains(r#":value-type="string""#)
                && self
                    .raw_attribute(Ns::Office, "value-type")
                    .is_some_and(|v| v != "string"))
    }
}

impl BodyEdits {
    pub(crate) fn set_cell_value(
        &mut self,
        body: Body<'_>,
        id: NodeId,
        value: &CellValue,
    ) -> Result<()> {
        let target = node(body, id)?;
        target.check_value_target()?;
        // Writer drops a note on import of a numeric cell, even when its
        // anchor and body are still in the XML.
        for child in target.cell_nodes() {
            match child.kind() {
                Kind::Footnote => {
                    return Err(unsupported(
                        "move the footnote out of this Writer cell before setting a value",
                    ));
                },
                Kind::Endnote => {
                    return Err(unsupported(
                        "move the endnote out of this Writer cell before setting a value",
                    ));
                },
                _ => {},
            }
        }
        if target.protected_cell() {
            return Err(unsupported(
                "unprotect the Writer cell before changing its value",
            ));
        }
        if let Some(expr) = &value.formula
            && (!target.accepts_writer_formula()
                || expr
                    .strip_prefix("ooow:")
                    .and_then(|s| target.writer_formula(s))
                    .as_deref()
                    != expr.strip_prefix("ooow:"))
        {
            return Err(unsupported(
                "use Writer formula syntax and references to existing cells with the Writer namespace",
            ));
        }
        if let Some(expr) = &value.formula {
            self.check_precedents(target, expr)?;
        }
        let mut value = value.clone();
        value.retain_style(target)?;
        if self
            .nodes
            .get(&id.0)
            .is_some_and(|edit| edit.text.is_some())
            || target.text()? != value.display
        {
            self.set_text(body, id, value.display.clone())?;
        } else {
            self.claim(body, id, start_tag_range(target), Claim::StartTag)?;
        }
        self.changed_input(target);
        self.edit_mut(id).cell_value = Some(Box::new(value));
        Ok(())
    }
}

// The style index contains style:style elements only. Reserve data style names
// separately and only on the first typed write, including common styles.
fn reserved_names(body: Body<'_>) -> std::collections::HashSet<usize> {
    let mut names = std::collections::HashSet::new();
    // Reserving a suffix even when it occurs outside a style name is safe.
    for part in [&body.content()[..body.root().range().start], body.styles] {
        let source = if part.contains("&#") {
            xml::unescape(part)
        } else {
            Cow::Borrowed(part)
        };
        for tail in source.split("litchi_Data").skip(1) {
            let len = tail.bytes().take_while(u8::is_ascii_digit).count();
            if let Ok(index) = tail[..len].parse::<usize>() {
                names.insert(index);
            }
        }
    }
    names
}

impl CellValue {
    pub(super) fn data_style(&self, body: Body<'_>, styles: &mut StyleAllocator) -> String {
        use Format::*;
        let precision = if self.format == Number {
            self.display
                .split_once('.')
                .map_or(0, |(_, fraction)| fraction.len())
        } else {
            2
        };
        let key = format!(
            "data\0{}{}:{precision}",
            self.format.name(),
            self.currency.as_deref().unwrap_or_default()
        );
        if let Some(name) = styles.keys.get(&key) {
            return name.clone();
        }
        let reserved = styles
            .data_names
            .get_or_insert_with(|| reserved_names(body));
        let name = loop {
            styles.counter += 1;
            if !reserved.contains(&styles.counter) {
                break format!("litchi_Data{}", styles.counter);
            }
        };
        let tag = if self.format == Number {
            "number"
        } else {
            self.format.name()
        };
        let mut out = format!(
            r#"<number:{tag}-style xmlns:number="{}" xmlns:style="{}" style:name="{name}" number:language="en" number:country="US">"#,
            litchi_odf_common::namespace::NUMBERNS,
            litchi_odf_common::namespace::STYLENS
        );
        match self.format {
            Number => out.push_str(&format!(r#"<number:number number:decimal-places="{precision}" number:min-decimal-places="{precision}" number:min-integer-digits="1"/>"#)),
            Date => out.push_str(r#"<number:year number:style="long"/><number:text>-</number:text><number:month number:style="long"/><number:text>-</number:text><number:day number:style="long"/>"#),
            Time => out.push_str(r#"<number:hours number:style="long"/><number:text>:</number:text><number:minutes number:style="long"/><number:text>:</number:text><number:seconds number:style="long"/>"#),
            Percentage | Currency => {
                match self.currency.as_deref() {
                    Some("USD") => out.push_str(r#"<number:currency-symbol number:language="en" number:country="US">$</number:currency-symbol>"#),
                    Some(code) => out.push_str(&format!("<number:currency-symbol>{code}</number:currency-symbol><number:text>&#32;</number:text>")),
                    None => {},
                }
                out.push_str(r#"<number:number number:decimal-places="2" number:min-decimal-places="2" number:min-integer-digits="1"/>"#);
                if self.format == Percentage {
                    out.push_str("<number:text>%</number:text>");
                }
            },
        }
        out.push_str(&format!("</number:{tag}-style>"));
        styles.definitions.push(out);
        styles.keys.insert(key, name.clone());
        name
    }

    pub(super) fn bind_formula(&self, tag: &mut String) {
        if self.formula.is_some() && xml::attribute_span(tag, "xmlns:ooow").is_none() {
            let at = tag.len() - if tag.ends_with("/>") { 2 } else { 1 };
            tag.insert_str(
                at,
                &format!(r#" xmlns:ooow="{}""#, litchi_odf_common::namespace::OOOWNS),
            );
        }
    }
}
