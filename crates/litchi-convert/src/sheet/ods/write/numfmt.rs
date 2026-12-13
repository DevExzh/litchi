//! Number and date styles for Excel display format codes.

use std::fmt::Write as _;
use std::iter::Peekable;
use std::str::Chars;

use crate::shared::odf::xml::push_text;

#[derive(Clone, Copy, Default, PartialEq, Eq)]
pub(super) enum Kind {
    #[default]
    Number,
    Currency(&'static str),
    Percentage,
    Date,
    Time,
    Text,
}

impl Kind {
    const fn tag(self) -> &'static str {
        match self {
            Self::Number => "number-style",
            Self::Currency(_) => "currency-style",
            Self::Percentage => "percentage-style",
            Self::Date => "date-style",
            Self::Time => "time-style",
            Self::Text => "text-style",
        }
    }
}

struct Section {
    kind: Kind,
    parts: String,
    color: Option<&'static str>,
    elapsed: bool,
    approximate: bool,
    extended: bool,
    number_seen: bool,
    scientific: bool,
    split_percent: bool,
    incompatible: bool,
}

impl Section {
    fn select(&mut self, kind: Kind) {
        self.incompatible |= match (self.kind, kind) {
            (Kind::Number, Kind::Currency(_) | Kind::Percentage) => false,
            (Kind::Number, _) => self.number_seen,
            (Kind::Currency(_), Kind::Currency(_)) => true,
            (Kind::Time | Kind::Date, Kind::Time | Kind::Date) => false,
            (a, b) => a != b,
        };
        if !(self.kind == Kind::Date && kind == Kind::Time) {
            self.kind = kind;
        }
    }

    fn number_field(&mut self) {
        self.split_percent |= self.number_seen && self.kind == Kind::Percentage;
        self.incompatible |= self.number_seen
            || !matches!(
                self.kind,
                Kind::Number | Kind::Percentage | Kind::Currency(_)
            );
        self.number_seen = true;
    }

    fn finish(mut self) -> Self {
        if self.extended && (self.incompatible || (self.scientific && self.kind != Kind::Number)) {
            self.kind = Kind::Number;
            self.parts = r#"<number:number number:min-integer-digits="1"/>"#.into();
            self.approximate = true;
        }
        self
    }

    fn literal(&mut self, value: &str) {
        self.emit_literal(value, true);
    }

    fn emit_literal(&mut self, value: &str, detect_currency: bool) {
        let iso = match value {
            "$" | "USD" | "US$" => Some("USD"),
            "€" | "EUR" => Some("EUR"),
            "£" | "GBP" => Some("GBP"),
            "¥" | "JPY" => Some("JPY"),
            "CHF" => Some("CHF"),
            "₹" | "INR" => Some("INR"),
            _ => None,
        };
        let tag = if let Some(iso) = iso.filter(|_| detect_currency) {
            self.select(Kind::Currency(iso));
            "currency-symbol"
        } else {
            "text"
        };
        if self.extended && tag == "text" && self.parts.ends_with("</number:text>") {
            self.parts
                .truncate(self.parts.len() - "</number:text>".len());
        } else {
            let _ = write!(self.parts, "<number:{tag}>");
        }
        push_text(&mut self.parts, value);
        let _ = write!(self.parts, "</number:{tag}>");
    }

    /// Consume additional required digit groups, leaving any trailing
    /// literal for the regular suffix parser. Embedded positions count
    /// from the decimal point, independently of the value's magnitude.
    fn grouped_digits(&mut self, pattern: &str, chars: &mut Peekable<Chars<'_>>) -> bool {
        let (integer, fractional) = pattern.split_once('.').unwrap_or((pattern, ""));
        if !integer.bytes().all(|c| c == b'0') || !fractional.bytes().all(|c| c == b'0') {
            return false;
        }
        let mut padding = integer.len();
        let mut decimals = fractional.len();
        let mut separators = Vec::new();
        loop {
            let mut next = chars.clone();
            let mut separator = String::new();
            loop {
                match next.peek() {
                    Some('"') => {
                        next.next();
                        for ch in next.by_ref() {
                            if ch == '"' {
                                break;
                            }
                            separator.push(ch);
                        }
                    },
                    Some('\\') => {
                        next.next();
                        if let Some(escaped) = next.next() {
                            separator.push(escaped);
                        }
                    },
                    Some(' ' | '-' | '+' | '(' | ')' | ':') => {
                        if let Some(literal) = next.next() {
                            separator.push(literal);
                        }
                    },
                    _ => break,
                }
            }
            if separator.is_empty() || next.peek() != Some(&'0') {
                break;
            }
            let mut digits = 0;
            while next.next_if_eq(&'0').is_some() {
                digits += 1
            }
            if matches!(next.peek(), Some('#' | '?' | '.' | ',' | 'E' | 'e')) {
                break;
            }
            *chars = next;
            if decimals == 0 {
                separators.push((padding, separator));
                padding += digits;
            } else {
                separators.push((decimals, separator));
                decimals += digits;
            }
        }
        if separators.is_empty() {
            return false;
        }
        self.number_field();
        let _ = write!(
            self.parts,
            r#"<number:number number:min-integer-digits="{padding}" number:decimal-places="{decimals}" number:min-decimal-places="{decimals}">"#
        );
        for (preceding, text) in separators.into_iter().rev() {
            let position = if decimals == 0 {
                (padding - preceding) as i64
            } else {
                -(preceding as i64) - 1
            };
            let _ = write!(
                self.parts,
                r#"<number:embedded-text number:position="{position}">"#
            );
            push_text(&mut self.parts, &text);
            self.parts.push_str("</number:embedded-text>");
        }
        self.parts.push_str("</number:number>");
        true
    }

    fn decimal(&mut self, pattern: &str) {
        self.number_field();
        let (mantissa, exponent) = pattern.split_once(['e', 'E']).unwrap_or((pattern, ""));
        self.scientific |= !exponent.is_empty();
        let unscaled = mantissa.trim_end_matches(',');
        let scale_commas = mantissa.len() - unscaled.len();
        let (integer, decimal) = unscaled.split_once('.').unwrap_or((unscaled, ""));
        let min_integer = integer.matches('0').count();
        let decimals = decimal
            .chars()
            .filter(|c| matches!(c, '0' | '#' | '?'))
            .count();
        self.approximate |= decimals != decimal.len();
        let minimum = decimal.matches('0').count();
        let tag = if exponent.is_empty() {
            "number"
        } else {
            "scientific-number"
        };
        let _ = write!(
            self.parts,
            r#"<number:{tag} number:min-integer-digits="{min_integer}" number:decimal-places="{decimals}" number:min-decimal-places="{minimum}""#
        );
        if integer.contains(',') {
            self.parts.push_str(r#" number:grouping="true""#);
            self.approximate |= integer.ends_with(',');
        }
        if scale_commas > 0 {
            // ODF display-factor divides the value for display. Factors
            // beyond 10^308 cannot be represented as finite XML doubles.
            if exponent.is_empty() && scale_commas <= 102 {
                let _ = write!(
                    self.parts,
                    r#" number:display-factor="1{}""#,
                    "000".repeat(scale_commas)
                );
            } else {
                self.approximate = true;
            }
        }
        if !exponent.is_empty() {
            if integer.contains('#') {
                let interval = integer
                    .chars()
                    .filter(|c| matches!(c, '0' | '#' | '?'))
                    .count();
                if interval > 1 {
                    let _ = write!(self.parts, r#" number:exponent-interval="{interval}""#);
                }
            } else if min_integer > 1 {
                // Required zeros specify padding. Calc and Excel versions can
                // place the exponent differently for a padded mantissa.
                self.approximate = true;
            }
            let _ = write!(
                self.parts,
                r#" number:min-exponent-digits="{}" number:forced-exponent-sign="{}""#,
                exponent.matches('0').count(),
                exponent.starts_with('+')
            );
        }
        self.parts.push_str("/>");
    }

    fn date_part(&mut self, c: char, count: usize, minutes: bool, fraction: usize) {
        let (tag, date) = match c {
            'y' => ("year", true),
            'd' if count > 2 => ("day-of-week", true),
            'd' => ("day", true),
            'm' if minutes => ("minutes", false),
            'm' => ("month", true),
            'h' => ("hours", false),
            _ => ("seconds", false),
        };
        self.select(if date { Kind::Date } else { Kind::Time });
        let long = match tag {
            "year" => count >= 3,
            "day-of-week" => count >= 4,
            "month" => count == 2 || count >= 4,
            _ => count >= 2,
        };
        let _ = write!(
            self.parts,
            r#"<number:{tag} number:style="{}""#,
            if long { "long" } else { "short" }
        );
        if tag == "month" && count >= 3 {
            self.parts.push_str(r#" number:textual="true""#);
            self.approximate |= count > 4;
        }
        if fraction > 0 {
            let _ = write!(self.parts, r#" number:decimal-places="{fraction}""#);
        }
        self.parts.push_str("/>");
    }

    fn xml(&self, name: &str, maps: &str, out: &mut String) {
        let tag = self.kind.tag();
        let _ = write!(out, r#"<number:{tag} style:name="{name}""#);
        if self.elapsed && self.kind == Kind::Time {
            out.push_str(r#" number:truncate-on-overflow="false""#);
        }
        out.push('>');
        if let Some(color) = self.color {
            let _ = write!(out, r#"<style:text-properties fo:color="{color}"/>"#);
        }
        out.push_str(&self.parts);
        out.push_str(maps);
        let _ = write!(out, "</number:{tag}>");
    }
}

fn section(extended: bool) -> Section {
    Section {
        extended,
        kind: Kind::Number,
        parts: String::new(),
        elapsed: false,
        approximate: false,
        incompatible: false,
        number_seen: false,
        scientific: false,
        split_percent: false,
        color: None,
    }
}

/// Returns the cell's value kind and whether a display detail needed approximation.
#[cfg(test)]
pub(super) fn data_style(code: &str, name: &str, out: &mut String) -> (Kind, bool) {
    let style = export_style(code, name, out, true);
    (style.kind, style.approximate)
}

pub(super) struct DisplayStyle {
    pub kind: Kind,
    pub approximate: bool,
    pub split_percent: bool,
}

pub(super) fn export_style(
    code: &str,
    name: &str,
    out: &mut String,
    extended: bool,
) -> DisplayStyle {
    if let Some((whole, max)) = match code {
        "# ?/?" => Some((0, 9)),
        "# ??/??" => Some((0, 99)),
        "0 ?/?" | "0 #/#" | "0 0/0" if extended => Some((1, 9)),
        _ => None,
    } {
        let _ = write!(
            out,
            r#"<number:number-style style:name="{name}"><number:fraction number:min-integer-digits="{whole}" number:min-numerator-digits="1" number:min-denominator-digits="1" number:max-denominator-value="{max}"/></number:number-style>"#
        );
        return DisplayStyle {
            kind: Kind::Number,
            approximate: false,
            split_percent: false,
        };
    }
    let mut sections = Vec::new();
    let mut current = section(extended);
    let mut chars = code.chars().peekable();
    let mut last_time = None;
    while let Some(c) = chars.next() {
        if c == ';' {
            sections.push(current.finish());
            current = section(extended);
            last_time = None;
            continue;
        }
        if c == '"' {
            let literal = chars.by_ref().take_while(|&v| v != '"').collect::<String>();
            // Quoted currency names and symbols are literal display text.
            // More than one currency-symbol child would be invalid ODF.
            current.emit_literal(&literal, !extended);
        } else if c == '\\' {
            if let Some(quoted) = chars.next() {
                current.emit_literal(&quoted.to_string(), !extended);
            }
        } else if c == '_' || c == '*' {
            chars.next();
            current.approximate = true;
        } else if c == '[' {
            let arg = chars.by_ref().take_while(|&v| v != ']').collect::<String>();
            match arg.to_ascii_lowercase().as_str() {
                "h" | "hh" | "m" | "mm" | "s" | "ss" => {
                    let unit = arg.as_bytes()[0].to_ascii_lowercase() as char;
                    current.date_part(unit, arg.len(), true, 0);
                    current.elapsed = true;
                    last_time = Some(unit);
                },
                "red" => current.color = Some("#ff0000"),
                "blue" => current.color = Some("#0000ff"),
                "green" => current.color = Some("#008000"),
                "black" => current.color = Some("#000000"),
                _ if arg.starts_with('$') => {
                    let (symbol, _) = arg[1..].split_once('-').unwrap_or((&arg[1..], ""));
                    if !symbol.is_empty() {
                        current.literal(symbol);
                    }
                    current.approximate |= arg.contains('-');
                },
                _ => current.approximate = true,
            }
        } else if c.eq_ignore_ascii_case(&'g')
            && chars
                .clone()
                .take(6)
                .map(|c| c.to_ascii_lowercase())
                .eq("eneral".chars())
        {
            chars.by_ref().nth(5);
            current.number_field();
            // Omitted decimal attributes select automatic precision.
            current
                .parts
                .push_str(r#"<number:number number:min-integer-digits="1"/>"#);
        } else if c.eq_ignore_ascii_case(&'a')
            && chars
                .clone()
                .take(4)
                .collect::<String>()
                .eq_ignore_ascii_case("m/pm")
        {
            chars.by_ref().nth(3);
            if extended {
                current.select(Kind::Time);
            }
            current.parts.push_str("<number:am-pm/>");
        } else if "ymdhs".contains(c.to_ascii_lowercase()) {
            let unit = c.to_ascii_lowercase();
            let mut count = 1;
            while chars.next_if(|v| v.eq_ignore_ascii_case(&unit)).is_some() {
                count += 1;
            }
            let next_is_seconds = chars
                .clone()
                .find(|v| *v != ':' && *v != ' ')
                .is_some_and(|v| v.eq_ignore_ascii_case(&'s'));
            let minutes = unit == 'm' && (last_time == Some('h') || next_is_seconds);
            let mut fraction = 0;
            if unit == 's' && chars.next_if_eq(&'.').is_some() {
                while chars.next_if_eq(&'0').is_some() {
                    fraction += 1;
                }
            }
            current.date_part(unit, count, minutes, fraction);
            last_time = Some(unit);
        } else if matches!(c, '#' | '0' | '?') {
            let mut pattern = c.to_string();
            while let Some(n) = chars.next_if(|v| "#0?,.".contains(*v)) {
                pattern.push(n);
            }
            if let Some(e) = chars.next_if(|v| v.eq_ignore_ascii_case(&'e')) {
                pattern.push(e);
                if let Some(sign) = chars.next_if(|v| matches!(v, '+' | '-')) {
                    pattern.push(sign);
                }
                while let Some(n) = chars.next_if_eq(&'0') {
                    pattern.push(n);
                }
            }
            current.approximate |= pattern.contains('?');
            if !extended || !current.grouped_digits(&pattern, &mut chars) {
                current.decimal(&pattern);
            }
        } else if c == '@' {
            current.select(Kind::Text);
            current.parts.push_str("<number:text-content/>");
        } else {
            if c == '%' {
                current.select(Kind::Percentage);
            }
            current.approximate |= c.is_ascii_alphabetic();
            current.literal(&c.to_string());
        }
    }
    sections.push(current.finish());
    let default = &sections[0];
    let mut maps = String::new();
    for (index, other) in sections.iter().enumerate().skip(1).take(2) {
        let condition = if index == 1 {
            "value()&lt;0"
        } else {
            "value()=0"
        };
        let other_name = format!("{name}s{index}");
        other.xml(&other_name, "", out);
        let _ = write!(
            maps,
            r#"<style:map style:condition="{condition}" style:apply-style-name="{other_name}"/>"#
        );
    }
    default.xml(name, &maps, out);
    let approximate = sections.iter().any(|s| s.approximate)
        || sections
            .get(3)
            .is_some_and(|s| s.parts != "<number:text-content/>");
    DisplayStyle {
        kind: default.kind,
        approximate,
        split_percent: extended && sections.iter().any(|s| s.split_percent),
    }
}
