//! Keep a Writer cell's existing data style when changing its result.
//! Look up the referenced style once per source XML part, never per cell.
use super::{Body, CellValue, Format, Node, Ns, decimal, number, percent};
use litchi_odf_common::style::data::{self, Part, ShortLong, Style, Token};
use std::collections::HashMap;

#[derive(Debug, Default)]
pub(in crate::body) struct Formats(HashMap<String, Style>);

impl Formats {
    fn load(body: Body<'_>) -> Self {
        let mut styles = Self::default();
        for (source, part) in [(body.styles, Part::Styles), (body.content(), Part::Content)] {
            if !source.is_empty()
                && let Ok(parsed) = data::parse_data_styles_xml(source, part, Default::default())
            {
                for style in parsed.styles {
                    styles.0.insert(style.name.clone(), style);
                }
            }
        }
        styles
    }
}

impl CellValue {
    pub(super) fn retain_style(&mut self, cell: Node<'_>) -> super::Result<()> {
        if cell.raw_attribute(Ns::Office, "value-type").as_deref() != Some(self.format.name())
            || cell.raw_attribute(Ns::Office, "currency").as_deref() != self.currency.as_deref()
        {
            return Ok(());
        }
        let body = cell.body();
        let Some(mut style) = cell
            .table_base()
            .and_then(|n| body.style_in_family(&n, "table-cell"))
        else {
            return Ok(());
        };
        for _ in 0..=body.tree().common_names.len().min(64) {
            if let Some(name) = style.attribute(Ns::Style, "data-style-name") {
                let formats = body
                    .tree()
                    .data_formats
                    .get_or_init(|| Box::new(Formats::load(body)));
                let Some(display) = formats.0.get(name.as_ref()).and_then(|s| self.render(s))
                else {
                    return Err(super::unsupported(
                        "the Writer number format cannot be reproduced; simplify it in Writer before changing the value",
                    ));
                };
                self.display = display;
                self.keep_style = true;
                return Ok(());
            }
            let Some(parent) = style.parent_style() else {
                break;
            };
            style = parent;
        }
        Ok(())
    }

    fn render(&self, style: &Style) -> Option<String> {
        if !style.maps.is_empty() {
            return None;
        }
        let mut out = String::new();
        let mut sign = false;
        let field = |i: usize, width: Option<ShortLong>| -> Option<&str> {
            let slice = match self.format {
                Format::Date => self.raw.split('-').nth(i)?,
                Format::Time => self.display.split(':').nth(i)?,
                _ => return None,
            };
            Some(if width == Some(ShortLong::Long) {
                slice
            } else if slice.len() == 4 {
                &slice[2..]
            } else {
                slice.strip_prefix('0').unwrap_or(slice)
            })
        };
        for part in &style.parts {
            match part {
                Token::Text(text) => out.push_str(text),
                Token::CurrencySymbol(currency) => out.push_str(&currency.text),
                Token::Year(c) => out.push_str(field(0, c.style)?),
                Token::Month(c) if c.textual != Some(true) => out.push_str(field(1, c.style)?),
                Token::Day(c) => out.push_str(field(2, c.style)?),
                Token::Hours(c) => out.push_str(field(0, c.style)?),
                Token::Minutes(c) => out.push_str(field(1, c.style)?),
                Token::Seconds(c) if c.decimal_places.unwrap_or_default() == 0 => {
                    out.push_str(field(2, c.style)?)
                },
                Token::Number(n)
                    if n.display_factor.is_none()
                        && n.embedded_text.is_empty()
                        && n.decimal_replacement.is_none() =>
                {
                    let dp = n.decimal_places.unwrap_or(2);
                    let places = usize::try_from(dp).ok().filter(|&n| n <= 20)?;
                    let min = usize::try_from(
                        n.min_decimal_places
                            .unwrap_or(if n.decimal_places.is_none() { 0 } else { dp }),
                    )
                    .ok()?;
                    let digits = usize::try_from(n.min_integer_digits.unwrap_or(1))
                        .ok()
                        .filter(|&n| n <= 64)?;
                    let mut v = number(&self.raw)?;
                    if self.format == Format::Percentage {
                        v = percent(v, 2)?;
                    }
                    let (negative, s) = decimal::fixed(v, places);
                    sign = negative;
                    let (whole, fraction) = s.split_once('.').unwrap_or((&s, ""));
                    let (radix, group) = match style.locale.language.as_deref() {
                        Some("de" | "es" | "it" | "nl") => (',', '.'),
                        Some("fr") => (',', '\u{202f}'),
                        Some("en") | None => ('.', ','),
                        _ => return None,
                    };
                    let whole = format!("{whole:0>digits$}");
                    for (i, digit) in whole.chars().enumerate() {
                        if n.grouping == Some(true) && i != 0 && (whole.len() - i).is_multiple_of(3)
                        {
                            out.push(group);
                        }
                        out.push(digit);
                    }
                    let count = fraction.trim_end_matches('0').len().max(min);
                    if count > 0 {
                        out.push(radix);
                        out.push_str(fraction.get(..count)?);
                    }
                },
                _ => return None,
            }
        }
        if sign {
            out.insert(0, '-');
        }
        (!out.is_empty()).then_some(out)
    }
}
