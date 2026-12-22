//! Direct RTF paragraph properties in the word-processing property vocabulary.

use super::{Rtf, node, write::table};
use crate::node::Value;
use crate::value::{Base, Color, ColorContext, Scalar};
use crate::{Code, Error, Result};
use litchi_rtf::color::{Color as Rgb, Value as Paint};
use litchi_rtf::edit::{ParagraphAppearance, RunTables};
use litchi_rtf::text::{ParagraphFormat, Shading};
use std::borrow::Cow;

fn invalid() -> Error {
    Error::new(Code::InvalidValue, "invalid RTF paragraph formatting")
}

pub(super) fn paint(color: Color) -> Result<Paint> {
    match color.base() {
        Base::Auto if color == Color::AUTO => Ok(Paint::Automatic),
        Base::Rgb(c) if color == Color::rgb(c.red(), c.green(), c.blue()) => {
            Ok(Paint::Rgb(Rgb::new(c.red(), c.green(), c.blue())))
        },
        _ => Err(invalid()),
    }
}

fn index(tables: &mut RunTables, s: &str) -> Result<Option<u16>> {
    if s.is_empty() {
        return Ok(None);
    }
    let color = Color::parse(s, ColorContext::Word).map_err(|_| invalid())?;
    Ok(Some(tables.color_index(paint(color)?)?))
}

fn channel(file: &Rtf, slot: Option<u16>) -> Option<String> {
    let Some(slot) = slot else {
        return Some(String::new());
    };
    match file.0.package.colors().at(usize::from(slot))? {
        Paint::Automatic => Some("auto".to_owned()),
        Paint::Rgb(c) => Some(format!("{:02X}{:02X}{:02X}", c.red(), c.green(), c.blue())),
        _ => None,
    }
}

// RTF uses hundredths of a percent. Word's three fractional pattern
// names denote eighths, rounded down in the token.
static PATTERNS: &[(&str, u16)] = &[
    ("clear", 0),
    ("solid", 10000),
    ("pct5", 500),
    ("pct10", 1000),
    ("pct12", 1250),
    ("pct15", 1500),
    ("pct20", 2000),
    ("pct25", 2500),
    ("pct30", 3000),
    ("pct35", 3500),
    ("pct40", 4000),
    ("pct45", 4500),
    ("pct50", 5000),
    ("pct55", 5500),
    ("pct60", 6000),
    ("pct62", 6250),
    ("pct65", 6500),
    ("pct70", 7000),
    ("pct75", 7500),
    ("pct80", 8000),
    ("pct85", 8500),
    ("pct87", 8750),
    ("pct90", 9000),
    ("pct95", 9500),
];

fn shading(tables: &mut RunTables, text: &str) -> Result<Shading> {
    let mut fields = text.split(';');
    let first = fields.next().unwrap_or_default();
    let (pattern, fill) = fields.next().map_or(("clear", first), |s| (first, s));
    let amount = PATTERNS
        .iter()
        .find(|(p, _)| *p == pattern)
        .ok_or_else(invalid)?
        .1;
    let background_color = index(tables, fill)?;
    let foreground_color = index(tables, fields.next().unwrap_or_default())?;
    if fields.next().is_some() {
        return Err(invalid());
    }
    Ok(Shading {
        amount: Some(amount),
        pattern: None,
        background_color,
        foreground_color,
    })
}

pub(super) fn get(file: &Rtf, p: ParagraphFormat<'_>, i: usize) -> Option<Value<'static>> {
    let shade = p.shading();
    match i {
        19 if shade.is_present() && shade.pattern.is_none() => {
            let pattern = PATTERNS
                .iter()
                .find(|(_, v)| *v == shade.amount.unwrap_or(0))?
                .0;
            let fill = channel(file, shade.background_color)?;
            let mut text = format!("{pattern};{fill}");
            if shade.foreground_color.is_some() {
                text.push(';');
                text.push_str(&channel(file, shade.foreground_color)?);
            }
            Some(Value::Text(Cow::Owned(text)))
        },
        20 => node::paint(
            file.0
                .package
                .colors()
                .at(usize::from(shade.background_color?))?,
        ),
        21..=26 => {
            let b = p.borders();
            let side = [&b.top, &b.left, &b.bottom, &b.right, &b.between, &b.bar][i - 21];
            if !side.is_visible() || side.width > 75 || side.space % 20 != 0 || side.space > 31680 {
                return None;
            }
            let size = (side.width * 2 + 2) / 5;
            if (size * 5 + 1) / 2 != side.width {
                return None;
            }
            let name = table::LINES
                .iter()
                .find(|(_, style)| *style == side.style)?
                .0;
            let color = if side.color_ref == 0 {
                String::new()
            } else {
                channel(file, Some(side.color_ref))?
            };
            Some(Value::Text(Cow::Owned(format!(
                "{name};{size};{color};{}",
                side.space / 20
            ))))
        },
        _ => None,
    }
}

pub(super) fn assign(
    file: &Rtf,
    tables: &mut RunTables,
    patch: &mut ParagraphAppearance,
    i: usize,
    value: Option<Scalar<'_>>,
) -> Result<()> {
    match (i, value) {
        (19, Some(Scalar::Text(s))) => patch.shading = Some(shading(tables, s)?),
        (19, None) => patch.shading = Some(Shading::default()),
        (20, Some(Scalar::Color(c))) => patch.fill = Some(Some(tables.color_index(paint(c)?)?)),
        (20, None) => patch.fill = Some(None),
        (21..=26, None) => patch.borders[i - 21] = Some(Default::default()),
        (21..=26, Some(Scalar::Text(s))) => {
            let b = table::border(file, s, Some(tables))?;
            patch.borders[i - 21] = Some(if b.style == litchi_rtf::BorderStyle::None {
                if s.contains(';') {
                    return Err(invalid());
                }
                Default::default()
            } else if !b.is_visible() {
                return Err(invalid());
            } else {
                b
            });
        },
        _ => return Err(invalid()),
    }
    Ok(())
}
