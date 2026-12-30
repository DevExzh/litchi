//! Direct RTF paragraph properties in the word-processing property vocabulary.

mod tabs;
use super::{Rtf, node, write::table};
use crate::node::Value;
use crate::value::{Base, Color, ColorContext, Scalar};
use crate::{Code, Error, Result};
use litchi_rtf::color::{Color as Rgb, Value as Paint};
use litchi_rtf::edit::{LineRule, ParagraphAppearance, RunTables};
use litchi_rtf::text::Direction;
use litchi_rtf::text::{ParagraphFormat, Shading};
use std::borrow::Cow;

use crate::registry::PropAlias;

pub(crate) static ALIASES: &[PropAlias] = &[
    PropAlias {
        alias: "styleId",
        name: "style",
    },
    PropAlias {
        alias: "styleName",
        name: "style",
    },
    PropAlias {
        alias: "shading",
        name: "fill",
    },
    PropAlias {
        alias: "pBdr.top",
        name: "border.top",
    },
    PropAlias {
        alias: "pBdr.left",
        name: "border.left",
    },
    PropAlias {
        alias: "pBdr.bottom",
        name: "border.bottom",
    },
    PropAlias {
        alias: "pBdr.right",
        name: "border.right",
    },
    PropAlias {
        alias: "pBdr.between",
        name: "border.between",
    },
    PropAlias {
        alias: "pBdr.bar",
        name: "border.bar",
    },
];

// Alias, property and line-style lookups share the same comparison. Keep
// it out of the loops so short static tables do not expand per spelling.
#[inline(never)]
pub(super) fn named(a: &str, b: &str) -> bool {
    a.len() == b.len() && a.eq_ignore_ascii_case(b)
}

pub(super) fn canonical(key: &str) -> &str {
    if !matches!(key.as_bytes().first(), Some(b'p' | b'P' | b's' | b'S')) {
        return key;
    }
    ALIASES
        .iter()
        .find(|a| named(key, a.alias))
        .map_or(key, |a| a.name)
}

// A duplicate or numeric name needs its id to be selected unambiguously.
// An absent definition retains the reader's omitted style.
pub(super) fn style(file: &Rtf, id: u16) -> Option<Cow<'_, str>> {
    let styles = file.0.package.styles();
    let index = file.0.style_names.get_or_init(|| {
        let mut names = std::collections::HashMap::new();
        let mut slots = Vec::new();
        for (pos, s) in styles
            .iter()
            .enumerate()
            .filter(|(_, s)| s.is_paragraph_style())
        {
            let id = usize::from(s.id);
            if id >= slots.len() {
                slots.resize(id + 1, usize::MAX);
            }
            let mut ordinal = pos;
            if s.name.is_empty() || s.name.parse::<u16>().is_ok() {
                ordinal = styles.len();
            }
            if let Some(previous) = names.insert(s.name.to_ascii_lowercase(), id) {
                if let Some(first) = slots.get_mut(previous) {
                    *first = styles.len();
                }
                ordinal = styles.len();
            }
            if let Some(slot) = slots.get_mut(id) {
                *slot = ordinal;
            }
        }
        slots
    });
    let pos = *index.get(usize::from(id))?;
    if pos == styles.len() {
        Some(Cow::Owned(id.to_string()))
    } else {
        Some(Cow::Borrowed(styles.get(pos)?.name.as_ref()))
    }
}

// The remaining entries describe the initial run on add. Do not walk
// those or ask for absent appearance properties during read projection.
pub(super) fn readable(p: ParagraphFormat<'_>) -> &'static [crate::node::spec::PropSpec] {
    let n = if p.list_override().is_some() {
        34
    } else if p.spacing().line != 0
        || p.direction().is_some()
        || !p.tab_stops().is_empty()
        || p.shading().is_present()
        || p.borders().has_any_border()
    {
        31
    } else {
        19
    };
    super::spec::PARAGRAPH_PROPS.get(..n).unwrap_or_default()
}

impl node::Node<'_> {
    pub(crate) fn dump_loses_paragraph_properties(&self, names: &[String]) -> bool {
        let Some(para) = self.body_paragraph() else {
            return false;
        };
        let p = para.format();
        let shade = p.shading();
        let spacing = p.spacing();
        if p.style().is_some_and(|id| {
            style(self.file(), id).is_none_or(|name| !names.iter().any(|n| n == &name))
        }) || shade.pattern.is_some()
            || shade
                .amount
                .is_some_and(|n| !PATTERNS.iter().any(|&(_, v)| v == n))
            || p.tab_stops()
                .iter()
                .any(|t| !(0..=31680).contains(&t.position))
            || spacing.line.unsigned_abs() > 31680
            || spacing.line_multiple && spacing.line <= 0
        {
            return true;
        }
        let b = p.borders();
        [&b.top, &b.left, &b.bottom, &b.right, &b.between, &b.bar]
            .iter()
            .any(|side| {
                side.shadow || side.frame || (side.is_visible() && border_name(side).is_none())
            })
    }
}

pub(super) fn border_text(file: &Rtf, side: &litchi_rtf::Border) -> Option<String> {
    let (name, size) = border_name(side)?;
    let color = if side.color_ref == 0 {
        String::new()
    } else {
        channel(file, Some(side.color_ref))?
    };
    Some(format!("{name};{size};{color};{}", side.space / 20))
}

fn border_name(side: &litchi_rtf::Border) -> Option<(&'static str, i32)> {
    if !side.is_visible() || side.width > 75 || side.space % 20 != 0 || side.space > 31680 {
        return None;
    }
    let size = (side.width * 2 + 2) / 5;
    if (size * 5 + 1) / 2 != side.width {
        return None;
    }
    Some((
        table::LINES
            .iter()
            .find(|(_, style)| *style == side.style)?
            .0,
        size,
    ))
}

fn invalid() -> Error {
    Error::new(Code::InvalidValue, "invalid RTF paragraph formatting")
}

pub(super) fn paint(color: Color) -> Result<Paint> {
    match color.base() {
        Base::Auto if color == Color::AUTO => Ok(Paint::Automatic),
        Base::Rgb(c) if color == Color::rgb(c.red(), c.green(), c.blue()) => {
            Ok(Paint::Rgb(Rgb::new(c.red(), c.green(), c.blue())))
        },
        _ => Err(Error::new(
            Code::UnsupportedProperty,
            "RTF requires automatic or opaque RGB color",
        )),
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
    ("pct37", 3750),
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
    let background_color = index(tables, fill)?;
    let foreground_color = index(tables, fields.next().unwrap_or_default())?;
    if fields.next().is_some() {
        return Err(invalid());
    }
    let Some(&(_, amount)) = PATTERNS.iter().find(|(p, _)| *p == pattern) else {
        const STRIPES: &str = "horzStripe vertStripe reverseDiagStripe diagStripe horzCross diagCross thinHorzStripe thinVertStripe thinReverseDiagStripe thinDiagStripe thinHorzCross thinDiagCross";
        return Err(
            if STRIPES
                .split_ascii_whitespace()
                .any(|word| named(word, pattern))
            {
                Error::new(Code::UnsupportedProperty, "unsupported RTF shading pattern")
            } else {
                invalid()
            },
        );
    };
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
            let side = *[&b.top, &b.left, &b.bottom, &b.right, &b.between, &b.bar].get(i - 21)?;
            Some(Value::Text(Cow::Owned(border_text(file, side)?)))
        },
        27 => tabs::get(p.tab_stops()),
        28 => Some(Value::Token(match p.direction()? {
            Direction::RightToLeft => "rtl",
            Direction::LeftToRight => "ltr",
        })),
        29 | 30 => {
            let spacing = p.spacing();
            let n = spacing.line.unsigned_abs();
            if !(1..=31680).contains(&n) || spacing.line_multiple && spacing.line < 0 {
                return None;
            }
            if i == 30 {
                return Some(Value::Token(if spacing.line_multiple {
                    "auto"
                } else if spacing.line < 0 {
                    "exact"
                } else {
                    "atLeast"
                }));
            }
            let text = if spacing.line_multiple {
                let value = format!("{:.4}", f64::from(n) / 240.0);
                format!("{}x", value.trim_end_matches('0').trim_end_matches('.'))
            } else {
                format!("{}pt", f64::from(n) / 20.0)
            };
            Some(Value::Text(Cow::Owned(text)))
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
        (21..=26, None) => {
            *patch.borders.get_mut(i - 21).ok_or_else(invalid)? = Some(Default::default())
        },
        (21..=26, Some(Scalar::Text(s))) => {
            let b = table::border(file, s, Some(tables))?;
            *patch.borders.get_mut(i - 21).ok_or_else(invalid)? =
                Some(if b.style == litchi_rtf::BorderStyle::None {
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
        (27, value) => patch.tabs = Some(tabs::parse(value)?),
        (28, Some(Scalar::Token(d))) => {
            patch.direction = Some(Some(if d == "rtl" {
                Direction::RightToLeft
            } else {
                Direction::LeftToRight
            }))
        },
        (28, None) => patch.direction = Some(None),
        (29 | 30, None) => patch.line = Some((0, false)),
        (29, Some(Scalar::Text(s))) => {
            use crate::value::{Length, LengthContext};
            let s = s.trim();
            patch.line = Some(
                if let Ok(length) = Length::parse_in(s, LengthContext::WordSpacing)
                    && s.ends_with(|c: char| c.is_ascii_alphabetic())
                {
                    (
                        length
                            .checked_twips()
                            .filter(|n| (1..=31680).contains(n))
                            .ok_or_else(invalid)?,
                        false,
                    )
                } else {
                    let n = s
                        .strip_suffix(['x', 'X', '%'])
                        .unwrap_or(s)
                        .parse::<f64>()
                        .map_err(|_| invalid())?;
                    let value = (n * if s.ends_with('%') { 2.4 } else { 240.0 }).round();
                    if !(1.0..=31680.0).contains(&value) {
                        return Err(invalid());
                    }
                    (value as i32, true)
                },
            );
        },
        (30, Some(Scalar::Token(rule))) => {
            patch.rule = Some(match rule {
                "exact" => LineRule::Exact,
                "atLeast" => LineRule::AtLeast,
                _ => LineRule::Multiple,
            })
        },
        _ => return Err(invalid()),
    }
    Ok(())
}
