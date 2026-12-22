//! Table and cell properties of a presentation frame.
use litchi_odp::scene::{TableAttribute as Attr, parts::CellProperties};

use super::super::odf_odp::odf_length;
use super::registry::Setter;
use super::write::rgb;
use crate::node::{Value, spec::PropSpec};
use crate::value::{
    Color, ColorContext, Length, LengthContext, LengthSpec, Scalar, Tokens, ValueType,
};
use crate::{Code, Error, Result};
use std::borrow::Cow;

static STRIKE: Tokens = Tokens::new(
    "strike",
    &["single", "double", "none"],
    &[("false", 2), ("true", 0)],
);
static ALIGN: Tokens = Tokens::new(
    "alignment",
    &["left", "center", "right", "justify"],
    &[("ctr", 1), ("just", 3), ("l", 0), ("r", 2)],
);
const EXTENT: ValueType = ValueType::Length(LengthSpec::EXTENT);

const fn property(attr: Attr, name: &'static str, ty: ValueType) -> (Setter, PropSpec) {
    (Setter::Table(attr), PropSpec::new(name, ty))
}

pub(super) static CELL: &[(Setter, PropSpec)] = &[
    property(Attr::Fill, "fill", ValueType::Color(ColorContext::Drawing)),
    property(Attr::Wrap, "wrap", ValueType::Bool),
    property(
        Attr::VerticalAlign,
        "valign",
        ValueType::Token(&super::graphic::VALIGN),
    ),
    property(Attr::Padding, "padding", EXTENT),
    property(Attr::PaddingLeft, "padding.left", EXTENT),
    property(Attr::PaddingRight, "padding.right", EXTENT),
    property(Attr::PaddingTop, "padding.top", EXTENT),
    property(Attr::PaddingBottom, "padding.bottom", EXTENT),
    property(Attr::Border, "border.all", ValueType::Text),
    property(Attr::BorderLeft, "border.left", ValueType::Text),
    property(Attr::BorderRight, "border.right", ValueType::Text),
    property(Attr::BorderTop, "border.top", ValueType::Text),
    property(Attr::BorderBottom, "border.bottom", ValueType::Text),
    property(Attr::DownDiagonal, "border.tl2br", ValueType::Text),
    property(Attr::UpDiagonal, "border.tr2bl", ValueType::Text),
    (
        Setter::Strike,
        PropSpec::new("strike", ValueType::Token(&STRIKE)),
    ),
    (
        Setter::Align,
        PropSpec::new("align", ValueType::Token(&ALIGN)),
    ),
];

pub(super) static TABLE: &[(Setter, PropSpec)] = &[
    property(Attr::Title, "alt", ValueType::Text),
    property(Attr::ColumnWidth, "colWidths", ValueType::Text),
    property(Attr::RowHeight, "rowHeight", EXTENT),
    property(Attr::FirstRow, "firstRow", ValueType::Bool),
    property(Attr::LastRow, "lastRow", ValueType::Bool),
    property(Attr::FirstColumn, "firstCol", ValueType::Bool),
    property(Attr::LastColumn, "lastCol", ValueType::Bool),
    property(Attr::BandedRows, "bandedRows", ValueType::Bool),
    property(Attr::BandedColumns, "bandedCols", ValueType::Bool),
];

// Project only the dispatch keys into the reader. The wide descriptors
// are consumed at compile time by the registry.
const fn keys<const N: usize>(defs: &[(Setter, PropSpec)]) -> [Setter; N] {
    let mut out = [defs[0].0; N];
    let mut i = 0;
    while i < N {
        out[i] = defs[i].0;
        i += 1;
    }
    out
}
pub(super) static CELL_KEYS: [Setter; CELL.len()] = keys(CELL);
pub(super) static TABLE_KEYS: [Setter; TABLE.len()] = keys(TABLE);

pub(super) fn cell(style: &CellProperties<'_>, key: Attr) -> Option<Value<'static>> {
    let value = if let Some(sides) = key.sides() {
        let first = style.get(sides[0])?;
        if !sides[1..]
            .iter()
            .all(|k| style.get(*k).as_ref() == Some(&first))
        {
            return None;
        }
        first
    } else {
        style.get(key)?
    };
    match key {
        Attr::Fill => Color::parse(&value, ColorContext::Drawing)
            .ok()
            .map(Value::Color),
        Attr::VerticalAlign => super::graphic::VALIGN.get(&value).map(Value::Token),
        Attr::Wrap => match value.as_str() {
            "wrap" => Some(Value::Bool(true)),
            "no-wrap" => Some(Value::Bool(false)),
            _ => None,
        },
        _ if key.as_str().starts_with("padding") => Length::parse(&value).ok().map(Value::Length),
        _ => Some(Value::Text(Cow::Owned(value))),
    }
}

pub(super) fn stage(changes: &mut Vec<(Attr, String)>, key: Attr, v: Scalar<'_>) -> Result<()> {
    let invalid = || Error::new(Code::InvalidValue, "invalid ODP table property value");
    let value = match (key, v) {
        (Attr::Fill, Scalar::Color(c)) => rgb(c)?.to_hex_string(),
        (Attr::Wrap, Scalar::Bool(b)) => if b { "wrap" } else { "no-wrap" }.to_owned(),
        (Attr::VerticalAlign, Scalar::Token(s)) => {
            if s == "center" { "middle" } else { s }.to_owned()
        },
        (Attr::Title, Scalar::Text(s)) => s.to_owned(),
        (Attr::ColumnWidth, Scalar::Text(s)) => {
            let mut widths = String::new();
            for part in s.split([',', ';']) {
                let width =
                    Length::parse_in(part.trim(), LengthContext::Extent).map_err(|_| invalid())?;
                if width.emu() == 0 {
                    return Err(invalid());
                }
                if !widths.is_empty() {
                    widths.push(',');
                }
                widths.push_str(&odf_length(width));
            }
            widths
        },
        (Attr::RowHeight, Scalar::Length(l)) if l.emu() == 0 => return Err(invalid()),
        (_, Scalar::Length(l)) => odf_length(l),
        (_, Scalar::Bool(b)) => b.to_string(),
        (_, Scalar::Text(s)) if s.eq_ignore_ascii_case("none") => "none".into(),
        (_, Scalar::Text(s)) => {
            let mut words = s.split_whitespace();
            let width =
                Length::parse_in(words.next().ok_or_else(invalid)?, LengthContext::LineWidth)
                    .map_err(|_| invalid())?;
            let style = match words.next() {
                Some(style @ ("solid" | "double" | "dotted" | "dashed")) => style,
                _ => return Err(invalid()),
            };
            let color = Color::parse(words.next().ok_or_else(invalid)?, ColorContext::Drawing)
                .map_err(|_| invalid())?;
            if words.next().is_some() || width.emu() < 0 {
                return Err(invalid());
            }
            format!(
                "{} {style} {}",
                odf_length(width),
                rgb(color)?.to_hex_string().to_ascii_uppercase()
            )
        },
        _ => return Err(invalid()),
    };
    if let Some(sides) = key.sides() {
        for side in sides {
            if changes.iter().any(|(k, _)| *k == side) {
                return Err(invalid());
            }
            changes.push((side, value.clone()));
        }
    } else {
        if changes.iter().any(|(k, _)| *k == key) {
            return Err(invalid());
        }
        changes.push((key, value));
    }
    Ok(())
}
