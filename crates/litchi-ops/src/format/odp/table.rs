//! Table and cell properties of a presentation frame.
use litchi_odp::scene::{TableAttribute as Attr, parts::CellProperties};

use super::super::odf_units::odf_length;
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
    &["left", "center", "right", "justify", "start", "end"],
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
    super::text::CELL_LAYOUT[0],
    super::text::CELL_LAYOUT[1],
    super::text::CELL_LAYOUT[2],
    super::text::CELL_LAYOUT[3],
    (
        Setter::Strike,
        PropSpec::new("strike", ValueType::Token(&STRIKE)),
    ),
    (
        Setter::Align,
        PropSpec::new("align", ValueType::Token(&ALIGN)),
    ),
    (
        Setter::Span(2),
        PropSpec::new("merge.right", ValueType::Int),
    ),
    (Setter::Span(3), PropSpec::new("merge.down", ValueType::Int)),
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

pub(super) fn style<'a>(
    file: &'a super::Odp,
    cell: &litchi_odp::scene::Cell,
) -> Option<CellProperties<'a>> {
    file.scene().ok()?.cell_properties_with_common(
        file.content_xml().ok()?,
        file.automatic_styles().ok()?,
        file.common_styles().ok()?,
        cell,
    )
}

fn border(s: &str) -> Option<String> {
    let raw = s.trim();
    if raw.eq_ignore_ascii_case("none") || raw.eq_ignore_ascii_case("hidden") {
        return Some(raw.to_ascii_lowercase());
    }
    let mut words = raw.split_whitespace();
    let width = Length::parse_in(words.next()?, LengthContext::LineWidth).ok()?;
    let style = match words.next()? {
        style @ ("solid" | "double" | "dotted" | "dashed" | "groove" | "ridge" | "inset"
        | "outset" | "dash-dot" | "dash-dot-dot" | "hidden") => style,
        _ => return None,
    };
    let color = Color::parse(words.next()?, ColorContext::Drawing).ok()?;
    if words.next().is_some() {
        return None;
    }
    Some(format!(
        "{} {style} {}",
        odf_length(width),
        rgb(color).ok()?.to_hex_string().to_ascii_uppercase()
    ))
}

pub(super) fn widths(s: &str) -> Option<String> {
    let mut out = String::new();
    for part in s.split([',', ';']) {
        let width = Length::parse_in(part.trim(), LengthContext::Extent).ok()?;
        if width.emu() == 0 {
            return None;
        }
        if !out.is_empty() {
            out.push(',');
        }
        out.push_str(&odf_length(width));
    }
    Some(out)
}

// Use the same lexical representation for comparisons and for authored values.
pub(super) fn normalized(style: &CellProperties<'_>, key: Attr) -> Option<String> {
    let value = style.get(key)?;
    match key {
        Attr::Fill | Attr::Wrap => Some(value),
        Attr::VerticalAlign => super::graphic::VALIGN.get(&value).map(vertical),
        _ if key.as_str().starts_with("padding") => Length::parse_in(&value, LengthContext::Extent)
            .ok()
            .map(odf_length),
        _ => border(&value),
    }
}

pub(super) fn cell(style: &CellProperties<'_>, key: Attr) -> Option<Value<'static>> {
    let value = if let Some(sides) = key.sides() {
        let first = normalized(style, sides[0])?;
        if !sides[1..]
            .iter()
            .all(|k| normalized(style, *k).as_ref() == Some(&first))
        {
            return None;
        }
        first
    } else {
        normalized(style, key)?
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

fn vertical(s: &str) -> String {
    if s == "center" { "middle" } else { s }.to_owned()
}

pub(super) fn stage(changes: &mut Vec<(Attr, String)>, key: Attr, v: Scalar<'_>) -> Result<()> {
    let invalid = || Error::new(Code::InvalidValue, "invalid ODP table property value");
    let value = match (key, v) {
        (Attr::Fill, Scalar::Color(c)) => rgb(c)?.to_hex_string(),
        (Attr::Wrap, Scalar::Bool(b)) => if b { "wrap" } else { "no-wrap" }.to_owned(),
        (Attr::VerticalAlign, Scalar::Token(s)) => vertical(s),
        (Attr::Title, Scalar::Text(s)) => s.to_owned(),
        (Attr::ColumnWidth, Scalar::Text(s)) => widths(s).ok_or_else(invalid)?,
        (Attr::RowHeight, Scalar::Length(l)) if l.emu() == 0 => return Err(invalid()),
        (_, Scalar::Length(l)) => odf_length(l),
        (_, Scalar::Bool(b)) => b.to_string(),
        (_, Scalar::Text(s)) => border(s).ok_or_else(invalid)?,
        _ => return Err(invalid()),
    };
    let mut put = |side, value| {
        if changes.iter().any(|(k, _)| *k == side) {
            return Err(Error::new(
                Code::InvalidArgument,
                "overlapping ODP cell properties, use either the shorthand or individual sides",
            ));
        }
        changes.push((side, value));
        Ok(())
    };
    if let Some(sides) = key.sides() {
        for side in sides {
            put(side, value.clone())?;
        }
    } else {
        put(key, value)?;
    }
    Ok(())
}

pub(super) fn merge(
    node: &super::Node<'_>,
    request: &[Option<(u16, String)>; 2],
    targets: usize,
    plan: &mut super::write::Plan,
) -> Result<()> {
    let super::node::Item::Cell(_, row, col) = node.item() else {
        unreachable!("cell span target")
    };
    let table = node
        .object()
        .and_then(litchi_odp::scene::Object::table)
        .expect("resolved cell has table");
    let cell = &table.rows()[*row].cells()[*col];
    let mut span = [cell.column_span(), cell.row_span()].map(|n| u16::try_from(n).unwrap_or(0));
    let mut changed = false;
    for (i, part) in request.iter().enumerate() {
        let Some((n, key)) = part else { continue };
        span[i] = *n;
        let refused = |reason: &'static str| {
            Error::new(Code::UnsupportedProperty, reason)
                .with_format(litchi_core::FileFormat::Odp)
                .with_property_wire(key.as_str())
        };
        changed = table.check_span(*row, *col, span).map_err(refused)?;
        if changed && targets != 1 {
            return Err(refused("a merge needs a single anchor cell"));
        }
    }
    if changed {
        plan.changes.push(litchi_odp::scene::Change::MergeCells {
            target: node.own_story().expect("cell has an address"),
            span,
        });
    }
    Ok(())
}
