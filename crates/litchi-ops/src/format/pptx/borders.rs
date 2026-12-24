//! OfficeCLI table-cell border descriptors.

use crate::value::{Color, ColorContext, Length, LengthContext, LengthStyle, Scalar};
use crate::{Code, Error, Result};
use litchi_drawingml::line::PresetDash;
use litchi_pptx::opened::Rgb;
use litchi_pptx::table::{CellBorder, CellEdge};

pub(super) fn edges(edge: Option<CellEdge>) -> &'static [CellEdge] {
    match edge {
        Some(CellEdge::Left) => &[CellEdge::Left],
        Some(CellEdge::Right) => &[CellEdge::Right],
        Some(CellEdge::Top) => &[CellEdge::Top],
        Some(CellEdge::Bottom) => &[CellEdge::Bottom],
        Some(CellEdge::DownDiagonal) => &[CellEdge::DownDiagonal],
        Some(CellEdge::UpDiagonal) => &[CellEdge::UpDiagonal],
        None => &CellEdge::ALL[..4],
        Some(_) => &[],
    }
}

pub(super) fn parse(value: Scalar<'_>) -> Result<CellBorder> {
    let invalid = || {
        Error::new(
            Code::InvalidValue,
            "a border takes a width, a preset dash and an RGB color",
        )
    };
    let unsupported = || {
        Error::new(
            Code::UnsupportedProperty,
            "theme colors and color transforms are not supported in borders",
        )
        .with_suggestion("use an RGB color such as 1F4E79")
    };
    let Scalar::Text(value) = value else {
        return Err(invalid());
    };
    let value = value.trim();
    if value.eq_ignore_ascii_case("none") {
        return Ok(CellBorder::NoFill);
    }
    let (width, dash, color) = if value.contains(';') {
        let mut parts = value.split(';').map(str::trim);
        let style = parts.next().ok_or_else(invalid)?;
        let eighths: u32 = litchi_drawingml::lexical::integer(parts.next().ok_or_else(invalid)?)
            .map_err(|_| invalid())?;
        let width = (i64::from(eighths) * 12_700 + 4) / 8;
        let color = parts.next().unwrap_or("000000");
        let dash = match style {
            "single" | "solid" => PresetDash::Solid,
            "dashed" => PresetDash::Dash,
            "dotted" => PresetDash::Dot,
            other => PresetDash::from_token_ignore_case(other).ok_or_else(invalid)?,
        };
        if parts.next().is_some() {
            return Err(invalid());
        }
        (width, dash, color)
    } else {
        let mut parts = value.split_whitespace();
        let width = Length::parse_in(parts.next().ok_or_else(invalid)?, LengthContext::LineWidth)
            .map_err(|_| invalid())?
            .emu();
        let next = parts.next();
        let dash = next.and_then(PresetDash::from_token_ignore_case);
        let color = if dash.is_some() { parts.next() } else { next };
        if parts.next().is_some() {
            return Err(invalid());
        }
        (
            width,
            dash.unwrap_or(PresetDash::Solid),
            color.unwrap_or("000000"),
        )
    };
    if !(0..=20_116_800).contains(&width) {
        return Err(invalid());
    }
    let color = Color::parse(color, ColorContext::Drawing).map_err(|_| invalid())?;
    let crate::value::Base::Rgb(rgb) = color.base() else {
        return Err(unsupported());
    };
    if !color.transforms().is_empty() {
        return Err(unsupported());
    }
    let (width, color) = (width as u32, Rgb([rgb.red(), rgb.green(), rgb.blue()]));
    Ok(match rgb.alpha() {
        255 => CellBorder::Stroke { width, dash, color },
        alpha => CellBorder::Translucent {
            width,
            dash,
            color,
            alpha,
        },
    })
}

pub(super) fn display(border: CellBorder) -> Option<String> {
    let (width, dash, Rgb([r, g, b]), alpha) = match border {
        CellBorder::NoFill => return Some("none".to_owned()),
        CellBorder::Stroke { width, dash, color } => (width, dash, color, 255),
        CellBorder::Translucent {
            width,
            dash,
            color,
            alpha,
        } => (width, dash, color, alpha),
        _ => return None,
    };
    let mut text = format!(
        "{} {dash} #{r:02X}{g:02X}{b:02X}",
        Length::from_emu(i64::from(width)).display(LengthStyle::PointsFirst)
    );
    if alpha != 255 {
        text.push_str(&format!("{alpha:02X}"));
    }
    Some(text)
}

/// Apply interior dividers on both facing edges and perimeter strokes on
/// the outside cells. Named strokes override the common stroke.
pub(super) fn set_cells(
    edit: &mut litchi_pptx::opened::Edit,
    slide: usize,
    shape: litchi_core::Position,
    grid: &[u32],
    borders: [Option<Option<CellBorder>>; 7],
    fills: [Option<litchi_pptx::opened::CellFill>; 2],
    limits: &crate::transaction::SemanticLimits,
) -> Result<()> {
    use super::structure::bound;
    use crate::transaction::LimitKind;
    use litchi_pptx::opened::{MAX_SHAPE_PROPERTIES_REPLACEMENTS, TextAssignment};

    let rows = grid.len();
    let cols = grid.first().copied().unwrap_or(0) as usize;
    if rows == 0 || cols == 0 || grid.iter().any(|&n| n as usize != cols) {
        return Err(Error::new(
            Code::UnsupportedCapability,
            "table dividers require a rectangular grid",
        ));
    }
    if rows == 1 && fills[1].is_some() {
        return Err(
            Error::new(Code::InvalidValue, "the table has no body rows to fill")
                .with_property_wire("bodyFill"),
        );
    }
    for (axis, count, name) in [(0, rows, "border.horizontal"), (1, cols, "border.vertical")] {
        if borders[axis].is_some() && count < 2 {
            return Err(Error::new(
                Code::UnsupportedProperty,
                "the table has no interior divider on this axis",
            )
            .with_property_wire(name));
        }
    }
    let count = rows.saturating_mul(cols);
    bound(
        LimitKind::ExpandedTargets,
        count,
        limits.max_expanded_targets(),
    )?;
    bound(
        LimitKind::StagedBytes,
        count.saturating_mul(size_of::<TextAssignment<'_>>()),
        limits.max_staged_bytes(),
    )?;
    let strokes = [2, 3, 4, 5, 0, 1].map(|i| borders[i].or(borders[6]));
    let has_borders = strokes.iter().any(Option::is_some);
    let mut assignments = Vec::new();
    assignments
        .try_reserve_exact(count)
        .map_err(|source| crate::transaction::Error::Allocation { source })?;
    for row in 0..rows {
        let fill = fills[usize::from(row != 0)];
        if fill.is_none() && !has_borders {
            continue;
        }
        for col in 0..cols {
            assignments.push(TextAssignment::table_strokes(
                shape,
                row.into(),
                col.into(),
                &strokes,
                fill,
            ));
        }
    }
    let chunks = assignments
        .chunks(MAX_SHAPE_PROPERTIES_REPLACEMENTS)
        .collect::<Vec<_>>();
    edit.set_text_property_chunks(slide, &chunks)?;
    Ok(())
}
