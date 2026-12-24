//! Map the font and solid fill of a cell test to the XLSB differential style.

use crate::sheet::model::{self, Color, Dxf, Pattern};
use litchi_xlsb::conditional_formatting::edit::{DifferentialStyle, Underline};

fn rgb(color: &Color) -> Option<u32> {
    let Color::Rgb(color) = color else {
        return None;
    };
    Some(u32::from_be_bytes([0, color.r, color.g, color.b]))
}

pub(in crate::sheet) fn style(dxf: &Dxf) -> Option<DifferentialStyle> {
    if dxf.border.is_some() || dxf.number_format.is_some() {
        return None;
    }
    let mut out = DifferentialStyle::default();
    if let Some(fill) = &dxf.fill {
        if fill.pattern != Pattern::Solid || fill.gradient {
            return None;
        }
        out.fill = Some(rgb(&fill.foreground)?);
    }
    if let Some(color) = &dxf.font_color {
        out.font_color = Some(rgb(color)?);
    }
    out.bold = dxf.bold;
    out.italic = dxf.italic;
    out.strike = dxf.strike;
    out.underline = dxf.underline.map(|u| match u {
        model::Underline::None => Underline::None,
        model::Underline::Single => Underline::Single,
        model::Underline::Double => Underline::Double,
        model::Underline::SingleAccounting => Underline::SingleAccounting,
        model::Underline::DoubleAccounting => Underline::DoubleAccounting,
    });
    Some(out)
}
