//! Map the font and solid fill of a cell test from and to the XLSB
//! differential style.

use crate::sheet::model::{self, Color, Dxf, Pattern};
use litchi_xlsb::conditional_formatting::edit::{DifferentialStyle, Underline};

fn rgb(color: &Color) -> Option<u32> {
    let Color::Rgb(color) = color else {
        return None;
    };
    Some(u32::from_be_bytes([0, color.r, color.g, color.b]))
}

/// The XLSB style, with whether it leaves out a part of `dxf`.
pub(in crate::sheet) fn style(dxf: &Dxf) -> (DifferentialStyle, bool) {
    let mut lossy = dxf.border.is_some() || dxf.number_format.is_some();
    let mut color = |source: &Color| {
        let color = rgb(source);
        lossy |= color.is_none();
        color
    };
    let mut out = DifferentialStyle {
        font_color: dxf.font_color.as_ref().and_then(&mut color),
        ..Default::default()
    };
    match &dxf.fill {
        Some(fill) if fill.pattern == Pattern::Solid && !fill.gradient => {
            out.fill = color(&fill.foreground);
        },
        Some(_) => lossy = true,
        None => {},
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
    (out, lossy)
}

/// The model form of an XLSB differential style; its font size and name have
/// no place in the model.
pub(in crate::sheet) fn model(style: &DifferentialStyle) -> Dxf {
    let color = |value: u32| {
        let [_, red, green, blue] = value.to_be_bytes();
        Color::Rgb(litchi_core::RGBColor::new(red, green, blue))
    };
    Dxf {
        font_color: style.font_color.map(color),
        bold: style.bold,
        italic: style.italic,
        strike: style.strike,
        underline: style.underline.and_then(|underline| match underline {
            Underline::None => Some(model::Underline::None),
            Underline::Single => Some(model::Underline::Single),
            Underline::Double => Some(model::Underline::Double),
            Underline::SingleAccounting => Some(model::Underline::SingleAccounting),
            Underline::DoubleAccounting => Some(model::Underline::DoubleAccounting),
            _ => None,
        }),
        // Excel paints a solid differential fill in its background color.
        fill: style.fill.map(|value| model::Fill {
            pattern: Pattern::Solid,
            foreground: color(value),
            background: color(value),
            gradient: false,
        }),
        ..Dxf::default()
    }
}
