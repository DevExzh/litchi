//! XLS cell formatting: the read projection of a cell's resolved XF and the
//! unified property names of the native `FormatChange` writer.

use std::borrow::Cow;

use litchi_xls::{
    BorderStyle, Color as XlsColor, FillPattern, Font, FontEscapement, FontUnderline, Formatting,
    HorizontalAlignment, Palette, ReadingOrder, TextRotation, VerticalAlignment,
};

use super::spec::CellKey;
use crate::node::Value;
use crate::value::{Base, Color, Scalar};

pub(super) struct Styles<'a> {
    pub formatting: &'a Formatting,
    pub fonts: &'a [Font],
    pub palette: &'a Palette,
}

/// Borrow one XF and its font for the entire property walk.
#[derive(Clone, Copy)]
pub(super) struct CellStyle<'a> {
    pub formatting: &'a Formatting,
    pub format: Option<litchi_xls::EffectiveExtendedFormat<'a>>,
    pub font: Option<&'a Font>,
    palette: &'a Palette,
    colors: [Option<XlsColor>; 5],
    diagonal: bool,
}

impl<'a> Styles<'a> {
    pub(super) fn font(&self, index: u16) -> Option<&'a Font> {
        self.fonts.iter().find(|font| font.index() == index)
    }

    pub(super) fn resolve(&self, xf: u16) -> CellStyle<'a> {
        let format = self.formatting.resolved_cell_format(xf);
        let font = self.font(format.map_or(0, litchi_xls::ExtendedFormat::font_index));
        let mut colors = [None; 5];
        let mut diagonal = false;
        if let Some(format) = format {
            let b = format.borders();
            diagonal =
                b.diagonal().style() != BorderStyle::None && (b.diagonal_down() || b.diagonal_up());
            let sides = [b.left(), b.right(), b.top(), b.bottom(), b.diagonal()];
            if format.has_xf_extension()
                && sides.iter().any(|side| side.style() != BorderStyle::None)
            {
                let table = self.formatting.xf_extensions();
                let matches = |e: &&litchi_xls::XfExt| e.xf_index() == format.index();
                if let Some(ext) = table
                    .get(usize::from(format.index()))
                    .filter(matches)
                    .or_else(|| table.iter().find(matches))
                {
                    colors = ext.border_rgb_colors();
                }
            }
            for (index, side) in sides.into_iter().enumerate() {
                colors[index] = if side.style() == BorderStyle::None || (index == 4 && !diagonal) {
                    None
                } else {
                    colors[index].or_else(|| side.color(self.palette))
                };
            }
        }
        CellStyle {
            formatting: self.formatting,
            format: format.and_then(|xf| self.formatting.effective_extended_format(xf.index())),
            font,
            palette: self.palette,
            colors,
            diagonal,
        }
    }
}

impl CellStyle<'_> {
    pub(super) fn has_extended_properties(&self) -> bool {
        self.diagonal
            || self.colors.iter().any(Option::is_some)
            || self.format.is_some_and(|xf| {
                let alignment = xf.direct().alignment();
                alignment.rotation() != TextRotation::None
                    || alignment.reading_order() != ReadingOrder::Context
            })
    }
}

pub(super) fn color(color: XlsColor) -> Value<'static> {
    Value::Color(Color::rgb(color.red(), color.green(), color.blue()))
}

const fn horizontal_token(value: HorizontalAlignment) -> Option<&'static str> {
    Some(match value {
        HorizontalAlignment::General => return None,
        HorizontalAlignment::Left => "left",
        HorizontalAlignment::Center => "center",
        HorizontalAlignment::Right => "right",
        HorizontalAlignment::Fill => "fill",
        HorizontalAlignment::Justify => "justify",
        HorizontalAlignment::CenterAcrossSelection => "centerContinuous",
        HorizontalAlignment::Distributed => "distributed",
    })
}

const fn vertical_token(value: VerticalAlignment) -> Option<&'static str> {
    Some(match value {
        VerticalAlignment::Bottom => return None,
        VerticalAlignment::Top => "top",
        VerticalAlignment::Center => "center",
        VerticalAlignment::Justify => "justify",
        VerticalAlignment::Distributed => "distributed",
    })
}

fn border_token(value: BorderStyle) -> Option<&'static str> {
    Some(match value {
        BorderStyle::Thin => "thin",
        BorderStyle::Medium => "medium",
        BorderStyle::Dashed => "dashed",
        BorderStyle::Dotted => "dotted",
        BorderStyle::Thick => "thick",
        BorderStyle::Double => "double",
        BorderStyle::Hair => "hair",
        BorderStyle::MediumDashed => "mediumDashed",
        BorderStyle::DashDot => "dashDot",
        BorderStyle::MediumDashDot => "mediumDashDot",
        BorderStyle::DashDotDot => "dashDotDot",
        BorderStyle::MediumDashDotDot => "mediumDashDotDot",
        BorderStyle::SlantedDashDot => "slantDashDot",
        _ => return None,
    })
}

const FILL_PATTERNS: [(FillPattern, &str); 19] = [
    (FillPattern::None, "none"),
    (FillPattern::Solid, "solid"),
    (FillPattern::MediumGray, "mediumGray"),
    (FillPattern::DarkGray, "darkGray"),
    (FillPattern::LightGray, "lightGray"),
    (FillPattern::DarkHorizontal, "darkHorizontal"),
    (FillPattern::DarkVertical, "darkVertical"),
    (FillPattern::DarkDown, "darkDown"),
    (FillPattern::DarkUp, "darkUp"),
    (FillPattern::DarkGrid, "darkGrid"),
    (FillPattern::DarkTrellis, "darkTrellis"),
    (FillPattern::LightHorizontal, "lightHorizontal"),
    (FillPattern::LightVertical, "lightVertical"),
    (FillPattern::LightDown, "lightDown"),
    (FillPattern::LightUp, "lightUp"),
    (FillPattern::LightGrid, "lightGrid"),
    (FillPattern::LightTrellis, "lightTrellis"),
    (FillPattern::Gray125, "gray125"),
    (FillPattern::Gray0625, "gray0625"),
];

/// Non-default values only, mirroring the XLSX projection's omissions.
pub(super) fn value(style: &CellStyle<'_>, key: CellKey) -> Option<Value<'static>> {
    let formatting = style.formatting;
    let effective = style.format?;
    let format = effective.direct();
    let font = style.font;
    let custom_font = format.font_index() != 0;
    let palette = style.palette;
    let alignment = format.alignment();
    let borders = format.borders();
    let fill = format.fill();
    match key {
        CellKey::Bold => font?.is_bold().then_some(Value::Bool(true)),
        CellKey::Italic => font?.is_italic().then_some(Value::Bool(true)),
        CellKey::Subscript => {
            (font?.escapement() == FontEscapement::Subscript).then_some(Value::Bool(true))
        },
        CellKey::Superscript => {
            (font?.escapement() == FontEscapement::Superscript).then_some(Value::Bool(true))
        },
        CellKey::Strike => font?.is_struck_out().then_some(Value::Bool(true)),
        CellKey::Underline => underline(font?.underline()),
        CellKey::FontColor => palette.color(font?.color_index()).map(color),
        CellKey::FontSize => custom_font.then(|| {
            Value::Length(crate::value::Length::from_emu(
                i64::from(font.map_or(200, Font::height_twips)) * 635,
            ))
        }),
        CellKey::FontName => custom_font
            .then(|| font.map(|font| Value::Text(Cow::Owned(font.name().to_owned()))))
            .flatten(),
        CellKey::Fill => match fill.pattern() {
            FillPattern::None => None,
            _ => fill.foreground_color(palette).map(color),
        },
        CellKey::FillPattern => match fill.pattern() {
            FillPattern::None => None,
            FillPattern::Solid if fill.foreground_color(palette).is_some() => None,
            pattern => FILL_PATTERNS
                .iter()
                .find(|(candidate, _)| *candidate == pattern)
                .map(|(_, name)| Value::Token(name)),
        },
        CellKey::FillBg => match fill.pattern() {
            FillPattern::None | FillPattern::Solid => None,
            _ => fill.background_color(palette).map(color),
        },
        CellKey::BorderLeft => border_token(borders.left().style()).map(Value::Token),
        CellKey::BorderRight => border_token(borders.right().style()).map(Value::Token),
        CellKey::BorderTop => border_token(borders.top().style()).map(Value::Token),
        CellKey::BorderBottom => border_token(borders.bottom().style()).map(Value::Token),
        CellKey::BorderLeftColor => style.colors[0].map(color),
        CellKey::BorderRightColor => style.colors[1].map(color),
        CellKey::BorderTopColor => style.colors[2].map(color),
        CellKey::BorderBottomColor => style.colors[3].map(color),
        CellKey::BorderDiagonalColor => style.colors[4].map(color),
        CellKey::BorderDiagonal if style.diagonal => {
            border_token(borders.diagonal().style()).map(Value::Token)
        },
        CellKey::BorderDiagonal => None,
        CellKey::DiagonalDown => {
            (style.diagonal && borders.diagonal_down()).then_some(Value::Bool(true))
        },
        CellKey::DiagonalUp => {
            (style.diagonal && borders.diagonal_up()).then_some(Value::Bool(true))
        },
        CellKey::TextRotation => Some(Value::Int(match alignment.rotation() {
            TextRotation::None => return None,
            TextRotation::CounterClockwise(n) => i64::from(n),
            TextRotation::Clockwise(n) => 90 + i64::from(n),
            TextRotation::Vertical => 255,
        })),
        CellKey::ReadingOrder => match alignment.reading_order() {
            ReadingOrder::Context => None,
            ReadingOrder::LeftToRight => Some(Value::Token("ltr")),
            ReadingOrder::RightToLeft => Some(Value::Token("rtl")),
        },
        CellKey::WrapText => alignment.wraps_text().then_some(Value::Bool(true)),
        CellKey::Horizontal => horizontal_token(alignment.horizontal()).map(Value::Token),
        CellKey::Vertical => vertical_token(alignment.vertical()).map(Value::Token),
        CellKey::Indent => {
            (alignment.indent() > 0).then_some(Value::Int(i64::from(alignment.indent())))
        },
        CellKey::ShrinkToFit => alignment.shrinks_to_fit().then_some(Value::Bool(true)),
        CellKey::Locked => (!effective.locked()).then_some(Value::Bool(false)),
        CellKey::FormulaHidden => effective.hidden().then_some(Value::Bool(true)),
        CellKey::QuotePrefix => format.quote_prefix().then_some(Value::Bool(true)),
        CellKey::NumFmtId => {
            let id = format.number_format_id();
            (id != 0).then_some(Value::Int(i64::from(id)))
        },
        CellKey::NumberFormat => {
            let id = format.number_format_id();
            if id == 0 {
                return None;
            }
            let code = match formatting.number_format(id) {
                Some(format) => Cow::Owned(format.code().to_owned()),
                None if matches!(id, 1..=22 | 37..=49) => {
                    Cow::Borrowed(litchi_sheet::number_format::builtin(u32::from(id))?)
                },
                None => return None,
            };
            Some(Value::Text(code))
        },
        CellKey::Type
        | CellKey::Runs
        | CellKey::Formula
        | CellKey::Evaluated
        | CellKey::ArrayFormula
        | CellKey::ArrayRef
        | CellKey::CachedValue
        | CellKey::Empty
        | CellKey::Link
        | CellKey::Merge
        | CellKey::MergeAnchor
        | CellKey::Tooltip
        | CellKey::Display => None,
    }
}

/// The native horizontal alignment a unified token names.
pub(crate) fn horizontal(token: &str) -> Option<HorizontalAlignment> {
    Some(match token {
        "general" => HorizontalAlignment::General,
        "left" => HorizontalAlignment::Left,
        "center" => HorizontalAlignment::Center,
        "right" => HorizontalAlignment::Right,
        "fill" => HorizontalAlignment::Fill,
        "justify" => HorizontalAlignment::Justify,
        "centerContinuous" => HorizontalAlignment::CenterAcrossSelection,
        "distributed" => HorizontalAlignment::Distributed,
        _ => return None,
    })
}

/// The native vertical alignment a unified token names.
pub(crate) fn vertical(token: &str) -> Option<VerticalAlignment> {
    Some(match token {
        "top" => VerticalAlignment::Top,
        "center" => VerticalAlignment::Center,
        "bottom" => VerticalAlignment::Bottom,
        "justify" => VerticalAlignment::Justify,
        "distributed" => VerticalAlignment::Distributed,
        _ => return None,
    })
}

/// The native border line style a unified token names; `None` clears.
pub(crate) fn border(token: Option<&str>) -> Option<BorderStyle> {
    let Some(token) = token else {
        return Some(BorderStyle::None);
    };
    Some(match token {
        "none" => BorderStyle::None,
        "thin" => BorderStyle::Thin,
        "medium" => BorderStyle::Medium,
        "dashed" => BorderStyle::Dashed,
        "dotted" => BorderStyle::Dotted,
        "thick" => BorderStyle::Thick,
        "double" => BorderStyle::Double,
        "hair" => BorderStyle::Hair,
        "mediumDashed" => BorderStyle::MediumDashed,
        "dashDot" => BorderStyle::DashDot,
        "mediumDashDot" => BorderStyle::MediumDashDot,
        "dashDotDot" => BorderStyle::DashDotDot,
        "mediumDashDotDot" => BorderStyle::MediumDashDotDot,
        "slantDashDot" => BorderStyle::SlantedDashDot,
        _ => return None,
    })
}

/// The native fill pattern a unified token names.
pub(crate) fn fill_pattern(token: &str) -> Option<FillPattern> {
    FILL_PATTERNS
        .iter()
        .find(|(_, name)| *name == token)
        .map(|(pattern, _)| *pattern)
}

/// An opaque RGB color for a palette lookup.
pub(crate) fn rgb(value: Option<Scalar<'_>>) -> Option<XlsColor> {
    let Some(Scalar::Color(color)) = value else {
        return None;
    };
    if !color.transforms().is_empty() || color.spreadsheet_tint().is_some() {
        return None;
    }
    match color.base() {
        Base::Rgb(value) if value.alpha() == 0xff => {
            Some(XlsColor::new(value.red(), value.green(), value.blue()))
        },
        _ => None,
    }
}

/// Batch replay starts from a fresh file with the standard BIFF8 palette.
pub(crate) fn default_palette_color(color: Color) -> bool {
    rgb(Some(Scalar::Color(color)))
        .is_some_and(|rgb| Palette::default().palette_colors().contains(&rgb))
}

impl super::node::CellProps<'_> {
    /// Ordinary cell projection omits the face and size of font zero.
    /// Replay starts with the writer's default font, so compare the actual
    /// source font against that default even when no other attributes remain.
    pub(crate) fn dump_font(
        &self,
        props: &mut crate::Props<'static>,
        warnings: &mut Vec<crate::Error>,
        path: &str,
    ) {
        use crate::value::{Length, LengthStyle};
        use crate::{Code, Error, Key};
        use litchi_xls::sheet_features::edit::FontChange;
        use litchi_xls::writer::formatting::Font as DefaultFont;
        use std::sync::LazyLock;

        static FRESH: LazyLock<DefaultFont> = LazyLock::new(DefaultFont::default);
        let Some(font) = self.style.and_then(|s| s.font) else {
            return;
        };
        let mut warn = |key: &'static str| {
            warnings.push(
                Error::new(
                    Code::UnsupportedProperty,
                    format!(
                        "dump skipped {key} at {path} because it cannot be written to an XLS font"
                    ),
                )
                .with_property_wire(key)
                .with_format(litchi_core::FileFormat::Xls),
            );
        };
        let height = font.height_twips();
        if !(20..=8191).contains(&height) {
            warn("font.size");
        } else if height != FRESH.height {
            let size = Length::from_twips(i32::from(height)).display(LengthStyle::Points);
            props.push(Key::wire("font.size"), size.to_string());
        }
        if !FontChange::is_valid_name(font.name()) {
            warn("font.name");
        } else if font.name() != FRESH.name {
            props.push(Key::wire("font.name"), font.name().to_owned());
        }
    }
}

pub(super) fn underline(underline: FontUnderline) -> Option<Value<'static>> {
    match underline {
        FontUnderline::None => None,
        FontUnderline::Single => Some(Value::Token("single")),
        FontUnderline::Double => Some(Value::Token("double")),
        FontUnderline::SingleAccounting => Some(Value::Token("singleAccounting")),
        FontUnderline::DoubleAccounting => Some(Value::Token("doubleAccounting")),
    }
}
