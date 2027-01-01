//! Cell formatting assignments and the refusals of the native format editor.

use litchi_core::FileFormat;
use litchi_xls::sheet_features::edit::CellAppearance;

use super::native_edit_error;
use crate::error::{Code, Error, Result};
use crate::format::xls::spec::CellSetter;
use crate::value::Scalar;

/// Record one formatting assignment; each field may be named once.
pub(in crate::format::xls) fn stage_format(
    appearance: &mut CellAppearance,
    setter: CellSetter,
    value: Option<Scalar<'_>>,
) -> Result<()> {
    use crate::format::xls::style;
    use litchi_xls::{FontEscapement, FontUnderline, ReadingOrder};
    let change = &mut appearance.format;
    let font = &mut appearance.font;
    let invalid = |property: &'static str| {
        Error::new(
            Code::InvalidValue,
            "the XLS cell format value is not supported",
        )
        .with_format(FileFormat::Xls)
        .with_property_wire(property)
    };
    let duplicate = |property: &'static str| {
        Error::new(
            Code::InvalidArgument,
            "the same XLS cell property was supplied more than once",
        )
        .with_format(FileFormat::Xls)
        .with_property_wire(property)
    };
    let token = |value: &Option<Scalar<'_>>| match value {
        Some(Scalar::Token(token)) => Some(*token),
        _ => None,
    };
    macro_rules! assign {
        ($field:expr, $property:literal, $value:expr) => {{
            let value = $value.ok_or_else(|| invalid($property))?;
            if $field.replace(value).is_some() {
                return Err(duplicate($property));
            }
        }};
    }
    let flag = |value: &Option<Scalar<'_>>| match value {
        Some(Scalar::Bool(on)) => Some(*on),
        _ => None,
    };
    match setter {
        CellSetter::Bold => assign!(font.bold, "font.bold", flag(&value)),
        CellSetter::Italic => assign!(font.italic, "font.italic", flag(&value)),
        CellSetter::Subscript | CellSetter::Superscript => {
            let (key, script) = if setter == CellSetter::Subscript {
                ("subscript", FontEscapement::Subscript)
            } else {
                ("superscript", FontEscapement::Superscript)
            };
            let on = flag(&value).ok_or_else(|| invalid(key))?;
            if font.escapement.is_some() {
                return Err(duplicate(key));
            }
            font.escapement = Some(if on { script } else { FontEscapement::Normal });
        },
        CellSetter::Strike => assign!(font.strike, "strike", flag(&value)),
        CellSetter::Underline => assign!(
            font.underline,
            "underline",
            match token(&value) {
                Some("single") => Some(FontUnderline::Single),
                Some("double") => Some(FontUnderline::Double),
                Some("singleAccounting") => Some(FontUnderline::SingleAccounting),
                Some("doubleAccounting") => Some(FontUnderline::DoubleAccounting),
                None if value.is_none() => Some(FontUnderline::None),
                _ => None,
            }
        ),
        CellSetter::FontColor => assign!(font.color, "font.color", style::rgb(value)),
        CellSetter::FontSize => assign!(
            font.height_twips,
            "font.size",
            match value {
                Some(Scalar::Length(n)) if n.emu() % 635 == 0 => u16::try_from(n.emu() / 635)
                    .ok()
                    .filter(|n| (20..=8191).contains(n)),
                _ => None,
            }
        ),
        CellSetter::FontName => assign!(
            font.name,
            "font.name",
            match value {
                Some(Scalar::Text(name))
                    if litchi_xls::sheet_features::edit::FontChange::is_valid_name(name) =>
                    Some(name.to_owned()),
                _ => None,
            }
        ),
        CellSetter::NumberFormat => assign!(
            appearance.number_format,
            "numberformat",
            match value {
                Some(Scalar::Text(code)) if litchi_xls::NumberFormat::is_valid_code(code) =>
                    Some(code.to_owned()),
                None => Some("General".to_owned()),
                _ => None,
            }
        ),
        CellSetter::Horizontal => assign!(
            change.horizontal,
            "alignment.horizontal",
            token(&value).and_then(style::horizontal)
        ),
        CellSetter::Vertical => assign!(
            change.vertical,
            "alignment.vertical",
            token(&value).and_then(style::vertical)
        ),
        CellSetter::WrapText => assign!(change.wrap_text, "alignment.wrapText", flag(&value)),
        CellSetter::Indent => assign!(
            change.indent,
            "alignment.indent",
            match value {
                Some(Scalar::Int(value)) => u8::try_from(value).ok().filter(|value| *value <= 15),
                _ => None,
            }
        ),
        CellSetter::QuotePrefix => assign!(
            change.quote_prefix,
            "quotePrefix",
            Some(matches!(value, Some(Scalar::Bool(true))))
        ),
        CellSetter::Locked => assign!(change.locked, "protection.locked", flag(&value)),
        CellSetter::FormulaHidden => {
            assign!(change.formula_hidden, "protection.hidden", flag(&value))
        },
        CellSetter::ShrinkToFit => {
            assign!(change.shrink_to_fit, "alignment.shrinkToFit", flag(&value))
        },
        CellSetter::TextRotation => {
            let rotation = match value {
                None => 0,
                Some(Scalar::Int(n @ (0..=180 | 255))) => n as u8,
                _ => {
                    return Err(Error::new(
                        Code::InvalidValue,
                        "text rotation must be 0..=180 or 255",
                    ));
                },
            };
            assign!(
                change.text_rotation,
                "alignment.textRotation",
                Some(rotation)
            );
        },
        CellSetter::ReadingOrder => assign!(
            change.reading_order,
            "alignment.readingOrder",
            Some(match token(&value) {
                Some("ltr") => ReadingOrder::LeftToRight,
                Some("rtl") => ReadingOrder::RightToLeft,
                _ => ReadingOrder::Context,
            })
        ),
        CellSetter::BorderAll => assign!(
            change.border_all,
            "border.all",
            style::border(token(&value))
        ),
        CellSetter::BorderDiagonal => assign!(
            change.border_diagonal,
            "border.diagonal",
            style::border(token(&value))
        ),
        CellSetter::DiagonalUp => assign!(
            change.diagonal_up,
            "border.diagonalUp",
            Some(flag(&value).unwrap_or(false))
        ),
        CellSetter::DiagonalDown => assign!(
            change.diagonal_down,
            "border.diagonalDown",
            Some(flag(&value).unwrap_or(false))
        ),
        CellSetter::BorderAllColor | CellSetter::BorderColor(_) => {
            let field = match setter {
                CellSetter::BorderColor(i) => &mut change.border_colors[usize::from(i)],
                _ => &mut change.border_color,
            };
            assign!(
                field,
                "border.color",
                if value.is_none() {
                    Some(None)
                } else {
                    style::rgb(value).map(Some)
                }
            );
        },
        CellSetter::BorderLeft => {
            assign!(
                change.border_left,
                "border.left",
                style::border(token(&value))
            )
        },
        CellSetter::BorderRight => {
            assign!(
                change.border_right,
                "border.right",
                style::border(token(&value))
            )
        },
        CellSetter::BorderTop => assign!(
            change.border_top,
            "border.top",
            style::border(token(&value))
        ),
        CellSetter::BorderBottom => {
            assign!(
                change.border_bottom,
                "border.bottom",
                style::border(token(&value))
            )
        },
        CellSetter::FillPattern => assign!(
            change.fill_pattern,
            "fillPattern",
            token(&value).and_then(style::fill_pattern)
        ),
        CellSetter::Fill => {
            assign!(change.fill_foreground, "fill", style::rgb(value));
            change.solid_on_color_change = true;
        },
        CellSetter::FillBg => assign!(change.fill_background, "fillBg", style::rgb(value)),
        CellSetter::Merge
        | CellSetter::Value
        | CellSetter::Type
        | CellSetter::Clear
        | CellSetter::Formula
        | CellSetter::Runs
        | CellSetter::Reference
        | CellSetter::Shift => {},
    }
    Ok(())
}

/// Map a native format refusal: a color outside the workbook palette is an
/// invalid value for this workbook.
pub(super) fn format_error(
    error: litchi_xls::package::edit::Error,
    change: &CellAppearance,
) -> Error {
    use litchi_xls::package::edit::Error as Native;
    match &error {
        Native::CellValues(litchi_xls::Error::Refused(r))
            if r.operation().starts_with("border.") =>
        {
            border_palette_error(r)
        },
        Native::CellValues(litchi_xls::Error::UnsupportedFeature(reason))
            if reason.contains("palette") =>
        {
            fill_palette_error()
        },
        Native::CellValues(litchi_xls::Error::UnsupportedFeature(reason))
            if reason.contains("protection") =>
        {
            let property = if change.format.locked.is_some() {
                "protection.locked"
            } else {
                "protection.hidden"
            };
            let message = if reason.contains("extended XF") {
                "cannot change protection on an XLS cell with an extended format".to_owned()
            } else {
                reason.clone()
            };
            Error::new(Code::UnsupportedCapability, message)
                .with_property_wire(property)
                .with_format(FileFormat::Xls)
                .with_suggestion(
                    "change the cell protection in Excel or use a cell with a standard format",
                )
        },
        _ => native_edit_error(error),
    }
}

pub(in crate::format::xls) fn border_palette_error(refusal: &litchi_core::edit::Refusal) -> Error {
    Error::new(Code::InvalidValue, refusal.reason())
        .with_format(FileFormat::Xls)
        .with_property_wire(refusal.operation())
        .with_suggestion("use one of the workbook's 56 palette colors or null for automatic color")
}

pub(in crate::format::xls) fn fill_palette_error() -> Error {
    Error::new(
        Code::InvalidValue,
        "the XLS fill color is not an entry of the workbook palette",
    )
    .with_format(FileFormat::Xls)
    .with_property_wire("fill")
    .with_suggestion("use one of the workbook's 56 palette colors")
}

// A missing color needs a workbook edit. Materialize absent cells first so
// one XF remap can apply to the complete selection, including packed cells.
pub(super) fn custom_colors(
    file: &super::Xls,
    targets: &[super::CellTarget],
    change: &CellAppearance,
    limits: &super::SemanticLimits,
) -> Result<super::WriteCommit> {
    let cells: Vec<_> = targets.iter().map(|t| (t.sheet, t.reference)).collect();
    if targets.iter().all(|t| t.present) {
        return file.set_appearance(&cells, change, limits);
    }
    let mut edit = file
        .editable_package_for_write_with_snapshot_limit(limits.max_snapshot_bytes())?
        .edit()
        .map_err(native_edit_error)?;
    for &(sheet, at) in &cells {
        if edit
            .source_cell(sheet, at)
            .map_err(native_edit_error)?
            .is_none()
        {
            edit.insert_cell(sheet, at, super::NativeValue::Blank)
                .map_err(native_edit_error)?;
        }
    }
    super::typed::publish(
        file,
        edit.commit().map_err(native_edit_error)?,
        &cells,
        change,
        limits,
    )
}

impl super::StepPatch {
    pub(crate) fn color_warnings(&self, channel: Option<(&mut Vec<Error>, usize)>) {
        let Some((warnings, index)) = channel else {
            return;
        };
        match self {
            Self::Sequence(pair) => {
                pair.0.color_warnings(Some((warnings, index)));
                pair.1.color_warnings(Some((warnings, index)));
            },
            Self::Features(patch) => {
                for &(requested, actual) in patch.color_substitutions() {
                    let rgb = |c: litchi_xls::Color| {
                        u32::from_be_bytes([0, c.red(), c.green(), c.blue()])
                    };
                    warnings.push(Error::new(Code::UnsupportedProperty,format!(
                        "the XLS palette is full, so #{:06X} was replaced by the nearest color #{:06X}",
                        rgb(requested), rgb(actual)
                    )).with_format(FileFormat::Xls).with_item(index));
                }
            },
            _ => {},
        }
    }
}
