//! Admission and value conversion for XLSB cell and range properties.

use super::super::spec::{CELL_WRITE_TABLE, CellSetter};
use super::{
    CellAssignments, NativeFormat, NativeScalar, WRITE_ENTRY_OVERHEAD, allocation,
    caller_value_error, staged_limit,
};
use crate::error::{Code, Error, Result};
use crate::format::workbook::cell_type::{self, CellType};
use crate::format::workbook::{fill::normalize_fill_pattern_value, spec::FILL_PATTERN};
use crate::props::Props;
use crate::registry::Operation;
use crate::transaction::SemanticLimits;
use crate::value::Scalar;
use litchi_core::FileFormat;
use litchi_xlsb::cell_values::BorderLine as NativeBorderLine;

/// Rich-text runs share the cell font vocabulary and value checks.
pub(in crate::format::xlsb) fn run_font(
    props: &Props<'_>,
    limits: &SemanticLimits,
) -> Result<NativeFormat> {
    use crate::registry::Access;
    for (key, _) in props.iter() {
        if !matches!(
            CELL_WRITE_TABLE
                .lookup(key.as_str())
                .map(|(_, entry)| entry.access),
            Some(Access::SetAndAdd(
                CellSetter::Bold
                    | CellSetter::Italic
                    | CellSetter::FontName
                    | CellSetter::FontSize
                    | CellSetter::FontColor
                    | CellSetter::Subscript
                    | CellSetter::Superscript
            ))
        ) {
            return Err(Error::new(
                Code::UnsupportedProperty,
                "expected an XLSB run font property",
            )
            .with_property_wire(key.as_str().to_owned()));
        }
    }
    Ok(admit_cell_properties(props, limits)?.format)
}

/// The key of a cell write that gives its content, as the caller spelled it.
pub(super) fn value_key<'a>(props: &'a Props<'_>) -> Option<&'a str> {
    props.iter().map(|(key, _)| key.as_str()).find(|key| {
        CELL_WRITE_TABLE.lookup(key).is_some_and(|(_, entry)| {
            matches!(
                entry.spec.name,
                "value" | "clear" | "formula" | "type" | "runs"
            )
        })
    })
}

pub(super) fn admit_cell_properties(
    props: &Props<'_>,
    limits: &SemanticLimits,
) -> Result<CellAssignments> {
    let mut assignments = CellAssignments {
        value: None,
        retype: None,
        date: None,
        formula: None,
        format: NativeFormat::default(),
        staged_bytes: WRITE_ENTRY_OVERHEAD,
    };
    let mut clear = false;
    let (mut kind, mut runs) = (None, None);
    let mut seen = Vec::<CellSetter>::new();
    // `border.all` fans out to the four sides; a side named in the same set
    // overrides it. Colors need a line style in the same set.
    let mut all_line: Option<Option<litchi_xlsb::styles::BorderStyle>> = None;
    let mut all_color: Option<u32> = None;
    let mut lines: [Option<Option<litchi_xlsb::styles::BorderStyle>>; 4] = [None; 4];
    let mut colors: [Option<u32>; 4] = [None; 4];
    for (key, value) in props.iter() {
        let (_, entry) = CELL_WRITE_TABLE
            .resolve(key.as_str())
            .map_err(|error| error.with_property_wire(key.as_str().to_owned()))?;
        let entry = *entry;
        let normalized = (entry.spec.name == "fillPattern")
            .then(|| normalize_fill_pattern_value(value))
            .flatten();
        let value = normalized.as_ref().unwrap_or(value);
        entry
            .prepare(Operation::Set, value, |setter, value| {
                if seen.contains(&setter) {
                    return Err(duplicate_cell_property(entry.spec.name));
                }
                seen.try_reserve(1)
                    .map_err(|_| allocation("XLSB cell property set"))?;
                seen.push(setter);
                let property = entry.spec.name;
                let format = &mut assignments.format;
                match setter {
                    CellSetter::Value => {
                        let scalar = match value {
                            Some(value) => native_scalar(value)?,
                            None => NativeScalar::Blank,
                        };
                        let bytes = native_scalar_bytes(&scalar);
                        assignments.staged_bytes = assignments
                            .staged_bytes
                            .checked_add(bytes)
                            .ok_or_else(|| staged_limit(usize::MAX, limits.max_staged_bytes()))?;
                        assignments.value = Some(scalar);
                    },
                    CellSetter::Type => {
                        let named = CellType::of(value)
                            .ok_or_else(|| invalid_cell_value(property, cell_type::UNKNOWN))?;
                        kind = Some(named);
                        assignments.staged_bytes += size_of::<NativeScalar>();
                    },
                    CellSetter::Runs => {
                        let Some(Scalar::Text(text)) = value else {
                            return Err(invalid_cell_value(property, cell_type::RUNS));
                        };
                        assignments.staged_bytes =
                            assignments.staged_bytes.saturating_add(text.len());
                        if assignments.staged_bytes > limits.max_staged_bytes() {
                            return Err(staged_limit(
                                assignments.staged_bytes,
                                limits.max_staged_bytes(),
                            ));
                        }
                        runs = Some(super::content::parse_runs(text, limits)?);
                    },
                    CellSetter::Clear => {
                        let Some(Scalar::Bool(true)) = value else {
                            return Err(Error::new(Code::InvalidValue, "clear must be true")
                                .with_format(FileFormat::Xlsb)
                                .with_property_wire("clear"));
                        };
                        clear = true;
                        assignments.staged_bytes = assignments
                            .staged_bytes
                            .checked_add(1)
                            .ok_or_else(|| staged_limit(usize::MAX, limits.max_staged_bytes()))?;
                    },
                    CellSetter::Formula => {
                        let Some(Scalar::Text(text)) = value else {
                            return Err(invalid_cell_value(property, "formula must be text"));
                        };
                        assignments.staged_bytes = assignments
                            .staged_bytes
                            .checked_add(text.len())
                            .ok_or_else(|| staged_limit(usize::MAX, limits.max_staged_bytes()))?;
                        assignments.formula = Some(text.trim_start().to_owned());
                    },
                    CellSetter::Bold => format.bold = Some(cell_bool(value, property)?),
                    CellSetter::Italic => format.italic = Some(cell_bool(value, property)?),
                    CellSetter::Strike => format.strike = Some(cell_bool(value, property)?),
                    CellSetter::Underline => {
                        format.underline = Some(matches!(value, Some(Scalar::Token("single"))));
                    },
                    CellSetter::FontName => {
                        let Some(Scalar::Text(name)) = value else {
                            return Err(invalid_cell_value(property, "font name must be text"));
                        };
                        format.font_name = Some(name.to_owned());
                    },
                    CellSetter::FontSize => {
                        let Some(Scalar::Length(size)) = value else {
                            return Err(invalid_cell_value(property, "font size must be a length"));
                        };
                        format.font_size = Some(size.points());
                    },
                    CellSetter::FontColor => format.font_color = Some(cell_color(value, property)?),
                    CellSetter::Fill => format.fill = Some(cell_color(value, property)?),
                    CellSetter::Superscript | CellSetter::Subscript => {
                        if format.script.is_some() {
                            return Err(Error::new(
                                Code::InvalidArgument,
                                "superscript and subscript cannot be supplied together",
                            ));
                        }
                        let script = if setter == CellSetter::Superscript {
                            1
                        } else {
                            2
                        };
                        format.script = Some(if matches!(value, Some(Scalar::Bool(true))) {
                            script
                        } else {
                            0
                        });
                    },
                    CellSetter::Locked => {
                        format.locked = Some(matches!(value, Some(Scalar::Bool(true))))
                    },
                    CellSetter::FillPattern => {
                        format.fill_pattern = Some(match value {
                            Some(Scalar::Token(token)) => Some(
                                FILL_PATTERN
                                    .index(token)
                                    .and_then(|i| u32::try_from(i).ok())
                                    .ok_or_else(|| {
                                        invalid_cell_value(property, "unknown fill pattern")
                                    })?,
                            ),
                            _ => None,
                        });
                    },
                    CellSetter::FillBg => format.fill_bg = Some(cell_color(value, property)?),
                    CellSetter::Diagonal => {
                        format.diagonal = Some(border_line(value).unwrap_or_default())
                    },
                    CellSetter::DiagonalColor => {
                        format.diagonal_color = Some(cell_color(value, property)?)
                    },
                    CellSetter::DiagonalUp => {
                        format.diagonal_up = Some(matches!(value, Some(Scalar::Bool(true))))
                    },
                    CellSetter::DiagonalDown => {
                        format.diagonal_down = Some(matches!(value, Some(Scalar::Bool(true))))
                    },
                    CellSetter::BorderAll => all_line = Some(border_line(value)),
                    CellSetter::BorderAllColor => {
                        all_color = cell_color(value, property)?;
                    },
                    CellSetter::BorderLeft
                    | CellSetter::BorderRight
                    | CellSetter::BorderTop
                    | CellSetter::BorderBottom => {
                        lines[border_side(setter)] = Some(border_line(value));
                    },
                    CellSetter::BorderLeftColor
                    | CellSetter::BorderRightColor
                    | CellSetter::BorderTopColor
                    | CellSetter::BorderBottomColor => {
                        colors[border_side(setter)] = cell_color(value, property)?;
                    },
                    CellSetter::NumberFormat => {
                        let Some(Scalar::Text(code)) = value else {
                            return Err(invalid_cell_value(property, "number format must be text"));
                        };
                        litchi_xlsb::cell_values::validate_number_format(code)
                            .map_err(|err| caller_value_error(err, property))?;
                        format.number_format = Some(code.to_owned());
                    },
                    CellSetter::Horizontal => {
                        format.horizontal = Some(match value {
                            Some(Scalar::Token(token)) => horizontal_token(token),
                            _ => {
                                return Err(invalid_cell_value(
                                    property,
                                    "horizontal alignment must be a token",
                                ));
                            },
                        });
                    },
                    CellSetter::Vertical => {
                        format.vertical = Some(match value {
                            Some(Scalar::Token(token)) => vertical_token(token),
                            _ => {
                                return Err(invalid_cell_value(
                                    property,
                                    "vertical alignment must be a token",
                                ));
                            },
                        });
                    },
                    CellSetter::WrapText => format.wrap_text = Some(cell_bool(value, property)?),
                    CellSetter::ShrinkToFit => {
                        format.shrink_to_fit = Some(cell_bool(value, property)?);
                    },
                    CellSetter::TextRotation => {
                        let rotation = cell_byte(value, property)?;
                        if rotation > 180 && rotation != 255 {
                            return Err(invalid_cell_value(
                                property,
                                "text rotation must be 0..=180 or 255",
                            ));
                        }
                        format.rotation = Some(rotation);
                    },
                    CellSetter::Indent => format.indent = Some(cell_byte(value, property)?),
                    CellSetter::ReadingOrder => {
                        format.reading_order = Some(match value {
                            Some(Scalar::Token("ltr")) => 1,
                            Some(Scalar::Token("rtl")) => 2,
                            _ => 0,
                        });
                    },
                }
                Ok(())
            })
            .map_err(|error| {
                let error = error.with_format(FileFormat::Xlsb);
                if entry.spec.name == "numberformat" {
                    error.with_property_wire(key.as_str().to_owned())
                } else {
                    error
                }
            })?;
    }
    for (side, line) in lines.iter_mut().enumerate() {
        if line.is_none() && all_line.is_some() {
            *line = all_line;
        }
        if colors[side].is_none() {
            colors[side] = all_color;
        }
        let color = colors[side];
        let resolved = match *line {
            Some(Some(style)) => Some(Some(NativeBorderLine { style, color })),
            Some(None) => {
                if color.is_some() {
                    return Err(invalid_cell_value(
                        "border.color",
                        "a border color cannot be set on a removed line",
                    ));
                }
                Some(None)
            },
            None => {
                if color.is_some() {
                    return Err(Error::new(
                        Code::InvalidArgument,
                        "an XLSB border color needs its line style in the same set",
                    )
                    .with_format(FileFormat::Xlsb)
                    .with_suggestion(
                        "set `border.<side>` (or `border.all`) together with its color",
                    ));
                }
                None
            },
        };
        let target = &mut assignments.format;
        match side {
            0 => target.border_left = resolved,
            1 => target.border_right = resolved,
            2 => target.border_top = resolved,
            _ => target.border_bottom = resolved,
        }
    }
    if clear {
        if assignments.value.is_some() {
            return Err(Error::new(
                Code::InvalidArgument,
                "cell properties value and clear cannot be supplied together",
            )
            .with_format(FileFormat::Xlsb)
            .with_property_wire("clear"));
        }
        assignments.value = Some(NativeScalar::Blank);
    }
    if assignments.formula.is_some() && assignments.value.is_some() {
        return Err(Error::new(
            Code::InvalidArgument,
            "cell properties formula and value (or clear) cannot be supplied together",
        )
        .with_format(FileFormat::Xlsb)
        .with_property_wire("formula"));
    }
    super::content::combine(&mut assignments, kind, runs)?;
    assignments
        .format
        .validate()
        .map_err(|error| caller_value_error(error, "format"))?;
    if assignments.value.is_none()
        && assignments.retype.is_none()
        && assignments.formula.is_none()
        && assignments.format.is_empty()
        && !props.is_empty()
    {
        return Err(Error::new(
            Code::InvalidArgument,
            "an XLSB cell write requires value, clear, formula or a format property",
        )
        .with_format(FileFormat::Xlsb));
    }
    Ok(assignments)
}

const fn border_side(setter: CellSetter) -> usize {
    match setter {
        CellSetter::BorderLeft | CellSetter::BorderLeftColor => 0,
        CellSetter::BorderRight | CellSetter::BorderRightColor => 1,
        CellSetter::BorderTop | CellSetter::BorderTopColor => 2,
        _ => 3,
    }
}

fn border_line(value: Option<Scalar<'_>>) -> Option<litchi_xlsb::styles::BorderStyle> {
    use litchi_xlsb::styles::BorderStyle;
    let Some(Scalar::Token(token)) = value else {
        return None;
    };
    Some(match token {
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
        "slantDashDot" => BorderStyle::SlantDashDot,
        _ => return None,
    })
}

fn horizontal_token(token: &str) -> litchi_xlsb::styles::HorizontalAlignment {
    use litchi_xlsb::styles::HorizontalAlignment;
    match token {
        "left" => HorizontalAlignment::Left,
        "center" => HorizontalAlignment::Center,
        "right" => HorizontalAlignment::Right,
        "fill" => HorizontalAlignment::Fill,
        "justify" => HorizontalAlignment::Justify,
        "centerContinuous" => HorizontalAlignment::CenterContinuous,
        "distributed" => HorizontalAlignment::Distributed,
        _ => HorizontalAlignment::General,
    }
}

fn vertical_token(token: &str) -> litchi_xlsb::styles::VerticalAlignment {
    use litchi_xlsb::styles::VerticalAlignment;
    match token {
        "top" => VerticalAlignment::Top,
        "center" => VerticalAlignment::Center,
        "justify" => VerticalAlignment::Justify,
        "distributed" => VerticalAlignment::Distributed,
        _ => VerticalAlignment::Bottom,
    }
}

fn cell_bool(value: Option<Scalar<'_>>, property: &'static str) -> Result<bool> {
    match value {
        Some(Scalar::Bool(value)) => Ok(value),
        _ => Err(invalid_cell_value(property, "the property must be boolean")),
    }
}

fn cell_byte(value: Option<Scalar<'_>>, property: &'static str) -> Result<u8> {
    match value {
        Some(Scalar::Int(value)) => u8::try_from(value)
            .map_err(|_| invalid_cell_value(property, "the integer is outside its field")),
        _ => Err(invalid_cell_value(
            property,
            "the property must be an integer",
        )),
    }
}

/// A direct RGB color, or `None` for a null (automatic color, no fill).
fn cell_color(value: Option<Scalar<'_>>, property: &'static str) -> Result<Option<u32>> {
    let Some(value) = value else {
        return Ok(None);
    };
    let Scalar::Color(color) = value else {
        return Err(invalid_cell_value(property, "the property must be a color"));
    };
    if !color.transforms().is_empty() || color.spreadsheet_tint().is_some() {
        return Err(invalid_cell_value(
            property,
            "XLSB colors take no transforms or tint",
        ));
    }
    match color.base() {
        crate::value::Base::Rgb(rgb) => Ok(Some(u32::from_be_bytes([
            rgb.alpha(),
            rgb.red(),
            rgb.green(),
            rgb.blue(),
        ]))),
        _ => Err(Error::new(
            Code::UnsupportedCapability,
            "XLSB formatting writes direct RGB colors only",
        )
        .with_format(FileFormat::Xlsb)
        .with_property_wire(property)
        .with_suggestion("use an RGB color such as `1F4E79`")),
    }
}

pub(super) fn format_error(
    error: litchi_xlsb::package::PackageError,
    format: &NativeFormat,
) -> Error {
    if let litchi_xlsb::package::PackageError::Refused(refusal) = &error
        && refusal.operation() == "set_format"
        && refusal.kind() == litchi_core::edit::RefusalKind::InvalidValue
    {
        let property = if format.diagonal_color.flatten().is_some() {
            "border.diagonal.color"
        } else if format.diagonal_up == Some(true) {
            "border.diagonalUp"
        } else if format.diagonal_down == Some(true) {
            "border.diagonalDown"
        } else {
            return super::native_error(error);
        };
        return invalid_cell_value(property, refusal.reason());
    }
    super::native_error(error)
}

pub(super) fn invalid_cell_value(property: &'static str, message: &'static str) -> Error {
    Error::new(Code::InvalidValue, message)
        .with_format(FileFormat::Xlsb)
        .with_property_wire(property)
}

fn native_scalar(value: Scalar<'_>) -> Result<NativeScalar> {
    match value {
        Scalar::Bool(value) => Ok(NativeScalar::Boolean(value)),
        Scalar::Text(value) => {
            validate_cell_text(value)?;
            Ok(NativeScalar::Text(value.to_owned()))
        },
        Scalar::Int(value) => {
            let number = value as f64;
            if !number.is_finite() || number as i128 != i128::from(value) {
                return Err(Error::new(
                    Code::InvalidValue,
                    "integer cell values must be exactly representable as XLSB numbers",
                )
                .with_format(FileFormat::Xlsb)
                .with_property_wire("value"));
            }
            Ok(NativeScalar::Number(number))
        },
        Scalar::Number(value) if value.is_normal() || value.to_bits() == 0 => {
            Ok(NativeScalar::Number(value))
        },
        Scalar::Number(_) => Err(Error::new(
            Code::InvalidValue,
            "cell numbers must be finite normalized values or positive zero",
        )
        .with_format(FileFormat::Xlsb)
        .with_property_wire("value")),
        _ => Err(Error::new(
            Code::InvalidValue,
            "XLSB cell values support only text, bool, integer and finite number scalars",
        )
        .with_format(FileFormat::Xlsb)
        .with_property_wire("value")),
    }
}

pub(super) fn validate_cell_text(value: &str) -> Result<()> {
    if value.encode_utf16().count() > 32_767 || !litchi_core::xml::is_xml_text(value) {
        return Err(Error::new(
            Code::InvalidValue,
            "cell text is outside the XLSB string domain",
        )
        .with_format(FileFormat::Xlsb)
        .with_property_wire("value"));
    }
    Ok(())
}

fn native_scalar_bytes(value: &NativeScalar) -> usize {
    match value {
        NativeScalar::Text(value) => value.len(),
        // The JSON text of the runs was counted with the property.
        _ => 8,
    }
}

pub(in crate::format::xlsb) fn duplicate_cell_property(property: &'static str) -> Error {
    Error::new(
        Code::InvalidArgument,
        "the same XLSB cell property was supplied more than once",
    )
    .with_format(FileFormat::Xlsb)
    .with_property_wire(property)
}

/// A refusal about a formula group belongs to the requested cell content.
/// The warning policy can still apply formatting to that same cell.
pub(super) fn assignment_error(error: litchi_xlsb::package::PackageError, key: &str) -> Error {
    if let litchi_xlsb::package::PackageError::GridDependency { reason, .. } = error {
        return Error::new(Code::UnsupportedProperty, String::from(reason))
            .with_format(FileFormat::Xlsb)
            .with_property_wire(key);
    }
    if let litchi_xlsb::package::PackageError::Refused(refusal) = &error
        && refusal.operation() == "edit_formula_group"
    {
        return Error::new(Code::UnsupportedProperty, refusal.reason())
            .with_format(FileFormat::Xlsb)
            .with_property_wire(key.to_owned());
    }
    if key.eq_ignore_ascii_case("formula") {
        caller_value_error(error, key)
    } else {
        super::value_error(error)
    }
}

/// Excel displays the two input addresses as TABLE(row, column). This
/// expression belongs to one output range, even for a single result.
pub(super) fn table_arguments(text: &str) -> Option<&str> {
    let text = text.strip_prefix('=').unwrap_or(text).trim();
    if !text.get(..5)?.eq_ignore_ascii_case("TABLE") {
        return None;
    }
    text[5..].trim_start().strip_prefix('(')
}

pub(super) fn table_inputs(arguments: &str) -> Result<[Option<super::Reference>; 2]> {
    let invalid = || {
        invalid_cell_value(
            "formula",
            "use TABLE(row input,column input) with local cell addresses and leave the unused input empty",
        )
    };
    let (row, column) = arguments
        .strip_suffix(')')
        .and_then(|s| s.split_once(','))
        .ok_or_else(invalid)?;
    let input = |s: &str| {
        if s.trim().is_empty() {
            return Ok(None);
        }
        let cell = litchi_sheet::Cell::from_a1(s.trim()).map_err(|_| invalid())?;
        super::Reference::new(cell.row().get(), cell.column().get())
            .map(Some)
            .map_err(super::native_error)
    };
    let inputs = [input(row)?, input(column)?];
    if inputs[0] == inputs[1] {
        return Err(invalid());
    }
    Ok(inputs)
}
