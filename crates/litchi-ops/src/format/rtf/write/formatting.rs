//! Parse native RTF run and paragraph formatting assignments.

use super::super::spec;
use super::{ParagraphLayoutPatch, Rtf, RunFormatPatch, RunTables, marks};
use crate::error::{Code, Error, Result};
use crate::props::{PropValue, Props};
use crate::value::{LengthSpec, Scalar, ValueType};
use litchi_core::FileFormat;
use litchi_rtf::{Alignment, UnderlineStyle};
use std::num::NonZeroU16;

pub(super) fn run_text<'a>(props: &'a Props<'_>) -> Result<Option<&'a str>> {
    let mut text = None;
    for (key, value) in props.iter() {
        if key.eq_ignore_ascii_case("text") {
            text = Some(value.as_text().ok_or_else(|| {
                Error::new(Code::InvalidValue, "RTF run text requires a text value")
                    .with_property_wire("text")
                    .with_format(FileFormat::Rtf)
            })?);
        }
    }
    Ok(text)
}

pub(super) static TABLE_KEYS: [&str; 5] = ["font", "color", "highlight", "underline.color", "fill"];

// Resolve only the final assignment of each resource. An earlier value could
// otherwise allocate an unused slot or hide an exact no-op on the source.
fn assignments<'a, 'v>(
    props: &'a Props<'v>,
) -> impl Iterator<Item = (&'a crate::Key<'v>, &'a PropValue<'v>)> {
    let mut seen = 0u8;
    props.iter().filter_map(move |(key, value)| {
        let Some(index) = TABLE_KEYS
            .iter()
            .position(|name| super::name_eq(key.as_str(), name))
        else {
            return Some((key, value));
        };
        let bit = 1 << index;
        if seen & bit != 0 {
            return None;
        }
        seen |= bit;
        Some((key, props.get(crate::Key::wire(key.as_str()))?))
    })
}

// A selection can already use a value through several different table slots.
#[derive(Clone, Copy, Default)]
pub(super) struct Resources<'a> {
    pub(super) scripts: [Option<&'a str>; 4],
    pub(super) active: u8,
    pub(super) themes: [Option<litchi_rtf::font::Theme>; 4],
    pub(super) font: Option<&'a str>,
    pub(super) color: Option<litchi_rtf::color::Value>,
    pub(super) highlight: Option<litchi_rtf::color::Value>,
    pub(super) underline: Option<litchi_rtf::color::Value>,
    pub(super) fill: Option<litchi_rtf::color::Value>,
}

impl<'a> Resources<'a> {
    pub(super) fn of(file: &'a Rtf, current: RunFormatPatch) -> Self {
        let source = &file.0.package;
        let fonts = super::super::scripts::FONTS.map(|key| current.script_font(source, key));
        Self {
            active: 1 << current.primary_repertoire() as u8,
            scripts: fonts.map(|font| font.map(|f| f.name())),
            themes: fonts.map(|font| font.and_then(|f| f.theme())),
            font: current.font_name(source),
            color: current.foreground(source),
            highlight: current.highlight(source),
            underline: current.underline_paint(source),
            fill: current.fill(source),
        }
    }

    pub(super) fn common(self, other: Self) -> Self {
        Self {
            active: self.active | other.active,
            themes: std::array::from_fn(|i| {
                self.themes[i].filter(|_| self.themes[i] == other.themes[i])
            }),
            scripts: std::array::from_fn(|i| {
                self.scripts[i].filter(|_| self.scripts[i] == other.scripts[i])
            }),
            font: self.font.filter(|_| self.font == other.font),
            color: self.color.filter(|_| self.color == other.color),
            highlight: self.highlight.filter(|_| self.highlight == other.highlight),
            underline: self.underline.filter(|_| self.underline == other.underline),
            fill: self.fill.filter(|_| self.fill == other.fill),
        }
    }
}

pub(super) fn run_format_patch(
    file: &Rtf,
    props: &Props<'_>,
    current: Resources<'_>,
    tables: &mut RunTables,
) -> Result<RunFormatPatch> {
    if props.is_empty() {
        return Ok(RunFormatPatch::new());
    }
    super::scripts::validate(props, current.active)?;
    let mut patch = RunFormatPatch::new();
    let mut current = current;
    for (key, value) in props
        .iter()
        .filter(|(k, _)| k.as_str().eq_ignore_ascii_case("rStyle"))
    {
        let name = value.as_text().ok_or_else(|| {
            Error::new(Code::InvalidValue, "expected an RTF character style name")
                .with_property_wire(key.as_str())
        })?;
        if !patch.is_empty() {
            return Err(super::appearance::unsupported(
                key.as_str(),
                "supply rStyle only once",
            ));
        }
        patch = RunFormatPatch::character_style(file.package(), name)
            .map_err(|e| super::scripts::named_refusal(Some(key.as_str()), Error::from(e)))?;
        current = Resources::default();
    }
    for (key, value) in assignments(props) {
        let name = key.as_str();
        if name.eq_ignore_ascii_case("text") || name.eq_ignore_ascii_case("rStyle") {
            continue;
        }
        patch = run_property(file, patch, current, name, value, tables)?;
    }
    Ok(patch)
}

pub(super) fn run_property(
    file: &Rtf,
    patch: RunFormatPatch,
    current: Resources<'_>,
    name: &str,
    value: &PropValue<'_>,
    tables: &mut RunTables,
) -> Result<RunFormatPatch> {
    use litchi_rtf::edit::Script;
    let unsupported = || {
        Error::new(
            Code::UnsupportedProperty,
            "the requested RTF run property is not writable",
        )
        .with_property_wire(name.to_owned())
        .with_format(FileFormat::Rtf)
    };
    let (index, spec) = spec::RUN_PROPS
        .iter()
        .enumerate()
        .find(|(_, p)| p.access.add && p.name.eq_ignore_ascii_case(name))
        .ok_or_else(unsupported)?;
    let flag = || run_bool(value, spec.name);
    let source = &file.0.package;
    Ok(match index {
        1 => {
            let name = value.as_text().ok_or_else(|| {
                Error::new(Code::InvalidValue, "expected an RTF font name")
                    .with_property_wire(spec.name)
                    .with_format(FileFormat::Rtf)
            })?;
            // The existing slot disambiguates equal names without retargeting the run.
            if current.font == Some(name) && patch.font_name(source).is_none() {
                return Ok(patch);
            }
            tables
                .font(patch, name)
                .map_err(|e| Error::from(e).with_property_wire(spec.name))?
        },
        5 | 18..=20 => value
            .with_coerced(spec.ty, |v| {
                use crate::value::{Base, Color};
                use litchi_rtf::color::{Color as Rgb, Value};
                let Some(Scalar::Color(color)) = v else {
                    return Err(Error::new(Code::InvalidValue, "expected an RTF color"));
                };
                let paint = match color.base() {
                    Base::Auto if color == Color::AUTO => Value::Automatic,
                    Base::Rgb(c) if color == Color::rgb(c.red(), c.green(), c.blue()) => {
                        Value::Rgb(Rgb::new(c.red(), c.green(), c.blue()))
                    },
                    _ => {
                        return Err(Error::new(
                            Code::UnsupportedCapability,
                            "RTF requires automatic or opaque RGB color",
                        ));
                    },
                };
                let already = match index {
                    5 => current.color == Some(paint) && patch.foreground(source).is_none(),
                    18 => current.highlight == Some(paint) && patch.highlight(source).is_none(),
                    19 => current.underline == Some(paint),
                    _ => current.fill == Some(paint),
                };
                if already {
                    return Ok(patch);
                }
                match index {
                    5 => tables.foreground(patch, paint),
                    18 => tables.highlight(patch, paint),
                    19 => tables.underline(patch, paint),
                    _ => tables.fill(patch, paint),
                }
                .map_err(Error::from)
            })
            .map_err(|e| e.with_format(FileFormat::Rtf).with_property_wire(spec.name))?,
        2 => patch.with_size(run_size(value)?),
        3 => patch.with_bold(flag()?),
        4 => patch.with_italic(flag()?),
        6 => patch.with_underline(run_underline(value)?),
        7 => patch.with_strike(flag()?),
        8 => patch.with_double_strike(flag()?),
        9 => patch.with_hidden(flag()?),
        10 => patch.with_all_caps(flag()?),
        11 => patch.with_small_caps(flag()?),
        12 => patch.with_outline(flag()?),
        14..=16 => {
            let script = match index {
                14 => {
                    if flag()? {
                        Script::Super
                    } else {
                        Script::ClearSuper
                    }
                },
                15 => {
                    if flag()? {
                        Script::Sub
                    } else {
                        Script::ClearSub
                    }
                },
                _ => value
                    .with_coerced(spec.ty, |v| match v {
                        Some(Scalar::Token("superscript")) => Ok(Script::Super),
                        Some(Scalar::Token("subscript")) => Ok(Script::Sub),
                        Some(Scalar::Token("baseline")) => Ok(Script::Normal),
                        _ => Err(Error::new(
                            Code::InvalidValue,
                            "expected an RTF script placement",
                        )),
                    })
                    .map_err(|e| e.with_format(FileFormat::Rtf).with_property_wire(spec.name))?,
            };
            if let Some(prior) = patch.script() {
                if prior.resolve(script) != script.resolve(prior) {
                    return Err(Error::new(
                        Code::InvalidValue,
                        "conflicting RTF script placements",
                    )
                    .with_format(FileFormat::Rtf)
                    .with_property_wire(spec.name));
                }
                patch.with_script(prior.resolve(script))
            } else {
                patch.with_script(script)
            }
        },
        17 => {
            let twips = length_twips(value, spec.name, spec.ty, "run character spacing")?;
            let spacing = i16::try_from(twips)
                .ok()
                .filter(|n| n.unsigned_abs() <= 31_680)
                .ok_or_else(|| {
                    Error::new(
                        Code::InvalidValue,
                        "RTF run character spacing exceeds the supported range",
                    )
                    .with_format(FileFormat::Rtf)
                    .with_property_wire(spec.name)
                })?;
            patch.with_expansion(litchi_rtf::text::Expansion::Twips(spacing))
        },
        21 => patch.with_shadow(flag()?),
        22 => patch.with_emboss(flag()?),
        23 => patch.with_imprint(flag()?),
        24 => patch.with_no_proof(flag()?),
        25 => patch.with_rtl(flag()?),
        26.. => super::scripts::set(
            patch,
            current,
            name,
            value,
            tables,
            index - super::super::scripts::START,
        )
        .map_err(|e| e.with_property_wire(name).with_format(FileFormat::Rtf))?,
        _ => return Err(unsupported()),
    })
}

pub(super) fn run_bool(value: &PropValue<'_>, key: &'static str) -> Result<bool> {
    value
        .with_coerced(ValueType::Bool, |value| {
            let Some(Scalar::Bool(value)) = value else {
                return Err(Error::new(
                    Code::InvalidValue,
                    "RTF run character formatting requires a boolean value",
                )
                .with_property_wire(key)
                .with_format(FileFormat::Rtf));
            };
            Ok(value)
        })
        .map_err(|error| error.with_property_wire(key).with_format(FileFormat::Rtf))
}

pub(super) fn run_size(value: &PropValue<'_>) -> Result<NonZeroU16> {
    value
        .with_coerced(ValueType::Length(LengthSpec::FONT_SIZE), |value| {
            let Some(Scalar::Length(value)) = value else {
                return Err(Error::new(
                    Code::InvalidValue,
                    "RTF run size requires a font-size length",
                )
                .with_property_wire("size")
                .with_format(FileFormat::Rtf));
            };
            let emu = value.emu();
            if emu <= 0 || emu % 6_350 != 0 {
                return Err(Error::new(
                    Code::InvalidValue,
                    "RTF run size must be a positive whole half-point",
                )
                .with_property_wire("size")
                .with_format(FileFormat::Rtf));
            }
            let half_points = emu / 6_350;
            let half_points = u16::try_from(half_points).map_err(|_| {
                Error::new(
                    Code::InvalidValue,
                    "RTF run size is outside the native half-point range",
                )
                .with_property_wire("size")
                .with_format(FileFormat::Rtf)
            })?;
            NonZeroU16::new(half_points).ok_or_else(|| {
                Error::new(Code::InvalidValue, "RTF run size must be positive")
                    .with_property_wire("size")
                    .with_format(FileFormat::Rtf)
            })
        })
        .map_err(|error| {
            error
                .with_property_wire("size")
                .with_format(FileFormat::Rtf)
        })
}

fn run_underline(value: &PropValue<'_>) -> Result<UnderlineStyle> {
    value
        .with_coerced(ValueType::Token(&spec::RUN_UNDERLINE), |value| {
            let Some(Scalar::Token(value)) = value else {
                return Err(Error::new(
                    Code::InvalidValue,
                    "RTF run underline requires a known underline token",
                )
                .with_property_wire("underline")
                .with_format(FileFormat::Rtf));
            };
            let underline = match value {
                "none" => UnderlineStyle::None,
                "single" => UnderlineStyle::Single,
                "double" => UnderlineStyle::Double,
                "dotted" => UnderlineStyle::Dotted,
                "dashed" => UnderlineStyle::Dashed,
                "dashDot" => UnderlineStyle::DashDot,
                "dashDotDot" => UnderlineStyle::DashDotDot,
                "words" => UnderlineStyle::Words,
                "thick" => UnderlineStyle::Thick,
                "wave" => UnderlineStyle::Wave,
                "hairline" => UnderlineStyle::Hairline,
                "thickDotted" => UnderlineStyle::ThickDotted,
                "thickDashed" => UnderlineStyle::ThickDashed,
                "thickDashDot" => UnderlineStyle::ThickDashDot,
                "thickDashDotDot" => UnderlineStyle::ThickDashDotDot,
                "thickLongDash" => UnderlineStyle::ThickLongDash,
                "longDash" => UnderlineStyle::LongDash,
                "heavyWave" => UnderlineStyle::HeavyWave,
                "doubleWave" => UnderlineStyle::DoubleWave,
                _ => {
                    return Err(Error::new(
                        Code::InvalidValue,
                        "RTF run underline token is not supported",
                    )
                    .with_property_wire("underline")
                    .with_format(FileFormat::Rtf));
                },
            };
            Ok(underline)
        })
        .map_err(|error| {
            error
                .with_property_wire("underline")
                .with_format(FileFormat::Rtf)
        })
}

pub(super) struct ParagraphProperties<'a> {
    pub(super) text: Option<&'a str>,
    pub(super) alignment: Option<Alignment>,
    pub(super) layout: Option<ParagraphLayoutPatch>,
    pub(super) pagination: Option<&'a str>,
    pub(super) appearance: Vec<(usize, &'a str, &'a PropValue<'a>)>,
}

pub(super) fn text_key<'a>(props: &'a Props<'_>) -> Option<&'a str> {
    props
        .iter()
        .map(|(k, _)| k.as_str())
        .find(|name| matches!(super::appearance::field(name), Some((0, _))))
}

pub(super) fn paragraph_properties<'a>(props: &'a Props<'_>) -> Result<ParagraphProperties<'a>> {
    paragraph_fields(props, None)
}

pub(super) fn paragraph_fields<'a>(
    props: &'a Props<'_>,
    mut initial: Option<(&Rtf, &mut RunFormatPatch, &mut RunTables)>,
) -> Result<ParagraphProperties<'a>> {
    // Resolve each spelling once. Keep last-assignment semantics for
    // existing layout keys and preserve the order of color allocations.
    let mut values = [None; 19];
    let mut layout = ParagraphLayoutPatch::new();
    let mut has_layout = false;
    let mut pagination = None;
    let mut rtl = None;
    let mut appearance = Vec::new();
    if initial.is_some() {
        super::scripts::validate(props, 0)?;
    }
    let mut seen = 0u128;
    let mut repeated = None;
    const _: () = assert!(spec::PARAGRAPH_PROPS.len() <= 128);
    for (key, value) in props.iter() {
        if let Some((index, spec)) = super::appearance::field(key.as_str()) {
            let bit = 1u128 << index;
            let duplicate = seen & bit != 0;
            if duplicate {
                repeated = Some(key.as_str());
                if initial.is_some() && index == 0 {
                    return Err(Error::new(
                        Code::InvalidValue,
                        "RTF paragraph additions accept one text assignment",
                    )
                    .with_property_wire("text")
                    .with_format(FileFormat::Rtf));
                }
            }
            if duplicate && index == 0 {
                return Err(super::appearance::unsupported(
                    key.as_str(),
                    "assign RTF paragraph text only once",
                ));
            }
            if matches!(index, 7..=9 | 14) {
                if duplicate {
                    return Err(super::appearance::unsupported(
                        key.as_str(),
                        "the RTF pagination property was assigned twice",
                    ));
                }
                pagination.get_or_insert(key.as_str());
                let on = paragraph_bool(value, key.as_str())?;
                layout = match index {
                    7 => layout.with_keep_with_next(on),
                    8 => layout.with_keep_together(on),
                    9 => layout.with_page_break_before(on),
                    _ => layout.with_widow_control(on),
                };
                has_layout = true;
                seen |= bit;
                continue;
            }
            seen |= bit;
            if spec.access.set {
                if matches!(index, 10..=12 | 19..=32) {
                    if !duplicate {
                        appearance.push((index, key.as_str(), value));
                    }
                } else if let Some(slot) = values.get_mut(index) {
                    *slot = Some(value);
                }
                continue;
            }
            if let Some((file, run, tables)) = initial.as_mut()
                && spec.access.add
            {
                if spec.name == "rtl" {
                    if duplicate {
                        return Err(super::appearance::unsupported(
                            key.as_str(),
                            "the initial run direction was assigned twice",
                        ));
                    }
                    rtl = Some(key.as_str());
                    **run = run.with_rtl(paragraph_bool(value, key.as_str())?);
                    continue;
                }
                let value = if TABLE_KEYS.contains(&spec.name) {
                    if duplicate {
                        continue;
                    }
                    props.get(crate::Key::wire(spec.name)).unwrap_or(value)
                } else {
                    value
                };
                **run = run_property(
                    file,
                    **run,
                    Resources::default(),
                    key.as_str(),
                    value,
                    tables,
                )?;
                continue;
            }
        }
        return Err(Error::new(
            Code::UnsupportedProperty,
            "the requested RTF paragraph property is not writable",
        )
        .with_property_wire(key.as_str().to_owned())
        .with_format(FileFormat::Rtf));
    }

    if !appearance.is_empty()
        && let Some(name) = repeated
    {
        return Err(super::appearance::unsupported(
            name,
            "this RTF paragraph property is already set by another name in the same command",
        ));
    }
    let text = values[0].map(|value| {
        value.as_text().ok_or_else(|| {
            Error::new(
                Code::InvalidValue,
                "RTF paragraph text requires a text property value",
            )
            .with_property_wire("text")
            .with_format(FileFormat::Rtf)
        })
    });
    let text = text.transpose()?;
    if let Some(key) = rtl
        && text.is_none_or(str::is_empty)
    {
        return Err(super::appearance::unsupported(
            key,
            "rtl needs initial text in the new RTF paragraph",
        ));
    }
    if initial.is_some() && (props.is_empty() || (props.len() == 1 && text.is_some())) {
        return Ok(ParagraphProperties {
            text,
            alignment: None,
            layout: None,
            pagination,
            appearance,
        });
    }
    let alignment = values[1].map(|value| paragraph_alignment(value));
    let alignment = alignment.transpose()?;

    if let Some(value) = values[2] {
        layout = layout.with_space_before(paragraph_twips(value, "spaceBefore", true)?);
        has_layout = true;
    }
    if let Some(value) = values[3] {
        layout = layout.with_space_after(paragraph_twips(value, "spaceAfter", true)?);
        has_layout = true;
    }
    if let Some(value) = values[4] {
        layout = layout.with_left_indent(paragraph_twips(value, "indent", false)?);
        has_layout = true;
    }
    if let Some(value) = values[5] {
        layout = layout.with_right_indent(paragraph_twips(value, "rightIndent", false)?);
        has_layout = true;
    }
    if let Some(value) = values[6] {
        layout = layout.with_first_line_indent(paragraph_twips(value, "firstLineIndent", false)?);
        has_layout = true;
    }
    if let Some(value) = values[15] {
        if values[6].is_some() {
            return Err(Error::new(
                Code::InvalidValue,
                "firstLineIndent and hangingIndent set the same RTF indent",
            )
            .with_property_wire("hangingIndent"));
        }
        let twips = paragraph_twips(value, "hangingIndent", true)?;
        layout = if twips == 0 {
            layout.clear_hanging_indent()
        } else {
            layout.with_first_line_indent(-twips)
        };
        has_layout = true;
    }
    if let Some(value) = values[13] {
        let level = marks::integer(spec::PARAGRAPH_PROPS, "outlineLvl", value)?;
        if !(0..=9).contains(&level) {
            return Err(Error::new(
                Code::InvalidValue,
                "RTF outline levels range from 0 through 9",
            )
            .with_property_wire("outlineLvl"));
        }
        layout = layout.with_outline_level(level as u8);
        has_layout = true;
    }
    if let Some(value) = values[16] {
        layout = layout.with_automatic_before(paragraph_bool(value, "spaceBeforeAuto")?);
        has_layout = true;
    }
    if let Some(value) = values[17] {
        layout = layout.with_automatic_after(paragraph_bool(value, "spaceAfterAuto")?);
        has_layout = true;
    }
    if let Some(value) = values[18] {
        layout = layout.with_contextual_spacing(paragraph_bool(value, "contextualSpacing")?);
        has_layout = true;
    }

    if initial.is_none()
        && text.is_none()
        && alignment.is_none()
        && !has_layout
        && appearance.is_empty()
    {
        return Err(Error::new(
            Code::UnsupportedCapability,
            "RTF paragraph writes require a `text`, `align`, or layout property",
        )
        .with_format(FileFormat::Rtf));
    }
    Ok(ParagraphProperties {
        text,
        alignment,
        layout: has_layout.then_some(layout),
        pagination,
        appearance,
    })
}

fn paragraph_twips(value: &PropValue<'_>, key: &'static str, nonnegative: bool) -> Result<i32> {
    let ty = if nonnegative {
        ValueType::Length(spec::SPACING)
    } else {
        ValueType::Length(spec::SIGNED_POINTS)
    };
    length_twips(value, key, ty, "paragraph layout")
}

fn length_twips(
    value: &PropValue<'_>,
    key: &'static str,
    ty: ValueType,
    context: &'static str,
) -> Result<i32> {
    value
        .with_coerced(ty, |value| {
            let Some(Scalar::Length(value)) = value else {
                return Err(Error::new(
                    Code::InvalidValue,
                    format!("RTF {context} requires a length value"),
                )
                .with_property_wire(key)
                .with_format(FileFormat::Rtf));
            };
            let Some(twips) = value.checked_twips() else {
                return Err(Error::new(
                    Code::InvalidValue,
                    format!("RTF {context} length is outside the native twip range"),
                )
                .with_property_wire(key)
                .with_format(FileFormat::Rtf));
            };
            Ok(twips)
        })
        .map_err(|error| error.with_property_wire(key).with_format(FileFormat::Rtf))
}

fn paragraph_bool(value: &PropValue<'_>, key: &str) -> Result<bool> {
    value
        .with_coerced(ValueType::Bool, |value| {
            let Some(Scalar::Bool(value)) = value else {
                return Err(Error::new(
                    Code::InvalidValue,
                    "RTF paragraph layout requires a boolean value",
                )
                .with_property_wire(key)
                .with_format(FileFormat::Rtf));
            };
            Ok(value)
        })
        .map_err(|error| error.with_property_wire(key).with_format(FileFormat::Rtf))
}

fn paragraph_alignment(value: &PropValue<'_>) -> Result<Alignment> {
    value
        .with_coerced(ValueType::Token(&spec::ALIGNMENT), |value| {
            let Some(Scalar::Token(value)) = value else {
                return Err(Error::new(
                    Code::InvalidValue,
                    "RTF paragraph alignment requires a token value",
                )
                .with_property_wire("align")
                .with_format(FileFormat::Rtf));
            };
            match value {
                "left" => Ok(Alignment::Left),
                "right" => Ok(Alignment::Right),
                "center" => Ok(Alignment::Center),
                "justify" => Ok(Alignment::Justify),
                _ => Err(Error::new(
                    Code::InvalidValue,
                    "RTF paragraph alignment has an unknown token",
                )
                .with_property_wire("align")
                .with_format(FileFormat::Rtf)),
            }
        })
        .map_err(|error| {
            error
                .with_property_wire("align")
                .with_format(FileFormat::Rtf)
        })
}
