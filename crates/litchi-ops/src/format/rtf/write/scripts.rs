//! Validate script assignments before allocating font table slots.
use super::super::{
    scripts::{FONTS, KEYS, ROLES, START, THEMES},
    spec,
};
use super::{Resources, RunFormatPatch, RunTables, appearance, formatting};
use crate::{
    Code, Error, PropValue, Props, Result,
    value::{Scalar, ValueType},
};
use litchi_rtf::style::Property as P;

pub(super) fn index(name: &str) -> Option<usize> {
    if !name.contains('.') && !name.eq_ignore_ascii_case("kern") {
        return None;
    }
    spec::RUN_PROPS
        .get(START..)?
        .iter()
        .position(|p| super::name_eq(name, p.name))
}

pub(super) fn validate(props: &Props<'_>, active: u8) -> Result<()> {
    const PRIMARY: u32 = 1 << 16;
    // A selection can include low ANSI, high ANSI and double-byte
    // runs. A primary font collides with any of their selected slots.
    let active = u32::from(active.max(1));
    let mut seen = 0u32;
    if props.len() < 2 {
        return Ok(());
    }
    for (key, _) in props.iter() {
        let name = key.as_str();
        let mask = if name.eq_ignore_ascii_case("font") {
            PRIMARY
        } else if let Some(i) = index(name) {
            match i {
                0 => 3,
                1..=4 => 1 << (i - 1),
                12..=15 => 1 << (i - 12),
                _ => 1 << i,
            }
        } else {
            continue;
        };
        if seen & mask != 0 && mask != PRIMARY
            || (seen | mask) & PRIMARY != 0 && (seen | mask) & active != 0
        {
            return Err(appearance::unsupported(
                name,
                "multiple assignments to the same RTF script property",
            ));
        }
        seen |= mask;
    }
    Ok(())
}

// Changing the selected font can change the character set used to
// decode existing bytes. Retry without that font before dropping any
// independent size, language or emphasis requested in the same item.
pub(super) fn key<'a>(props: &'a Props<'_>, active: u8) -> Option<&'a str> {
    let mut script = None;
    let mut font = None;
    for (k, _) in props.iter() {
        let name = k.as_str();
        if name.eq_ignore_ascii_case("font") {
            return Some(name);
        }
        let Some(i) = index(name) else {
            continue;
        };
        let selected = match i {
            0 => 3,
            1..=4 => 1 << (i - 1),
            12..=15 => 1 << (i - 12),
            _ => {
                script.get_or_insert(name);
                continue;
            },
        };
        if selected & active != 0 {
            return Some(name);
        }
        font.get_or_insert(name);
    }
    font.or(script)
}

pub(super) fn refusal(props: &Props<'_>, error: Error) -> Error {
    named_refusal(key(props, 0), error)
}

pub(super) fn named_refusal(key: Option<&str>, error: Error) -> Error {
    let Some(key) = key else {
        return error;
    };
    match error.code() {
        Code::DocumentProtected => error.with_property_wire(key),
        Code::UnsupportedCapability | Code::UnsupportedProperty => {
            Error::new(Code::UnsupportedProperty, error.message().to_owned())
                .with_property_wire(key)
                .with_format(litchi_core::FileFormat::Rtf)
        },
        _ => error,
    }
}

fn invalid() -> Error {
    Error::new(Code::InvalidValue, "invalid RTF script property value")
}

fn language(tag: &str, wire: &str) -> Result<u16> {
    if tag.is_empty() || tag.bytes().all(|b| b.is_ascii_digit()) {
        return tag.parse().map_err(|_| invalid());
    }
    if !tag.as_bytes().first().is_some_and(u8::is_ascii_alphabetic)
        || !tag
            .bytes()
            .all(|c| c.is_ascii_alphanumeric() || matches!(c, b'-' | b'_'))
    {
        return Err(invalid());
    }
    litchi_core::language::language_id(tag)
        .filter(|&n| {
            !tag.contains(['-', '_'])
                || litchi_core::language::language_tag(n)
                    .is_some_and(|t| t.eq_ignore_ascii_case(tag))
        })
        .ok_or_else(|| {
            appearance::unsupported(
                wire,
                "no matching Windows language identifier for this RTF language",
            )
        })
}

pub(super) fn set(
    mut patch: RunFormatPatch,
    current: Resources<'_>,
    wire: &str,
    value: &PropValue<'_>,
    tables: &mut RunTables,
    i: usize,
) -> Result<RunFormatPatch> {
    let text = || {
        value
            .as_text()
            .filter(|v| !v.is_empty())
            .ok_or_else(invalid)
    };
    match i {
        0..=4 => {
            let name = text()?;
            let slots = match i {
                0 => 0..2,
                _ => i - 1..i,
            };
            for n in slots {
                if current.scripts[n] != Some(name) {
                    patch = tables
                        .script_font(patch, FONTS[n], name)
                        .map_err(|e| appearance::refusal(e, wire))?;
                }
            }
        },
        5 => {
            patch = patch
                .with_script_value(P::ComplexSize, formatting::run_size(value)?.get())
                .ok_or_else(invalid)?
        },
        6 | 7 => {
            let b = formatting::run_bool(value, spec::RUN_PROPS[START + i].name)?;
            patch = patch.with_associated((i == 6).then_some(b), (i == 7).then_some(b));
        },
        8 => {
            let n = value.with_coerced(ValueType::Int, |v| match v {
                Some(Scalar::Int(n)) => u16::try_from(n).map_err(|_| invalid()),
                _ => Err(invalid()),
            })?;
            patch = patch.with_script_value(P::Kerning, n).ok_or_else(invalid)?;
        },
        9..=11 => {
            patch = patch
                .with_script_value(KEYS[i - 5], language(text()?, wire)?)
                .ok_or_else(invalid)?
        },
        12..=15 => {
            let name = text()?;
            let role = THEMES
                .iter()
                .position(|t| t.eq_ignore_ascii_case(name))
                .ok_or_else(invalid)?;
            if current.themes[i - 12] == Some(ROLES[role]) {
                return Ok(patch);
            }
            patch = tables
                .theme_font(patch, FONTS[i - 12], ROLES[role])
                .map_err(|e| appearance::refusal(e, wire))?;
        },
        _ => return Err(invalid()),
    }
    Ok(patch)
}

pub(super) fn same_themes(
    package: &litchi_rtf::Package,
    position: litchi_core::Position,
    props: &Props<'_>,
) -> bool {
    !props.is_empty()
        && props.iter().all(|(name, value)| {
            let Some(i @ 12..=15) = index(name.as_str()) else {
                return false;
            };
            let key = FONTS[i - 12];
            let current = package
                .style_property_source(position, key)
                .and_then(|s| package.body().style_format(s).script_font(key)?.theme());
            current.is_some_and(|role| {
                value
                    .as_text()
                    .is_some_and(|v| THEMES[role as usize].eq_ignore_ascii_case(v))
            })
        })
}
