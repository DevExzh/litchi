//! Worksheet picture assignments in the same units as XLSX.

use super::{
    Arg, Code, Error, Operation, PictureKey, Props, Result, admit, error, features, native, sf,
};

type Fields = Vec<(PictureKey, &'static str, Arg)>;

pub(in crate::format::xls) fn replayable(props: &Props<'_>) -> bool {
    parse(Operation::Add, props, None).is_ok()
}

pub(super) fn parse(
    op: Operation,
    props: &Props<'_>,
    current: Option<&sf::PictureFormat>,
) -> Result<(Fields, sf::PictureFormat)> {
    let mut args = admit(&features::PICTURE_TABLE, op, props)?;
    let mut format = sf::PictureFormat::default();
    let composite = args.iter().any(|(key, ..)| *key == PictureKey::Crop);
    let mut first = None;
    for ((key, _, arg), (wire, _)) in args.iter().zip(props.iter()) {
        if !key.formatting() {
            continue;
        }
        let wire = wire.as_str();
        first.get_or_insert(wire);
        let raw = arg.text().unwrap_or_default();
        let s = raw.trim();
        let bad = || {
            error(Code::InvalidValue, "invalid picture formatting value").with_property_wire(wire)
        };
        let edge = |s: &str| {
            let s = s.trim();
            let decimal = s.strip_suffix('%').unwrap_or(s).trim();
            if decimal.contains(['e', 'E']) {
                return Err(bad());
            }
            let percent = decimal.parse::<f64>().map_err(|_| bad())?;
            let fixed = (percent * 65536.0 / 100.0).round();
            if !(f64::from(i32::MIN)..=f64::from(i32::MAX)).contains(&fixed) {
                return Err(bad());
            }
            Ok(Some(fixed as i32))
        };
        match key {
            PictureKey::Hyperlink => {
                format.hyperlink = Some(
                    if current.and_then(|f| f.hyperlink.as_deref()) == Some(&raw) {
                        raw
                    } else if raw.is_empty() || raw.eq_ignore_ascii_case("none") {
                        String::new()
                    } else {
                        sf::PictureFormat::validate_hyperlink(&raw)
                            .map_err(|e| native(e).with_property_wire(wire))?;
                        raw
                    },
                );
            },
            PictureKey::Crop if s.contains('=') => {
                for pair in s.split(',') {
                    let (k, v) = pair.split_once('=').ok_or_else(bad)?;
                    let i = ["l", "t", "r", "b"]
                        .iter()
                        .position(|e| k.trim().eq_ignore_ascii_case(e))
                        .ok_or_else(bad)?;
                    if format.crop[i].is_some() {
                        return Err(error(Code::InvalidValue, "a crop edge was assigned twice")
                            .with_property_wire(wire));
                    }
                    format.crop[i] = edge(v)?;
                }
            },
            PictureKey::Crop => {
                let mut parts = s.split(',');
                let l = edge(parts.next().ok_or_else(bad)?)?;
                format.crop = match (parts.next(), parts.next(), parts.next(), parts.next()) {
                    (None, None, None, None) => [l; 4],
                    (Some(h), None, None, None) => {
                        let h = edge(h)?;
                        [h, l, h, l]
                    },
                    (Some(t), Some(r), Some(b), None) => [l, edge(t)?, edge(r)?, edge(b)?],
                    _ => return Err(bad()),
                };
            },
            _ => {
                let value = edge(s)?;
                if composite {
                    return Err(error(
                        Code::UnsupportedProperty,
                        "use crop or individual edges separately",
                    )
                    .with_property_wire(wire));
                }
                format.crop[key.side().ok_or_else(bad)?] = value;
            },
        }
    }
    if let Some(wire) = first
        && matches!(op, Operation::Set)
        && args
            .iter()
            .any(|(k, ..)| matches!(k, PictureKey::Src | PictureKey::AnchorMode))
    {
        // An invalid crop is still an error, even when warning mode could
        // otherwise keep the source or anchor change.
        if let Some(previous) = current {
            format
                .validate_crop(previous)
                .map_err(|e| failure(props, e))?;
        }
        return Err(error(
            Code::UnsupportedProperty,
            "set picture formatting separately from src or anchorMode",
        )
        .with_property_wire(wire));
    }
    args.retain(|(key, ..)| !key.formatting());
    Ok((args, format))
}

// A target-specific refusal belongs to the first requested format key.
// Preserve its spelling so warning mode can remove just that assignment.
pub(super) fn failure(props: &Props<'_>, leaf: sf::edit::Error) -> Error {
    let reason = native(leaf);
    let invalid = reason.code() == Code::InvalidValue;
    let Some(key) = props.iter().find_map(|(key, _)| {
        let name = features::PICTURE_TABLE
            .resolve(key.as_str())
            .ok()?
            .1
            .spec
            .name;
        (name.starts_with("crop") || (!invalid && name == "hyperlink")).then_some(key.as_str())
    }) else {
        return reason;
    };
    if matches!(
        reason.code(),
        Code::UnsupportedType | Code::UnsupportedCapability | Code::DocumentProtected
    ) {
        return error(Code::UnsupportedProperty, reason.message()).with_property_wire(key);
    }
    reason.with_property_wire(key)
}

// Dump embeds a shared image at its first use. Later frames refer to the
// OfficeArt identifier the writer computed for those exact image bytes.
pub(super) fn content_id(src: &str) -> Result<Option<[u8; 16]>> {
    let Some(id) = src
        .strip_prefix("cid:")
        .and_then(|s| s.strip_suffix("@xls"))
    else {
        return Ok(None);
    };
    if id.len() == 32
        && let Ok(value) = u128::from_str_radix(id, 16)
    {
        return Ok(Some(value.to_be_bytes()));
    }
    Err(super::invalid("src", "invalid XLS picture content ID"))
}
