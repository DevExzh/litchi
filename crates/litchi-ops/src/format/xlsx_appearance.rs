//! Admission shared by Excel worksheet shapes and pictures.

use crate::error::{Code, Error, Result};
use crate::props::Props;
use crate::registry::{Operation, Table};
use crate::transaction::{LimitKind, SemanticLimits};
use crate::value::{Base, Scalar};
use litchi_core::FileFormat;
use litchi_sheet::drawing::{Appearance, Outline};

/// Count each assignment once, using the same canonical spelling as coercion.
/// Text is already available without a formatting allocation.
pub(crate) fn check_staged(
    props: &Props<'_>,
    overhead: usize,
    limits: &SemanticLimits,
    format: FileFormat,
) -> Result<()> {
    let observed = props.iter().fold(overhead, |sum, (_, value)| {
        sum.saturating_add(
            value
                .as_text()
                .map_or_else(|| value.to_string().len(), str::len),
        )
    });
    if observed > limits.max_staged_bytes() {
        return Err(Error::from(crate::transaction::Error::Limit {
            kind: LimitKind::StagedBytes,
            observed,
            maximum: limits.max_staged_bytes(),
        })
        .with_format(format));
    }
    Ok(())
}

fn invalid() -> Error {
    Error::new(Code::InvalidValue, "invalid worksheet drawing property")
}

fn rgb(value: &str) -> Result<[u8; 3]> {
    let digits = value.strip_prefix('#').unwrap_or(value);
    if digits.len() != 6 || !digits.bytes().all(|v| v.is_ascii_hexdigit()) {
        return Err(invalid());
    }
    let [_, r, g, b] = u32::from_str_radix(digits, 16)
        .map_err(|_| invalid())?
        .to_be_bytes();
    Ok([r, g, b])
}

fn points(raw: &str) -> Result<i64> {
    let value = raw.strip_suffix("pt").unwrap_or(raw);
    let (whole, fraction) = value.split_once('.').unwrap_or((value, ""));
    if whole.is_empty()
        || value.ends_with('.')
        || fraction.len() > 4
        || !whole
            .bytes()
            .chain(fraction.bytes())
            .all(|v| v.is_ascii_digit())
    {
        return Err(invalid());
    }
    let number = whole.parse::<u32>().map_err(|_| invalid())?;
    let fractional = format!("{fraction:0<4}")
        .parse::<u32>()
        .map_err(|_| invalid())?;
    let scaled = i64::from(number) * 12700 + (i64::from(fractional) * 12700 + 5000) / 10000;
    (scaled <= 51_206_400).then_some(scaled).ok_or_else(invalid)
}

fn admit(style: &mut Appearance, key: &str, scalar: Scalar<'_>) -> Result<()> {
    match (key, scalar) {
        ("anchorMode", Scalar::Text(v @ ("oneCell" | "twoCell" | "absolute"))) => {
            style.anchor_mode = Some(v.to_owned())
        },
        ("title", Scalar::Text(v)) => style.title = Some(v.to_owned()),
        ("text", Scalar::Text(v)) => style.text = Some(v.to_owned()),
        ("geometry", Scalar::Text(v)) => style.geometry = Some(v.to_owned()),
        ("fill", Scalar::Text(v)) => style.fill = Some((v != "none").then(|| rgb(v)).transpose()?),
        ("line", Scalar::Text("none")) => style.line = Some(None),
        ("line", Scalar::Text(v)) => {
            let (hex, width) = match v.split_once(':') {
                Some((h, w)) => (h, Some(points(w)?)),
                None => (v, None),
            };
            if width.is_some_and(|w| w > 20_116_800) {
                return Err(invalid());
            }
            style.line = Some(Some(Outline {
                rgb: rgb(hex)?,
                width,
            }));
        },
        ("color", Scalar::Color(v)) => {
            let Base::Rgb(value) = v.base() else {
                return Err(invalid());
            };
            if !v.transforms().is_empty() || value.alpha() != 255 {
                return Err(invalid());
            }
            style.color = Some([value.red(), value.green(), value.blue()]);
        },
        ("font", Scalar::Text(v)) if !v.trim().is_empty() => style.font = Some(v.to_owned()),
        ("size", Scalar::Length(v)) => {
            let emu = v.emu();
            if emu % 127 != 0 || !(12_700..=50_800_000).contains(&emu) {
                return Err(invalid());
            }
            style.size = Some(u32::try_from(emu / 127).map_err(|_| invalid())?);
        },
        ("bold", Scalar::Bool(v)) => style.bold = Some(v),
        ("italic", Scalar::Bool(v)) => style.italic = Some(v),
        ("underline", Scalar::Text(v @ ("none" | "single" | "double"))) => {
            style.underline = Some(v.to_owned())
        },
        ("align", Scalar::Text(v @ ("left" | "center" | "right" | "justify"))) => {
            style.align = Some(v.to_owned())
        },
        ("valign", Scalar::Text(v @ ("top" | "middle" | "bottom"))) => {
            style.valign = Some(v.to_owned())
        },
        ("margin", Scalar::Text(v)) => {
            let sides: Vec<_> = v.split(',').take(5).map(points).collect::<Result<_>>()?;
            style.margin = Some(match sides.as_slice() {
                [all] => [*all; 4],
                [l, t, r, b] => [*l, *t, *r, *b],
                _ => return Err(invalid()),
            });
        },
        _ => return Err(invalid()),
    }
    Ok(())
}

pub(crate) fn take<S: Copy, const N: usize, const A: usize>(
    props: &Props<'_>,
    table: &Table<S, N, A>,
    picture: bool,
    format: FileFormat,
    limits: &SemanticLimits,
) -> Result<Option<Appearance>> {
    let mut style = Appearance::default();
    let mut count = 0;
    let mut seen = [false; N];
    for (k, value) in props.iter() {
        let Some((i, entry)) = table.lookup(k.as_str()) else {
            continue;
        };
        let name = entry.spec.name;
        if !(if picture {
            matches!(name, "title" | "anchorMode")
        } else {
            matches!(
                name,
                "text"
                    | "geometry"
                    | "fill"
                    | "line"
                    | "font"
                    | "size"
                    | "bold"
                    | "italic"
                    | "underline"
                    | "color"
                    | "align"
                    | "valign"
                    | "margin"
            )
        }) {
            continue;
        }
        if std::mem::replace(&mut seen[i], true) {
            return Err(
                Error::new(Code::InvalidArgument, "duplicate drawing property")
                    .with_property_wire(name)
                    .with_format(format),
            );
        }
        if count == 0 {
            check_staged(props, size_of::<Appearance>(), limits, format)?;
        }
        count += 1;
        entry
            .prepare(Operation::Set, value, |_, scalar| {
                if let Some(raw) = value.as_text() {
                    match name {
                        "bold" | "italic" if !matches!(raw, "1" | "0" | "true" | "false") => {
                            return Err(invalid());
                        },
                        "size" => {
                            points(raw)?;
                        },
                        "color" => {
                            rgb(raw)?;
                        },
                        _ => {},
                    }
                }
                admit(&mut style, name, scalar.ok_or_else(invalid)?)
            })
            .map_err(|e| e.with_property_wire(name).with_format(format))?;
    }
    if count == 0 {
        return Ok(None);
    }
    if count != props.len() {
        return Err(Error::new(
            Code::InvalidArgument,
            "set the object's appearance separately from placement or media",
        )
        .with_format(format));
    }
    Ok(Some(style))
}
