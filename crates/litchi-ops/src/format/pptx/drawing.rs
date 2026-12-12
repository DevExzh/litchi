//! Property admission shared by shape outlines and picture transforms.

use super::spec::DrawingKey;
use crate::{Code, Error, Result, value::Scalar};
use litchi_pptx::opened::DrawingFormat;

impl DrawingKey {
    pub(super) fn assigned(self, format: &DrawingFormat) -> bool {
        match self {
            Self::Rotation => format.rotation.is_some(),
            Self::FlipH => format.flip_h.is_some(),
            Self::FlipV => format.flip_v.is_some(),
            Self::Opacity => format.opacity.is_some(),
            Self::Brightness => format.brightness.is_some(),
            Self::Contrast => format.contrast.is_some(),
            Self::Compression => format.compression.is_some(),
            Self::Crop => format.crop.iter().any(Option::is_some),
            Self::CropSide(i) => format.crop[i].is_some(),
            Self::Line => format.line_fill.is_some(),
            Self::LineWidth => format.line_width.is_some(),
            Self::LineDash => format.dash.is_some(),
            Self::LineCap => format.cap.is_some(),
            Self::LineJoin => format.join.is_some(),
            Self::MiterLimit => format.miter_limit.is_some(),
            Self::Compound => format.compound.is_some(),
            Self::LineAlign => format.alignment.is_some(),
            Self::HeadEnd => format.ends[0].is_some(),
            Self::TailEnd => format.ends[1].is_some(),
        }
    }

    pub(super) fn stage(self, format: &mut DrawingFormat, v: Option<Scalar<'_>>) -> Result<()> {
        if self.assigned(format) {
            return Err(Error::new(
                Code::InvalidValue,
                "overlapping drawing property assignments",
            ));
        }
        match (self, v) {
            (Self::Rotation, Some(Scalar::Number(n))) => {
                let native = n * 60_000.0;
                if !(f64::from(i32::MIN)..=f64::from(i32::MAX)).contains(&native) {
                    return Err(invalid());
                }
                format.rotation = Some(native.round() as i32);
            },
            (Self::FlipH, Some(Scalar::Bool(v))) => format.flip_h = Some(v),
            (Self::FlipV, Some(Scalar::Bool(v))) => format.flip_v = Some(v),
            (Self::Opacity, Some(Scalar::Number(n))) => {
                if !(0.0..=1.0).contains(&n) {
                    return Err(invalid());
                }
                format.opacity = Some((n * 100_000.0).round() as u32);
            },
            (Self::Brightness | Self::Contrast, Some(Scalar::Number(n))) => {
                if !(-100.0..=100.0).contains(&n) {
                    return Err(invalid());
                }
                let slot = if self == Self::Brightness {
                    &mut format.brightness
                } else {
                    &mut format.contrast
                };
                *slot = Some((n * 1000.0).round() as i32);
            },
            (Self::Compression, Some(Scalar::Token(s))) => format.compression = Some(s),
            (Self::Crop, Some(Scalar::Text(s))) => {
                let mut edges = [0; 4];
                let mut count = 0;
                for side in s.split(',') {
                    let side = side.trim();
                    *edges.get_mut(count).ok_or_else(invalid)? = crop_percent(side)?;
                    count += 1;
                }
                let [l, t, r, b] = edges;
                format.crop = match count {
                    1 => [l; 4],
                    2 => [t, l, t, l],
                    4 => [l, t, r, b],
                    _ => return Err(invalid()),
                }
                .map(Some);
            },
            (Self::CropSide(i), Some(Scalar::Number(n))) => format.crop[i] = Some(crop_number(n)?),
            (Self::Line, Some(Scalar::Text(s))) => {
                let mut parts = s.split(':');
                let color = parts.next().ok_or_else(invalid)?;
                let width = parts.next();
                let dash = parts.next();
                if parts.next().is_some()
                    || (width.is_some() && format.line_width.is_some())
                    || (dash.is_some() && format.dash.is_some())
                {
                    return Err(Error::new(
                        Code::InvalidValue,
                        "the compound outline conflicts with another stroke property",
                    ));
                }
                format.line_fill = Some(super::write::text::shape_fill(color)?);
                if let Some(width) = width {
                    let length = crate::value::Length::parse_in(
                        width.trim(),
                        crate::value::LengthContext::LineWidth,
                    )
                    .map_err(|_| invalid())?;
                    format.line_width = Some(length.emu().try_into().map_err(|_| invalid())?);
                }
                if let Some(dash) = dash {
                    format.dash = Some(
                        litchi_drawingml::line::PresetDash::from_token_ignore_case(dash.trim())
                            .ok_or_else(invalid)?,
                    );
                }
            },
            (Self::LineWidth, Some(Scalar::Length(n))) => {
                format.line_width = Some(n.emu().try_into().map_err(|_| invalid())?)
            },
            (Self::LineDash, Some(Scalar::Token(s))) => {
                format.dash = Some(s.parse().map_err(|_| invalid())?)
            },
            (Self::LineCap, Some(Scalar::Token(s))) => {
                format.cap = Some(match s {
                    "round" => "rnd",
                    "square" => "sq",
                    _ => "flat",
                })
            },
            (Self::LineJoin, Some(Scalar::Text(s))) => {
                let (join, lim) = s
                    .split_once(':')
                    .map_or((s, None), |(join, lim)| (join, Some(lim)));
                let join = ["round", "bevel", "miter"]
                    .into_iter()
                    .find(|v| join.trim().eq_ignore_ascii_case(v))
                    .ok_or_else(invalid)?;
                if let Some(lim) = lim {
                    if join != "miter" || format.miter_limit.is_some() {
                        return Err(invalid());
                    }
                    format.miter_limit =
                        Some(litchi_drawingml::lexical::integer(lim).map_err(|_| invalid())?);
                }
                format.join = Some(join);
            },
            (Self::MiterLimit, Some(Scalar::Int(n))) => {
                format.miter_limit = Some(n.try_into().map_err(|_| invalid())?)
            },
            (Self::Compound, Some(Scalar::Token(s))) => format.compound = Some(s),
            (Self::LineAlign, Some(Scalar::Token(s))) => format.alignment = Some(s),
            (Self::HeadEnd, Some(Scalar::Token(s))) => format.ends[0] = Some(s),
            (Self::TailEnd, Some(Scalar::Token(s))) => format.ends[1] = Some(s),
            _ => return Err(invalid()),
        }
        format.validate().map_err(Into::into)
    }
}

fn invalid() -> Error {
    Error::new(Code::InvalidValue, "invalid drawing property value")
}

fn crop_percent(value: &str) -> Result<i32> {
    if value.ends_with('%') {
        return litchi_drawingml::lexical::percentage_in(value, 0, 100_000).map_err(|_| invalid());
    }
    let n = litchi_drawingml::lexical::number(value).map_err(|_| invalid())?;
    crop_number(n)
}

fn crop_number(n: f64) -> Result<i32> {
    if !(0.0..=100.0).contains(&n) {
        return Err(Error::new(
            Code::InvalidValue,
            "picture crop must be between zero and one hundred percent",
        ));
    }
    Ok((n * 1000.0).round() as i32)
}
