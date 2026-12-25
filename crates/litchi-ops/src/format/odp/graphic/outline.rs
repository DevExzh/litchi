//! Translate drawing presets at the boundary. The style stores resource
//! names, so no resource index is needed for a plain stroke.

use super::{Attr, GraphicProperties, LINE_DASH, LINE_END, Length, Scalar, Value, odf_length};
use crate::format::odp::Odp;
use crate::{Code, Error, Result};
use litchi_odf_common::drawing::resources::outline::Outline;

fn resources(file: &Odp) -> Option<&Outline> {
    file.0
        .outlines
        .get_or_init(|| Outline::read(file.styles_xml().ok()??).map(Box::new))
        .as_deref()
}

pub(in crate::format::odp) fn read(
    file: &Odp,
    style: &GraphicProperties<'_>,
    key: Attr,
) -> Option<Value<'static>> {
    let tokens = match key {
        Attr::StrokeDash => match style.get(Attr::Stroke)?.as_str() {
            "solid" => return Some(Value::Token("solid")),
            "dash" => &LINE_DASH,
            _ => return None,
        },
        Attr::MarkerStart | Attr::MarkerEnd => &LINE_END,
        _ => return super::read(style, key),
    };
    let name = style.get(key)?;
    if key != Attr::StrokeDash && name.is_empty() {
        return Some(Value::Token("none"));
    }
    let preset = resources(file)?.preset(key, &name)?;
    Some(Value::Token(tokens.values().get(preset)?))
}

#[derive(Default)]
pub(in crate::format::odp) struct Edit<'a> {
    off: bool,
    enabled: Option<&'a str>,
    dash: Option<&'static str>,
    opacity: Option<(&'a str, f64)>,
    width: Option<Length>,
}

impl<'a> Edit<'a> {
    pub(in crate::format::odp) fn record(
        &mut self,
        name: &'a str,
        attr: Attr,
        value: Option<Scalar<'_>>,
        equal: bool,
    ) {
        match (attr, value) {
            (Attr::Stroke, Some(Scalar::Text(s))) => self.off = s.eq_ignore_ascii_case("none"),
            (Attr::StrokeWidth, Some(Scalar::Length(w))) => self.width = Some(w),
            (Attr::StrokeOpacity, Some(Scalar::Number(n))) => self.opacity = Some((name, n)),
            (Attr::StrokeDash, Some(Scalar::Token(s))) => {
                self.enabled = Some(name);
                if !equal {
                    self.dash = Some(if s == "solid" { "solid" } else { "dash" });
                }
            },
            (Attr::MarkerStart | Attr::MarkerEnd, Some(Scalar::Token(s))) if s != "none" => {
                self.enabled = Some(name)
            },
            _ => {},
        }
    }

    pub(in crate::format::odp) fn stage(
        &self,
        file: &Odp,
        key: Attr,
        value: Option<Scalar<'_>>,
        out: &mut Vec<(Attr, String)>,
    ) -> Result<()> {
        let Some(Scalar::Token(token)) = value else {
            unreachable!("outline preset")
        };
        let dash = key == Attr::StrokeDash;
        let tokens = if dash { &LINE_DASH } else { &LINE_END };
        let index = tokens.index(token).expect("canonical outline preset");
        if index == 0 {
            if !dash {
                out.push((key, String::new()));
            }
            return Ok(());
        }
        let name = resources(file)
            .and_then(|r| r.name(key, index))
            .ok_or_else(|| {
                Error::new(
                    Code::UnsupportedProperty,
                    "cannot add this preset to the ODF drawing resources",
                )
            })?;
        out.push((key, name.to_owned()));
        if !dash {
            let center = if key == Attr::MarkerStart {
                Attr::MarkerStartCenter
            } else {
                Attr::MarkerEndCenter
            };
            out.push((center, matches!(token, "diamond" | "oval").to_string()));
        }
        Ok(())
    }

    pub(in crate::format::odp) fn finish(self, out: &mut Vec<(Attr, String)>) -> Result<()> {
        use Attr::*;
        if self.off
            && let Some(key) = self.enabled
        {
            return Err(Error::new(
                Code::UnsupportedProperty,
                "a disabled outline cannot show a dash or marker",
            )
            .with_property_wire(key));
        }
        if let Some(mode) = self.dash {
            // A new colour may have enabled a solid stroke in this call.
            out.retain(|(key, _)| *key != Stroke);
            out.push((Stroke, mode.into()));
        }
        if let Some((key, opacity)) = self.opacity {
            let wanted = super::percent(opacity);
            let mut found = false;
            for i in (0..out.len()).rev() {
                if out[i].0 == StrokeOpacity {
                    if out[i].1 != wanted {
                        return Err(Error::new(
                            Code::UnsupportedProperty,
                            "line opacity conflicts with the colour alpha",
                        )
                        .with_property_wire(key));
                    }
                    if found {
                        out.remove(i);
                    }
                    found = true;
                }
            }
        }
        for (attr, width) in [(MarkerStart, MarkerStartWidth), (MarkerEnd, MarkerEndWidth)] {
            if out.iter().any(|(k, v)| *k == attr && !v.is_empty()) {
                let size = self
                    .width
                    .map_or(108000, |w| w.emu().saturating_mul(3).max(1));
                out.push((width, odf_length(Length::from_emu(size))));
            }
        }
        Ok(())
    }
}

/// Attach only replayable direct outline values to a shape's add command.
pub(crate) fn dump_outline(
    file: &Odp,
    xml: &str,
    object: &litchi_odp::scene::Object,
    props: &mut crate::Props<'static>,
) {
    use crate::{Key, PropValue, value::LengthContext};
    let Some(style) = file
        .scene()
        .ok()
        .and_then(|scene| scene.graphic_properties(xml, file.automatic_styles().ok()?, object))
    else {
        return;
    };
    let mut disabled = false;
    for &(attr, ref spec) in super::OUTLINE {
        let Some(value) = read(file, &style, attr) else {
            continue;
        };
        let value = match value {
            Value::Text(text) if attr == Attr::Stroke => {
                disabled = text == "none";
                PropValue::Text(text)
            },
            Value::Text(text) if matches!(text.as_ref(), "round" | "bevel" | "miter") => {
                PropValue::Text(text)
            },
            Value::Token(token)
                if !disabled
                    || !matches!(attr, Attr::MarkerStart | Attr::MarkerEnd)
                    || token == "none" =>
            {
                token.into()
            },
            Value::Length(l) if l.coerced_in(LengthContext::LineWidth).is_some() => {
                PropValue::Length(l)
            },
            Value::Number(n) => PropValue::Number(n),
            _ => continue,
        };
        props.push(Key::canonical(spec.name), value);
    }
}
