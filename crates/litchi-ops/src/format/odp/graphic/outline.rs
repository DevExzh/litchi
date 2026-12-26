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
        Attr::FillGradientName | Attr::FillHatchName | Attr::FillImageName => {
            return super::fill::read(file, style, key);
        },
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
    /// Whether the call changes the width, or gives the line another colour.
    resized: bool,
    recoloured: bool,
}

/// The marker width that goes with a line width: three times as wide, as the
/// medium size of PowerPoint, or 3 mm without a line width.
fn marker_width(line: Option<Length>) -> i64 {
    line.map_or(108_000, |w| w.emu().saturating_mul(3).max(1))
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
            (Attr::Stroke, Some(Scalar::Text(s))) => {
                self.off = s.eq_ignore_ascii_case("none");
                self.recoloured = !self.off && !equal;
            },
            (Attr::StrokeWidth, Some(Scalar::Length(w))) => {
                self.width = Some(w);
                self.resized = !equal;
            },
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

    pub(in crate::format::odp) fn finish(
        self,
        target: Option<&super::super::Node<'_>>,
        out: &mut Vec<(Attr, String)>,
    ) -> Result<()> {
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
        let marked = |out: &[(Attr, String)], attr| {
            let staged = out.iter().rfind(|(key, _)| *key == attr);
            staged.map(|(_, name)| !name.is_empty())
        };
        let ends = [(MarkerStart, MarkerStartWidth), (MarkerEnd, MarkerEndWidth)];
        if !self.resized && !self.recoloured && ends.iter().all(|e| marked(out, e.0).is_none()) {
            return Ok(());
        }
        let style = match target.and_then(|node| Some((node, node.object()?))) {
            Some((node, object)) => {
                let file = node.file();
                let styles = file.automatic_styles()?;
                node.scene()
                    .graphic_properties(file.content_xml()?, styles, object)
            },
            None => None,
        };
        let old = |key| style.as_ref().and_then(|s| s.get(key));
        if let Some(key) = self.enabled
            && target.is_some_and(|node| node.element() == super::super::Kind::Connector)
            && marked(out, Stroke).is_none()
            && old(Stroke).as_deref() == Some("none")
        {
            return Err(Error::new(
                Code::UnsupportedProperty,
                "a disabled outline cannot show a dash or marker",
            )
            .with_property_wire(key));
        }
        // As in PowerPoint, a new colour is opaque unless the call says more.
        if self.recoloured
            && self.opacity.is_none()
            && marked(out, StrokeOpacity).is_none()
            && old(StrokeOpacity).is_some_and(|raw| raw != "100%")
        {
            out.push((StrokeOpacity, "100%".into()));
        }
        let length = |key| Length::parse(&old(key)?).ok();
        let before = length(StrokeWidth);
        for (attr, width) in ends {
            let write = marked(out, attr).unwrap_or_else(|| {
                // Follow the line, but keep a size chosen in Impress. Two
                // hundredths of a millimetre allow for its rounding.
                self.resized
                    && old(attr).is_some_and(|name| !name.is_empty())
                    && length(width).is_some_and(|w| w.emu().abs_diff(marker_width(before)) <= 720)
            });
            if write {
                let size = Length::from_emu(marker_width(self.width.or(before)));
                out.push((width, odf_length(size)));
            }
        }
        Ok(())
    }
}

/// Attach direct paint to the shape addition. Report fills a dump cannot carry.
pub(crate) fn dump_graphic(
    file: &Odp,
    xml: &str,
    object: &litchi_odp::scene::Object,
    props: &mut crate::Props<'static>,
    outlines: bool,
    fills: bool,
) -> bool {
    use crate::{Key, PropValue, value::LengthContext};
    let Some(style) = file
        .scene()
        .ok()
        .and_then(|scene| scene.graphic_properties(xml, file.automatic_styles().ok()?, object))
    else {
        return false;
    };
    let lost = fills && super::fill::dump(file, &style, props);
    if !outlines {
        return lost;
    }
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
    lost
}
