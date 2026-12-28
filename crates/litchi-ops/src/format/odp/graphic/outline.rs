//! Translate drawing presets at the boundary. The style stores resource
//! names, so no resource index is needed for a plain stroke.

use super::{Attr, GraphicProperties, LINE_DASH, LINE_END, Length, Scalar, Value, odf_length};
use crate::format::odp::Odp;
use crate::{Code, Error, Key, Props, Result};
use litchi_odf_common::drawing::resources::outline::{Outline, Pattern};

/// Expand the PPTX color:width[:dash] shorthand together, before comparing
/// any component with the old style. The same assignment rules then apply.
pub(in crate::format::odp) fn compound<'a>(
    props: &'a Props<'_>,
    connector: bool,
) -> Result<Option<(&'a str, Props<'a>, bool)>> {
    let mut result = None;
    for (key, value) in props.iter() {
        let name = key.as_str();
        let stroke = if connector {
            name.eq_ignore_ascii_case("color")
        } else {
            name.eq_ignore_ascii_case("line") || name.eq_ignore_ascii_case("lineColor")
        };
        if stroke && let Some((color, tail)) = value.as_text().and_then(|s| s.split_once(':')) {
            let (width, dash) = tail
                .split_once(':')
                .map_or((tail, None), |(w, d)| (w, Some(d)));
            if result.is_some()
                || props.iter().any(|(k, _)| {
                    k.eq_ignore_ascii_case("lineWidth")
                        || connector && k.eq_ignore_ascii_case("line.width")
                        || dash.is_some()
                            && (k.eq_ignore_ascii_case("lineDash")
                                || k.eq_ignore_ascii_case("lineDashPattern"))
                })
            {
                return Err(Error::new(
                    Code::InvalidValue,
                    "the compound outline conflicts with another stroke property",
                )
                .with_property_wire(name));
            }
            let mut expanded = Props::with_capacity(props.len() + 2);
            for (k, v) in props.iter() {
                if std::ptr::eq(k, key) {
                    expanded.push(k.clone(), color);
                    expanded.push(Key::canonical("lineWidth"), width.trim());
                    if let Some(d) = dash {
                        expanded.push(Key::canonical("lineDash"), d.trim());
                    }
                } else {
                    expanded.push(k.reborrow(), v.reborrow());
                }
            }
            result = Some((name, expanded, dash.is_some()));
        }
    }
    Ok(result)
}

fn resources(file: &Odp) -> Option<&Outline> {
    file.0
        .outlines
        .get_or_init(|| Outline::read(file.styles_xml().ok()??).map(Box::new))
        .as_deref()
}

/// A single shared stroke per immutable document. Resolve only requested
/// fields, and avoid retaining large producer extensions or waiting on a reader.
#[derive(Default)]
pub(in crate::format::odp) struct Cache {
    source: String,
    fields: [Option<Option<Value<'static>>>; super::PEN.len()],
}

pub(in crate::format::odp) fn cached(
    file: &Odp,
    style: &GraphicProperties<'_>,
    i: usize,
) -> Option<Value<'static>> {
    let (attr, ref spec) = super::PEN[i];
    let source = style.outline_source();
    if source.len() <= 2048
        && let Ok(mut guard) = file.0.stroke.try_lock()
    {
        let cache = guard.get_or_insert_default();
        if source != cache.source {
            cache.source.clear();
            cache.source.push_str(source);
            cache.fields = Default::default();
        }
        return cache.fields[i]
            .get_or_insert_with(|| read(file, style, attr, spec.name))
            .clone();
    }
    read(file, style, attr, spec.name)
}

pub(in crate::format::odp) fn read(
    file: &Odp,
    style: &GraphicProperties<'_>,
    key: Attr,
    property: &str,
) -> Option<Value<'static>> {
    read_value(file, style, key, property, false)
}

fn read_value(
    file: &Odp,
    style: &GraphicProperties<'_>,
    key: Attr,
    property: &str,
    required_shape: bool,
) -> Option<Value<'static>> {
    let tokens = match key {
        Attr::FillGradientName | Attr::FillHatchName | Attr::FillImageName => {
            return super::fill::read(file, style, key, &mut false);
        },
        Attr::StrokeDash if property == "lineDashPattern" => {
            let name = style.get(key)?;
            if style.get(Attr::Stroke)?.as_str() != "dash" {
                return None;
            }
            return Some(Value::Text(
                resources(file)?.pattern(&name)?.to_string().into(),
            ));
        },
        Attr::StrokeDash => match style.get(Attr::Stroke)?.as_str() {
            "solid" => return Some(Value::Token("solid")),
            "dash" => &LINE_DASH,
            _ => return None,
        },
        Attr::MarkerStart | Attr::MarkerEnd => &LINE_END,
        Attr::MarkerStartWidth | Attr::MarkerEndWidth => {
            let length = super::read(style, key)?;
            let marker = if key == Attr::MarkerStartWidth {
                Attr::MarkerStart
            } else {
                Attr::MarkerEnd
            };
            return (!style.get(marker)?.is_empty()).then_some(length);
        },
        _ => return super::read(style, key),
    };
    let name = style.get(key)?;
    if key != Attr::StrokeDash && name.is_empty() {
        return Some(Value::Token("none"));
    }
    let resources = resources(file)?;
    let preset = if required_shape {
        resources.matching_preset(key, &name)?
    } else {
        resources.preset(key, &name)?
    };
    Some(Value::Token(tokens.values().get(preset)?))
}

#[derive(Default)]
pub(in crate::format::odp) struct Edit<'a> {
    off: bool,
    sizes: [Option<&'a str>; 2],
    dash_key: Option<&'a str>,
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
    pub(in crate::format::odp) fn clear_dash(&mut self, name: &'a str, active: bool) -> Result<()> {
        self.record(name, Attr::StrokeDash, None, false)?;
        self.dash = active.then_some("solid");
        Ok(())
    }

    pub(in crate::format::odp) fn record(
        &mut self,
        name: &'a str,
        attr: Attr,
        value: Option<Scalar<'_>>,
        equal: bool,
    ) -> Result<()> {
        if attr == Attr::StrokeDash && self.dash_key.replace(name).is_some() {
            return Err(Error::new(
                Code::UnsupportedProperty,
                "a dash preset and pattern cannot be combined",
            ));
        }
        match (attr, value) {
            (Attr::MarkerStartWidth | Attr::MarkerEndWidth, _) => {
                self.sizes[usize::from(attr == Attr::MarkerEndWidth)] = Some(name);
            },
            (Attr::StrokeDash, Some(Scalar::Text(s))) => {
                self.enabled = Some(name);
                if !equal {
                    self.dash = Some(if s.eq_ignore_ascii_case("none") {
                        "solid"
                    } else {
                        "dash"
                    });
                }
            },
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
        Ok(())
    }

    pub(in crate::format::odp) fn stage(
        &self,
        file: &Odp,
        key: Attr,
        value: Option<Scalar<'_>>,
        out: &mut Vec<(Attr, String)>,
    ) -> Result<()> {
        if let Some(Scalar::Text(s)) = value {
            if !s.eq_ignore_ascii_case("none") {
                let pattern = Pattern::parse(s).ok_or_else(|| Error::new(Code::InvalidValue,
                    "use up to 32 dash and gap pairs in percent or inches with a common gap and up to two runs of equal dashes"))?;
                let name = resources(file)
                    .and_then(|r| r.pattern_name(pattern))
                    .ok_or_else(|| {
                        Error::new(
                            Code::UnsupportedProperty,
                            "cannot add this pattern to the ODF drawing resources",
                        )
                    })?;
                out.push((key, name));
            }
            return Ok(());
        }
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
        if !self.off
            && let Some(mode) = self.dash
        {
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
        if !self.resized
            && !self.recoloured
            && self.sizes == [None; 2]
            && ends.iter().all(|e| marked(out, e.0).is_none())
        {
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
        for ((attr, width), specified) in ends.into_iter().zip(self.sizes) {
            if let Some(key) = specified {
                if !marked(out, attr).unwrap_or_else(|| old(attr).is_some_and(|s| !s.is_empty())) {
                    return Err(Error::new(
                        Code::UnsupportedProperty,
                        "a marker width requires a marker at that end",
                    )
                    .with_property_wire(key));
                }
                continue;
            }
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
    style: &GraphicProperties<'_>,
    props: &mut Props<'static>,
    outlines: bool,
    fills: bool,
    required_shape: bool,
    mut effects: Option<&mut [bool; 5]>,
) -> bool {
    use crate::{PropValue, value::LengthContext};
    let lost = fills && super::fill::dump(file, style, props);
    if !outlines {
        return lost;
    }
    let mut disabled = false;
    let mut markers = [false; 2];
    for &(attr, ref spec) in super::PEN {
        if matches!(attr, Attr::MarkerStartWidth | Attr::MarkerEndWidth)
            && !markers[usize::from(attr == Attr::MarkerEndWidth)]
        {
            continue;
        }
        // A required shape uses the preset even if its custom definition
        // will be restored by a separate, optional set.
        let Some(value) = read_value(file, style, attr, spec.name, required_shape) else {
            continue;
        };
        let value = match value {
            Value::Text(text) if attr == Attr::Stroke => {
                disabled = text == "none";
                PropValue::Text(text)
            },
            Value::Text(text)
                if attr == Attr::StrokeDash
                    || matches!(text.as_ref(), "round" | "bevel" | "miter") =>
            {
                PropValue::Text(text)
            },
            Value::Token(token)
                if !disabled
                    || !matches!(attr, Attr::MarkerStart | Attr::MarkerEnd)
                    || token == "none" =>
            {
                if matches!(attr, Attr::MarkerStart | Attr::MarkerEnd) {
                    markers[usize::from(attr == Attr::MarkerEnd)] = token != "none";
                }
                token.into()
            },
            Value::Length(l) if l.coerced_in(LengthContext::LineWidth).is_some() => {
                PropValue::Length(l)
            },
            Value::Number(n) => PropValue::Number(n),
            _ => continue,
        };
        let mut name = spec.name;
        if let Some(active) = effects.as_deref_mut() {
            match attr {
                Attr::Stroke => name = "color",
                Attr::StrokeDash => active[0] = false,
                Attr::MarkerStart => active[1] = false,
                Attr::MarkerEnd => active[2] = false,
                Attr::StrokeOpacity => active[4] = false,
                _ => {},
            }
        }
        props.push(Key::canonical(name), value);
    }
    lost
}
