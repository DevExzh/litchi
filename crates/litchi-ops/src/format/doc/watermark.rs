//! A singleton like DOCX. Reads show the first copy and edits address all of them.
use super::{
    Doc, Node, WriteCommit,
    edit::{story_text, unsupported_property},
    marks_write::invalid,
    node::Item,
    spec::{Kind, WATERMARK_PROPS},
};
use crate::{
    Props, Result,
    node::Value,
    transaction::SemanticLimits,
    value::{Base, Color, Length, LengthContext, Scalar},
};
use litchi_core::Position;
use litchi_doc::shape::{Watermark, WatermarkUpdate};

pub(super) fn node(doc: &Doc) -> Result<Option<Node<'_>>> {
    let marks = doc.reader()?.watermarks()?;
    Ok((!marks.is_empty()).then(|| {
        Node::top(
            doc,
            Kind::Watermark,
            Item::Watermark(marks.into()),
            Position::new(0),
        )
    }))
}

pub(super) fn value(mark: &Watermark, index: usize) -> Option<Value<'_>> {
    let fixed = |v: i32| f64::from(v) / 65536.;
    Some(match index {
        0 => Value::Text(mark.text.as_deref()?.into()),
        1 => {
            let (r, g, b) = mark.color?;
            Value::Color(Color::rgb(r, g, b))
        },
        2 => Value::Text(mark.font.as_deref()?.into()),
        3 => return Value::number(fixed(mark.rotation)),
        4 => Value::from(fixed(mark.opacity?).to_string()),
        5 => Value::from(format!("{}pt", fixed(mark.size?))),
        6 | 7 => {
            let (w, h) = mark.extent()?;
            Value::from(format!(
                "{}pt",
                f64::from(if index == 6 { w } else { h }) / 20.
            ))
        },
        _ => return None,
    })
}

fn parse(props: &Props<'_>, picture: bool) -> Result<WatermarkUpdate> {
    let mut update = WatermarkUpdate::default();
    let mut seen = 0u8;
    for (name, raw) in props.iter() {
        let name = name.as_str();
        let Some((slot, spec)) = WATERMARK_PROPS
            .iter()
            .enumerate()
            .find(|(_, p)| p.access.set && name.eq_ignore_ascii_case(p.name))
        else {
            return Err(unsupported_property(
                name,
                "use a DOC watermark property listed by get",
            ));
        };
        if seen & (1 << slot) != 0 {
            return Err(invalid("supply each watermark property once", name));
        }
        seen |= 1 << slot;
        raw.with_coerced(spec.ty, |v| {
            match (slot, v) {
                (0 | 2, Some(Scalar::Text(s)))
                    if !s.trim().is_empty() && !s.chars().any(char::is_control) =>
                {
                    let max = if slot == 0 {
                        WatermarkUpdate::MAX_TEXT_UNITS
                    } else {
                        WatermarkUpdate::MAX_FONT_UNITS
                    };
                    if s.encode_utf16().count() > max {
                        return Err(unsupported_property(
                            name,
                            &format!("shorten this DOC watermark value to {max} UTF-16 units"),
                        ));
                    }
                    if slot == 0 {
                        update.text = Some(s.to_owned());
                    } else {
                        update.font = Some(s.to_owned());
                    }
                },
                (1, Some(Scalar::Color(c))) => {
                    let Base::Rgb(rgb) = c.base() else {
                        return Err(unsupported_property(
                            name,
                            "use an RGB fill for a WordArt watermark",
                        ));
                    };
                    if !rgb.is_opaque() || !c.transforms().is_empty() {
                        return Err(unsupported_property(
                            name,
                            "use an opaque RGB colour for the WordArt fill",
                        ));
                    }
                    update.color = Some((rgb.red(), rgb.green(), rgb.blue()));
                },
                (3, Some(Scalar::Number(n))) if n.is_finite() => {
                    update.rotation =
                        Some((n.rem_euclid(360.) * 65536.).round() as i32 % (360 << 16))
                },
                (4, Some(Scalar::Text(s))) => {
                    let s = s.trim();
                    let (value, divisor) = if let Some(p) = s.strip_suffix('%') {
                        (p, 100.)
                    } else if let Some(n) = s.strip_suffix('f') {
                        (n, 65536.)
                    } else {
                        (s, 1.)
                    };
                    let fraction = value
                        .parse::<f64>()
                        .ok()
                        .map(|n| n / divisor)
                        .filter(|n| (0.0..=1.0).contains(n))
                        .ok_or_else(|| {
                            invalid("use an opacity from zero to one or a percentage", name)
                        })?;
                    update.opacity = Some((fraction * 65536.).round() as i32);
                },
                (5, Some(Scalar::Text(s))) => {
                    // Parse in points without rounding a 16.16 readback to EMU.
                    let s = s.trim();
                    let points = s
                        .strip_suffix("pt")
                        .unwrap_or(s)
                        .trim()
                        .parse::<f64>()
                        .ok()
                        .filter(|n| (0.5..=4000.).contains(n))
                        .ok_or_else(|| invalid("use a font size from 0.5 to 4000 points", name))?;
                    update.size = Some((points * 65536.).round() as i32);
                },
                (6 | 7, Some(Scalar::Text(s))) => {
                    let twips = Length::parse_in(s, LengthContext::LineWidth)
                        .ok()
                        .and_then(|v| i32::try_from((v.emu() + 317) / 635).ok())
                        .filter(|&v| v > 0)
                        .ok_or_else(|| invalid("use a positive frame length", name))?;
                    if slot == 6 {
                        update.width = Some(twips)
                    } else {
                        update.height = Some(twips)
                    }
                },
                _ => return Err(invalid("invalid DOC watermark value", name)),
            }
            if picture && !matches!(slot, 3 | 6 | 7) {
                return Err(unsupported_property(
                    name,
                    "a picture watermark supports rotation, width and height",
                ));
            }
            Ok(())
        })
        .map_err(|e| e.with_property_wire(name))?;
    }
    Ok(update)
}

pub(super) fn set(
    doc: &Doc,
    marks: &[Watermark],
    props: &Props<'_>,
    limits: &SemanticLimits,
) -> Result<WriteCommit> {
    let update = parse(props, marks.iter().any(|m| m.text.is_none()))?;
    let key = props.iter().next().map_or("", |(k, _)| k.as_str());
    let mut edit = doc.native_edit(limits)?;
    edit.change_watermarks(Some(&update))
        .map_err(|e| story_text::named(e.into(), key))?;
    doc.publish(edit, props.len(), limits)
}

pub(super) fn add(doc: &Doc, props: &Props<'_>, limits: &SemanticLimits) -> Result<WriteCommit> {
    let mut update = parse(props, false)?;
    if !doc.reader()?.watermarks()?.is_empty() {
        return Err(crate::Error::new(
            crate::Code::UnsupportedCapability,
            "this DOC already has a watermark. Use set /watermark to change it",
        ));
    }
    update.text.get_or_insert_with(|| "DRAFT".into());
    let mut edit = doc.native_edit(limits)?;
    edit.add_watermark(&update)?;
    doc.publish(edit, props.len().max(1), limits)
}

/// A single add can reproduce only a uniform text watermark. In particular
/// never copy the first section's wording into a different section.
pub(crate) fn replay_watermark(doc: &Doc) -> Result<Option<(Props<'static>, usize)>> {
    let marks = doc.parsed().watermarks()?;
    let Some(mark) = marks.first() else {
        return Ok(None);
    };
    let copies = doc
        .parsed()
        .header_footer_slots()
        .into_iter()
        .filter(|s| s.kind().is_header() && !s.is_empty())
        .count();
    let unsupported = || {
        unsupported_property(
            "watermark",
            "save picture or differing DOC header watermarks separately",
        )
    };
    if mark.text.is_none() || copies != marks.len() {
        return Err(unsupported());
    }
    let mut props = Props::new();
    for (i, spec) in WATERMARK_PROPS.iter().enumerate() {
        let v = value(mark, i);
        if marks.iter().skip(1).any(|other| value(other, i) != v) {
            return Err(unsupported());
        }
        if let Some(v) = v {
            props.push(crate::Key::wire(spec.name), v.to_string());
        }
    }
    parse(&props, false)?;
    Ok(Some((props, marks.len())))
}
