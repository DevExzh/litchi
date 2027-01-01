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
    value::{Base, Color, Scalar},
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
                "set DOC watermark text, color, font or rotation",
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
                _ => return Err(invalid("invalid DOC watermark value", name)),
            }
            if picture && slot != 3 {
                return Err(unsupported_property(
                    name,
                    "a picture watermark supports only rotation",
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
