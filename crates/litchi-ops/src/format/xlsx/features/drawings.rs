//! Worksheet objects with anchors the add command can reproduce.
use super::{
    Element, ElementKind, Item, Node, SHAPE_KEYS, SHAPE_PROPS, Value, XlsxOwner, picture,
    shape_value,
};
use crate::{ElementKind as Kind, Key, PropValue, Props};
use base64::{Engine, engine::general_purpose::STANDARD};
use litchi_opc::{OpcPackage, PackURI};
use std::cell::OnceCell;
use std::collections::HashSet;

impl Node<'_> {
    pub(crate) fn dump_objects(
        &self,
        media: &mut HashSet<String>,
        bytes: &mut usize,
        add: &mut dyn FnMut(Kind, Props<'static>),
    ) -> Option<(bool, bool)> {
        let Item::Sheet(sheet) = self.item() else {
            return None;
        };
        let objects = sheet.handle.drawing_elements().ok()?;
        if objects.is_empty() {
            return None;
        }
        let eager = OnceCell::new();
        let mut pictures = false;
        let mut shapes = false;
        for e in objects {
            let picture = match e.kind {
                ElementKind::Picture => true,
                ElementKind::Shape => false,
                ElementKind::Frame => continue,
                // Slicer omissions are reported by the pivot planner.
                ElementKind::Other if e.slicer_frame && self.has_slicers() => continue,
                _ => {
                    shapes = true;
                    continue;
                },
            };
            let skipped = if picture { &mut pictures } else { &mut shapes };
            let Some(mut props) = project(&e, picture, skipped) else {
                *skipped = true;
                continue;
            };
            if picture {
                let Some(image) = e.image else {
                    pictures = true;
                    continue;
                };
                // An add needs its own bytes. Never expand a shared media
                // part once per anchor or read a large part just to warn.
                let size = usize::try_from(image.size).unwrap_or(usize::MAX);
                if size.saturating_add(*bytes) > 4 * 1024 * 1024
                    || !media.insert(image.part.clone())
                {
                    pictures = true;
                    continue;
                }
                let Some(src) = self.image_uri(&image.part, &eager) else {
                    pictures = true;
                    continue;
                };
                *bytes += size;
                props.push(Key::wire("src"), src);
            }
            if self.file().can_add_object(picture, &props, e.placement?) {
                add(if picture { Kind::Picture } else { Kind::Shape }, props);
            } else if picture {
                pictures = true;
            } else {
                shapes = true;
            }
        }
        Some((pictures, shapes))
    }

    fn image_uri(&self, path: &str, eager: &OnceCell<OpcPackage>) -> Option<String> {
        fn encode(bytes: &[u8]) -> Option<String> {
            let (mime, _) = super::super::feature_write::classify(bytes)?;
            let mut result = format!("data:{mime};base64,");
            STANDARD.encode_string(bytes, &mut result);
            Some(result)
        }
        let uri = PackURI::new(path).ok()?;
        match &self.file().0.owner {
            XlsxOwner::Source(book) => encode(
                book.source_backed_package()
                    .ok()?
                    .part(&uri)
                    .ok()?
                    .data()
                    .ok()?
                    .as_bytes(),
            ),
            XlsxOwner::Eager(book) => encode(
                eager
                    .get_or_init(|| book.clone().into_plain_opc())
                    .get_part(&uri)
                    .ok()?
                    .blob(),
            ),
        }
    }
}

fn project(e: &Element, pic: bool, skipped: &mut bool) -> Option<Props<'static>> {
    let at = e.placement?;
    at.validate().ok()?;
    if !pic && e.geometry.is_none() {
        return None;
    }
    let mut props = Props::new();
    let fields = if pic {
        super::PICTURE_PROPS
    } else {
        SHAPE_PROPS
    };
    for (i, field) in fields.iter().enumerate() {
        if !field.access.add
            || matches!(
                field.name,
                "cropLeft" | "cropRight" | "cropTop" | "cropBottom"
            )
        {
            continue;
        }
        let v = if pic {
            picture::picture_value(e, i)
        } else {
            shape_value(e, SHAPE_KEYS[i])
        };
        let Some(v) = v else { continue };
        if matches!(
            field.name,
            "hyperlink" | "gradientFill" | "shadow" | "glow" | "reflection" | "softEdge"
        ) {
            *skipped = true;
            continue;
        }
        let value = match v {
            Value::Bool(b) => PropValue::Bool(b),
            Value::Int(n) => PropValue::Int(n),
            _ => PropValue::from(v.to_string()),
        };
        if value
            .as_text()
            .is_some_and(|s| s.len() > 1024 * 1024 || s.contains('\0'))
        {
            return None;
        }
        props.push(Key::wire(field.name), value);
    }
    Some(props)
}
