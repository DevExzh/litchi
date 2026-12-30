//! Worksheet objects with anchors the add command can reproduce.
use super::{
    Element, ElementKind, Item, Node, SHAPE_KEYS, SHAPE_PROPS, Value, XlsxOwner, picture,
    shape_value,
};
use crate::format::picture_source::dump::{PREVIEW, Parts, SOURCE};
use crate::{ElementKind as Kind, Key, PropValue, Props};
use base64::{Engine, engine::general_purpose::STANDARD};
use litchi_opc::{OpcPackage, PackURI};
use std::cell::OnceCell;
use std::collections::HashSet;

type PictureLoss = Option<(&'static str, usize)>;
type AttachmentDump = Result<(Props<'static>, Vec<&'static str>), &'static str>;

impl Node<'_> {
    pub(crate) fn dump_objects(
        &self,
        media: &mut HashSet<String>,
        bytes: &mut usize,
        attachments: &HashSet<u32>,
        add: &mut dyn FnMut(Kind, Props<'static>, PictureLoss),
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
        let mut ordinal = 0;
        let mut shapes = false;
        for e in objects {
            let picture = match e.kind {
                ElementKind::Picture => {
                    ordinal += 1;
                    true
                },
                ElementKind::Shape => false,
                ElementKind::Frame => continue,
                ElementKind::Other if e.id.is_some_and(|id| attachments.contains(&id)) => continue,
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
            let mut omission = None;
            if picture {
                let preview = e.image.as_ref().map(|image| image.part.as_str());
                let original = e.original_image_part();
                let parts = match &self.file().0.owner {
                    XlsxOwner::Eager(book) => {
                        Parts::Eager(eager.get_or_init(|| book.clone().into_plain_opc()))
                    },
                    XlsxOwner::Source(book) => Parts::Source(book.source_backed_package().ok()?),
                };
                let mut encode = |path: &str| {
                    use super::super::feature_write::classify;
                    // Invalid and oversized originals are remembered too. Do not
                    // decode the same shared part for every anchor.
                    if !media.insert(path.to_owned()) {
                        return None;
                    }
                    let name = PackURI::new(path).ok()?;
                    let mut limit = (4 * 1024 * 1024usize).saturating_sub(*bytes);
                    if Some(path) != preview {
                        // Leave room in a single patch for the base64 and anchor.
                        limit = limit.min(3 * 1024 * 1024 - 8192);
                    }
                    let image = parts.image(&name, limit)?;
                    let data = image.bytes();
                    let (mime, _) =
                        classify(data).or_else(|| litchi_ooxml_common::picture::svg_type(data))?;
                    let mut result = format!("data:{mime};base64,");
                    STANDARD.encode_string(data, &mut result);
                    *bytes += data.len();
                    Some(result)
                };
                let src = if let Some(src) = original.and_then(&mut encode) {
                    if let Some(path) = preview.filter(|_| preview != original)
                        && let Ok(name) = PackURI::new(path)
                        && parts.loses_preview(&name)
                    {
                        omission = Some((PREVIEW, ordinal));
                    }
                    src
                } else if let Some(src) = preview.filter(|_| preview != original).and_then(encode) {
                    omission = Some((SOURCE, ordinal));
                    src
                } else {
                    pictures = true;
                    continue;
                };
                props.push(Key::wire("src"), src);
            }
            if self.file().can_add_object(picture, &props, e.placement?) {
                add(
                    if picture { Kind::Picture } else { Kind::Shape },
                    props,
                    omission,
                );
            } else if picture {
                pictures = true;
            } else {
                shapes = true;
            }
        }
        Some((pictures, shapes))
    }

    pub(crate) fn dump_attachments(
        &self,
        media: &mut HashSet<String>,
        bytes: &mut usize,
        shapes: &mut HashSet<u32>,
        add: &mut dyn FnMut(usize, AttachmentDump),
    ) -> Option<usize> {
        use super::super::feature_write::ole;
        use litchi_xlsx::ole_objects::embedded::Part;
        let Item::Sheet(sheet) = self.item() else {
            return Some(0);
        };
        if !sheet.handle.is_grid() {
            return Some(0);
        }
        let Ok(objects) = sheet.handle.attachments() else {
            return None;
        };
        let eager = OnceCell::new();
        let mut omitted = 0;
        for (position, item) in objects.into_iter().enumerate() {
            shapes.insert(item.object.shape_id);
            let props = (|| {
                let content = item.content.as_ref()?;
                let anchor = ole::area(&item)?;
                let program = item.object.program_id.as_deref()?;
                if !litchi_xlsx::ole_objects::embedded::valid_program(program) {
                    return None;
                }
                let image = item.preview.as_ref()?;
                let kind = ole::value(&item, 3)?.to_string();
                // Excel may collapse equal preview images into a single part.
                // Keep each distinct file, emitting a shared preview only once.
                let shared = media.contains(image.name.as_str());
                let size = content
                    .size
                    .checked_add(if shared { 0 } else { image.size })?;
                let size = usize::try_from(size).ok()?;
                if size.saturating_add(*bytes) > 4 * 1024 * 1024
                    || media.contains(content.name.as_str())
                {
                    return None;
                }
                let resource = |part: &Part, image: bool| {
                    self.part_uri(part.name.as_str(), &eager, (part, image))
                };
                let (src, protected) = resource(content, false)?;
                // Older workbooks can contain a native encrypted package.
                // Replay wraps it, so let add infer the matching program.
                let mut props = Props::new()
                    .with(Key::wire("anchor"), anchor.a1())
                    .with(Key::wire("src"), src)
                    .with(Key::wire("oleKind"), kind)
                    .with(Key::wire("embedExt"), content.name.ext().to_owned());
                let mut skipped = omitted_properties(&item);
                if protected {
                    if program != "Package" {
                        skipped.push("progId");
                    }
                } else {
                    props.push(Key::wire("progId"), program.to_owned());
                }
                if shared {
                    skipped.push("shared preview");
                } else {
                    props.push(Key::wire("preview"), resource(image, true)?.0);
                    media.insert(image.name.to_string());
                }
                *bytes += size;
                media.insert(content.name.to_string());
                Some((props, skipped))
            })();
            if let Some((props, skipped)) = props {
                add(position + 1, Ok((props, skipped)));
            } else if item.content.is_some() && item.preview.is_none() {
                add(position + 1, Err("its preview is missing or unresolved"));
            } else {
                omitted += 1;
            }
        }
        Some(omitted)
    }

    fn part_uri(
        &self,
        path: &str,
        eager: &OnceCell<OpcPackage>,
        attachment: (&litchi_xlsx::ole_objects::embedded::Part, bool),
    ) -> Option<(String, bool)> {
        let encode = |bytes: &[u8]| -> Option<(String, bool)> {
            use super::super::feature_write::ole;
            let mut protected = false;
            let mime = match attachment {
                (_, true) => ole::preview(bytes)?.0,
                (part, false) => {
                    if !crate::format::embedded::admits(part.name.ext(), &part.content_type, bytes)
                    {
                        return None;
                    }
                    protected = crate::format::embedded::protected_office(part.name.ext(), bytes);
                    &part.content_type
                },
            };
            let mut result = format!("data:{mime};base64,");
            STANDARD.encode_string(bytes, &mut result);
            Some((result, protected))
        };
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

// Keep the file when add cannot reproduce every worksheet attribute.
// Compare explicit values with the ones the new worksheet entry writes.
fn omitted_properties(item: &litchi_xlsx::ole_objects::embedded::Attachment) -> Vec<&'static str> {
    use litchi_xlsx::ole_objects::Aspect;
    let object = &item.object;
    let mut names = Vec::new();
    let mut note = |name, skip| {
        if skip {
            names.push(name)
        }
    };
    note("dvAspect", object.data_or_view_aspect == Some(Aspect::Icon));
    note("link", object.link.is_some());
    note("oleUpdate", object.update.is_some());
    note("autoLoad", object.auto_load == Some(true));
    if let Some(p) = &object.properties {
        note("macro", p.macro_name.is_some());
        note("altText", p.alt_text.is_some());
        note("print", p.print == Some(false));
        note("disabled", p.disabled == Some(true));
        note("defaultSize", p.default_size != Some(false));
        note("uiObject", p.ui_object.is_some());
        note("autoFill", p.auto_fill.is_some());
        note("autoLine", p.auto_line.is_some());
        note("autoPict", p.auto_pict.is_some());
        note("dde", p.dde.is_some());
        note("moveWithCells", p.anchor.move_with_cells != Some(true));
        note("sizeWithCells", p.anchor.size_with_cells == Some(true));
    }
    if let Some(anchor) = &item.anchor
        && [anchor.from, anchor.to]
            .iter()
            .any(|m| m.column_offset != 0 || m.row_offset != 0)
    {
        names.push("anchor offsets");
    }
    names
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
