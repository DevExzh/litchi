//! Use the package path allocated by the first add for repeated rasters.
use super::{Length, Node, Object, PropValue, Props, Value, placement, put};
use crate::format::odf_picture;
use base64::{Engine as _, engine::general_purpose::STANDARD};
use litchi_odf_common::{
    media::authoring,
    package::{is_linked_href, resolve_package_path},
};
use std::collections::HashMap;

// Leave room for base64 expansion and frame properties in a single patch.
const MAX_SOURCE: usize = 3 * 1024 * 1024 - 8192;

#[derive(Default)]
pub(super) struct Pictures {
    paths: HashMap<String, Option<String>>,
    images: HashMap<Vec<u8>, String>,
    next: [u32; 3],
    bytes: usize,
}

impl Pictures {
    pub(super) fn props(
        &mut self,
        root: &Node<'_>,
        object: &Object,
        bounds: [i64; 4],
    ) -> Option<Props<'static>> {
        if bounds[2..].contains(&0)
            || !object.text().is_empty()
            || object.href().is_some_and(is_linked_href)
        {
            return None;
        }
        let mut props = Props::new();
        for (key, v) in ["x", "y", "width", "height"].into_iter().zip(bounds) {
            put(&mut props, key, PropValue::Length(Length::from_emu(v)));
        }
        if let Some(name) = object.name().filter(|s| !s.is_empty()) {
            put(&mut props, "name", name.to_owned().into());
        }
        let file = root.file();
        let style = object.style_name().and_then(|_| {
            root.scene().graphic_properties(
                file.content_xml().ok()?,
                file.automatic_styles().ok()?,
                object,
            )
        });
        for (i, k) in ["rotation", "flipH", "flipV"].into_iter().enumerate() {
            match placement::read(file, object, style.as_ref(), i) {
                Some(Value::Bool(v)) => put(&mut props, k, PropValue::Bool(v)),
                Some(Value::Number(v)) => put(&mut props, k, PropValue::Number(v)),
                _ => {},
            }
        }
        let text = object.name().map_or(0, str::len) + object.description().map_or(0, str::len);
        let room = (4 * 1024 * 1024usize - 1024).checked_sub(text.saturating_mul(6))?;
        let src = self.source(root, object, MAX_SOURCE.min(room / 4 * 3))?;
        put(&mut props, "src", src.into());
        if let Some(alt) = object.description().filter(|_| object.editable_labels()[1]) {
            put(&mut props, "alt", alt.to_owned().into());
        }
        Some(props)
    }

    fn source(&mut self, root: &Node<'_>, object: &Object, limit: usize) -> Option<String> {
        let file = root.file();
        let path = object
            .href()
            .filter(|s| !s.is_empty())
            .map(resolve_package_path)
            .transpose()
            .ok()?;
        let bytes = if let Some(path) = &path {
            if let Some(known) = self.paths.get(path) {
                return known.clone();
            }
            // A broken shared member only needs one failed read.
            if limit == MAX_SOURCE {
                self.paths.insert(path.clone(), None);
            }
            file.picture_bytes(path, MAX_SOURCE).ok()??
        } else {
            let raw = root
                .scene()
                .inline_picture(file.content_xml().ok()?, object)?;
            let encoded = raw.split(|&b| b == b'<').next()?;
            if encoded.len() > 4 * 1024 * 1024 {
                return None;
            }
            odf_picture::decode_inline(encoded).ok()?
        };
        // Two distinct members can have identical bytes. The package writer
        // deduplicates by contents, independently for each raster format.
        let (src, reference) = if let Some(existing) = self.images.get(&bytes) {
            (existing.clone(), existing.clone())
        } else {
            if bytes.len() > limit
                || self.bytes + bytes.len()
                    > litchi_odf_common::package::MAX_CONTENT_REPLACEMENT_BYTES
            {
                return None;
            }
            let format = authoring::validate_payload(&bytes).ok()?;
            odf_picture::dimensions(&bytes).ok()?;
            let name = authoring::allocate_picture_path_from(
                format.extension(),
                &mut self.next[format as usize],
                |_| false,
            )
            .ok()?;
            let reference = format!("odf:{name}");
            let mut data = format!("data:{};base64,", format.media_type());
            STANDARD.encode_string(&bytes, &mut data);
            self.bytes += bytes.len();
            self.images.insert(bytes, reference.clone());
            (data, reference)
        };
        if let Some(path) = path {
            self.paths.insert(path, Some(reference));
        }
        Some(src)
    }
}
