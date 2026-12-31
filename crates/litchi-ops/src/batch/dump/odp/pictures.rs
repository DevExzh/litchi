//! Use the package path allocated by the first add for repeated rasters.
use super::{
    FrameContent, Length, Node, Object, PropValue, Props, Value, connector, placement, put,
};
use crate::format::{odf_picture, odp::dump_crop};
use crate::transaction::SemanticLimits;
use base64::{Engine as _, engine::general_purpose::STANDARD};
use litchi_odf_common::{
    media::authoring,
    package::{MAX_CONTENT_REPLACEMENT_BYTES, is_linked_href, resolve_package_path},
};
use std::collections::HashMap;

// Leave room for base64 expansion and frame properties in a single patch.
const MAX_SOURCE: usize = 3 * 1024 * 1024 - 8192;

// The source value of the next use and the natural size of the raster.
type Placed = (String, [i64; 2]);

#[derive(Default)]
pub(super) struct Pictures {
    paths: HashMap<String, Option<Placed>>,
    images: HashMap<Vec<u8>, Placed>,
    next: [u32; 3],
    bytes: usize,
    // Members of one size may be copies that share a single payload.
    sizes: Option<std::collections::HashSet<usize>>,
}

impl Pictures {
    /// Read only the sizes of the pictures, to find out whether they fit
    /// before any of them is loaded.
    pub(super) fn sizes() -> Self {
        Self {
            sizes: Some(std::collections::HashSet::new()),
            ..Self::default()
        }
    }

    pub(super) fn only_sizes(&self) -> bool {
        self.sizes.is_some()
    }

    pub(super) fn props(
        &mut self,
        root: &Node<'_>,
        object: &Object,
        bounds: [i64; 4],
        lost_crop: &mut bool,
    ) -> Option<Props<'static>> {
        if bounds[2..].contains(&0) || !candidate(object) {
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
        let limit = source_limit(object)?;
        let (src, extent) = if self.only_sizes() {
            (self.size(root, object, limit)?, [i64::MAX; 2])
        } else {
            self.source(root, object, limit)?
        };
        match style.as_ref().map(|s| dump_crop(s, extent)) {
            Some(Ok(Some(crop))) => put(&mut props, "crop", crop.into()),
            Some(Err(())) => *lost_crop = true,
            _ => {},
        }
        put(&mut props, "src", src.into());
        if let Some(alt) = object.description().filter(|_| object.editable_labels()[1]) {
            put(&mut props, "alt", alt.to_owned().into());
        }
        Some(props)
    }

    fn source(&mut self, root: &Node<'_>, object: &Object, limit: usize) -> Option<Placed> {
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
            file.picture_bytes(path, limit).ok()??
        } else {
            root.inline_picture_bytes(object, limit.div_ceil(3) * 4)
                .ok()??
        };
        // Two distinct members can have identical bytes. The package writer
        // deduplicates by contents, independently for each raster format.
        let (src, reference) = if let Some(existing) = self.images.get(&bytes) {
            (existing.clone(), existing.clone())
        } else {
            if bytes.len() > limit || self.bytes + bytes.len() > MAX_CONTENT_REPLACEMENT_BYTES {
                return None;
            }
            let format = authoring::validate_payload(&bytes).ok()?;
            let extent = odf_picture::natural(&bytes, odf_picture::dimensions(&bytes).ok()?);
            let name = authoring::allocate_picture_path_from(
                format.extension(),
                &mut self.next[format as usize],
                |_| false,
            )
            .ok()?;
            let reference = (format!("odf:{name}"), extent);
            let mut data = format!("data:{};base64,", format.media_type());
            STANDARD.encode_string(&bytes, &mut data);
            self.bytes += bytes.len();
            self.images.insert(bytes, reference.clone());
            ((data, extent), reference)
        };
        if let Some(path) = path {
            self.paths.insert(path, Some(reference));
        }
        Some(src)
    }

    // A stand-in for the source: the base64 length of the first use, then a
    // reference. It never overstates the charge of the real commands.
    fn size(&mut self, root: &Node<'_>, object: &Object, limit: usize) -> Option<String> {
        let path = object
            .href()
            .filter(|s| !s.is_empty())
            .map(resolve_package_path)
            .transpose()
            .ok()?;
        let bytes = if let Some(path) = &path {
            if let Some(known) = self.paths.get(path) {
                return known.as_ref().map(|(src, _)| src.clone());
            }
            root.file().raster_size(path, limit)?
        } else {
            let raw = root
                .scene()
                .inline_picture(root.file().content_xml().ok()?, object)?;
            let raw = raw.split(|&b| b == b'<').next()?;
            // Padding may stand for up to two missing bytes.
            raw.iter().filter(|b| !b.is_ascii_whitespace()).count() / 4 * 3
        };
        if bytes > limit || self.bytes + bytes > MAX_CONTENT_REPLACEMENT_BYTES {
            return None;
        }
        let reference = "odf:Pictures/image1.png".to_owned();
        if let Some(path) = path {
            self.paths.insert(path, Some((reference.clone(), [0; 2])));
        }
        if !self.sizes.as_mut()?.insert(bytes) {
            return Some(reference);
        }
        self.bytes += bytes;
        Some(format!("data:{}", bytes.div_ceil(3) * 4))
    }
}

fn candidate(object: &Object) -> bool {
    object.text().is_empty() && !object.href().is_some_and(is_linked_href)
}

fn source_limit(object: &Object) -> Option<usize> {
    let text = object.name().map_or(0, str::len) + object.description().map_or(0, str::len);
    let room = (4 * 1024 * 1024usize - 1024).checked_sub(text.saturating_mul(6))?;
    Some(MAX_SOURCE.min(room / 4 * 3))
}

/// Are the pictures certain to exceed the replay limits? This spares large
/// decks a projection. Every figure is a lower bound of `replay::bound`.
pub(super) fn exceed_limits(root: &Node<'_>) -> bool {
    let limit = SemanticLimits::default().max_snapshot_bytes() / 2;
    let mut load = Load {
        pictures: Pictures::sizes(),
        package: 16_384,
        retained: 0,
        shapes: false,
    };
    for page in root.scene().pages() {
        // A new slide keeps one pair of snapshots, a run of shapes two.
        let before = load.package;
        load.retained += 2 * before;
        load.shapes = false;
        load.visit(root, page.objects());
        load.retained += 4 * before * usize::from(load.shapes);
        if load.retained > limit {
            return load.pictures.bytes != 0;
        }
    }
    false
}

struct Load {
    pictures: Pictures,
    package: usize,
    retained: usize,
    shapes: bool,
}

impl Load {
    fn visit(&mut self, root: &Node<'_>, objects: &[Object]) {
        for object in objects {
            if !object.children().is_empty() || object.table().is_some() {
                continue;
            }
            let image = object.content() == FrameContent::Image;
            if image && !candidate(object)
                || !image && object.href().is_some()
                || !connector::rectangle(object).is_some_and(|[x, y, u, v]| x < u && y < v)
            {
                continue;
            }
            if !image {
                self.shapes = true;
                self.package += 320;
            } else if let Some(limit) = source_limit(object)
                && let Some(src) = self.pictures.size(root, object, limit)
            {
                self.package += 512 + data_len(&src).unwrap_or(0);
                self.retained += 2 * self.package;
            }
        }
    }
}

/// The base64 length behind a stand-in for the source.
pub(super) fn data_len(src: &str) -> Option<usize> {
    src.strip_prefix("data:")?.parse().ok()
}
