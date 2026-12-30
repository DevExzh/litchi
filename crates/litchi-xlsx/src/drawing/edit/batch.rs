//! Keep original anchor spans stable while editing one drawing. Object
//! ordinals index slots, so deleting a picture never renumbers the shapes.

use super::{
    BlobPart, Change, Commit, Edit, ElementKind, Limits, PackURI, PictureFormat, PictureSpec,
    Placement, Result, ShapeSpec, invalid, objects, rt, unsupported_drawing,
};
use litchi_opc::package::BlobChange;
use std::collections::{BinaryHeap, HashMap, HashSet, VecDeque};
use std::ops::Range;

static EXTENSIONS: [&str; 6] = ["png", "jpeg", "gif", "bmp", "tiff", "svg"];

struct Anchor {
    span: Range<usize>,
    placement: Option<Placement>,
    replacement: Option<Vec<u8>>,
}

/// A single worksheet's drawing commands. Discard the batch on any error.
/// Removed media names and drawing ids can be reused immediately.
pub struct Batch {
    edit: Edit,
    drawing: PackURI,
    sheet: usize,
    strict: bool,
    limits: Limits,
    anchors: Vec<Anchor>,
    pictures: VecDeque<usize>,
    shapes: VecDeque<usize>,
    ids: BinaryHeap<(u32, usize)>,
    checked: bool,
    next_rel: usize,
    rels: litchi_opc::Relationships,
    changes: Vec<BlobChange>,
    media: HashSet<String>,
    next_media: [usize; 6],
    references: HashMap<String, usize>,
    owners: HashMap<String, usize>,
    bytes: usize,
    removed: usize,
}

impl Edit {
    /// Index the top-level picture and shape anchors of one worksheet.
    ///
    /// # Errors
    /// Returns the drawing editor's worksheet and markup errors.
    #[inline(never)]
    pub fn batch(mut self, sheet: usize) -> Result<Batch> {
        let drawing = self.drawing(sheet)?;
        let limits = Limits::from_source_limits(self.staged.opc().read_limits());
        let xml = self.staged.blob(&drawing)?;
        let mut pictures = VecDeque::new();
        let mut shapes = VecDeque::new();
        let mut anchors = Vec::new();
        let mut ids = BinaryHeap::new();
        for element in self.elements(sheet)? {
            match element.kind {
                ElementKind::Picture => pictures.push_back(anchors.len()),
                ElementKind::Shape => shapes.push_back(anchors.len()),
                _ => {},
            }
            let (span, id) = element.anchor(xml)?;
            ids.push((id, anchors.len()));
            anchors.push(Anchor {
                span,
                placement: element.placement,
                replacement: None,
            });
        }
        let rels = self.staged.opc().get_part(&drawing)?.rels();
        // The OPC allocator reserves numeric aliases such as rId01.
        if rels.iter().any(|r| r.r_id().starts_with("rId0")) {
            return Err(unsupported_drawing());
        }
        let mut references: HashMap<_, _> = rels.iter().map(|r| (r.r_id().to_owned(), 0)).collect();
        quotes(&mut references, xml, true);
        let mut owners = HashMap::new();
        for link in crate::part_edit::internal_links(self.staged.opc()) {
            if let Ok(target) = link.target_partname() {
                *owners
                    .entry(target.as_str().to_ascii_lowercase())
                    .or_default() += 1;
            }
        }
        Ok(Batch {
            bytes: xml.len(),
            strict: super::picture::strict_drawing(xml),
            ids,
            checked: false,
            next_rel: 1,
            rels: rels.clone(),
            changes: Vec::new(),
            next_media: [1; 6],
            media: self
                .staged
                .opc()
                .iter_parts()
                .map(|p| p.partname().as_str().to_ascii_lowercase())
                .collect(),
            edit: self,
            drawing,
            sheet,
            limits,
            anchors,
            pictures,
            shapes,
            references,
            owners,
            removed: 0,
        })
    }
}

// Match the full-part quoted-value test in objects::detach, including
// references inside unprojected anchors and extension content.
fn quotes(counts: &mut HashMap<String, usize>, data: &[u8], add: bool) {
    for value in data.split(|b| *b == b'"') {
        if let Ok(value) = std::str::from_utf8(value) {
            if let Some(n) = counts.get_mut(value) {
                *n = if add { *n + 1 } else { n.saturating_sub(1) };
            } else if add && value.starts_with("rId") {
                counts.insert(value.to_owned(), 1);
            }
        }
    }
}

impl Batch {
    fn next_id(&self) -> u32 {
        self.ids
            .peek()
            .map_or(1, |pair| pair.0)
            .saturating_add(1)
            .max(2)
    }

    fn indices(&self, kind: ElementKind) -> Result<&VecDeque<usize>> {
        match kind {
            ElementKind::Picture => Ok(&self.pictures),
            ElementKind::Shape => Ok(&self.shapes),
            _ => Err(unsupported_drawing()),
        }
    }

    /// Current count of pictures or shapes.
    #[must_use]
    pub fn count(&self, kind: ElementKind) -> usize {
        self.indices(kind).map_or(0, VecDeque::len)
    }

    fn anchor(&self, kind: ElementKind, index: usize) -> Result<&Anchor> {
        let slot = self
            .indices(kind)?
            .get(index)
            .ok_or_else(unsupported_drawing)?;
        Ok(&self.anchors[*slot])
    }

    /// Placement of the addressed picture or shape.
    #[must_use]
    pub fn placement(&self, kind: ElementKind, index: usize) -> Option<Placement> {
        self.anchor(kind, index).ok()?.placement
    }

    fn append(
        &mut self,
        kind: ElementKind,
        placement: Placement,
        fragment: String,
    ) -> Result<usize> {
        let fragment = super::picture::picture_markup(fragment, self.strict);
        if self.anchors.len() - self.removed >= self.limits.max_elements
            || fragment.len() > self.limits.max_drawing_bytes - self.bytes
        {
            return Err(unsupported_drawing());
        }
        self.ids.push((self.next_id(), self.anchors.len()));
        quotes(&mut self.references, fragment.as_bytes(), true);
        let slots = if kind == ElementKind::Picture {
            &mut self.pictures
        } else {
            &mut self.shapes
        };
        slots.push_back(self.anchors.len());
        self.bytes += fragment.len();
        self.anchors.push(Anchor {
            span: 0..0,
            placement: Some(placement),
            replacement: Some(fragment.into_bytes()),
        });
        Ok(slots.len() - 1)
    }

    /// Append a preset shape, returning its position among shapes.
    ///
    /// # Errors
    /// Returns the shape writer's errors.
    #[inline(never)]
    pub fn add_shape(&mut self, spec: &ShapeSpec) -> Result<usize> {
        spec.placement.validate()?;
        let fragment = objects::shape_fragment(spec, self.next_id(), &self.limits)?;
        self.append(ElementKind::Shape, spec.placement, fragment)
    }

    /// Append a picture, returning its position among pictures.
    ///
    /// # Errors
    /// Returns the picture writer's errors.
    #[inline(never)]
    pub fn add_picture(&mut self, spec: &PictureSpec) -> Result<usize> {
        objects::check_picture(spec, &self.limits)?;
        let id = self.image_part(&spec.extension, &spec.content_type, &spec.image)?;
        let preview = if spec.content_type == litchi_ooxml_common::picture::SVG {
            Some(self.image_part(
                "png",
                "image/png",
                litchi_ooxml_common::picture::TRANSPARENT_PNG,
            )?)
        } else {
            None
        };
        let fragment = objects::picture_with_preview(
            spec,
            self.next_id(),
            &id,
            preview.as_deref(),
            &self.limits,
        )?;
        self.append(ElementKind::Picture, spec.placement, fragment)
    }

    fn image_part(&mut self, ext: &str, mime: &str, data: &[u8]) -> Result<String> {
        let bucket = EXTENSIONS
            .iter()
            .position(|s| *s == ext)
            .ok_or_else(unsupported_drawing)?;
        let cursor = &mut self.next_media[bucket];
        let name = loop {
            if *cursor > 1_000_000 {
                return Err(unsupported_drawing());
            }
            let name = format!("/xl/media/image{cursor}.{ext}");
            *cursor += 1;
            if self.media.insert(name.clone()) {
                // A dangling link may already own the proposed name. Let the
                // ordinary relationship allocator decide whether to reuse it.
                if self.owners.get(&name).is_some_and(|n| *n != 0) {
                    return Err(unsupported_drawing());
                }
                break name;
            }
        };
        let media = PackURI::new(name).map_err(|_| unsupported_drawing())?;
        let id = loop {
            let id = format!("rId{}", self.next_rel);
            self.next_rel += 1;
            if self.rels.get(&id).is_none() {
                break id;
            }
        };
        self.rels.add_relationship(
            if self.strict {
                rt::STRICT_IMAGE
            } else {
                rt::IMAGE
            }
            .to_owned(),
            media.relative_ref(self.drawing.base_uri()),
            id.clone(),
            false,
        );
        let image = BlobPart::new(media.clone(), mime.to_owned(), data.to_vec());
        self.changes.push(BlobChange::Put(Box::new(image)));
        self.owners.insert(media.as_str().to_owned(), 1);
        Ok(id)
    }

    // Give the existing anchor writers a single-object part. Names on the
    // anchor still inherit their declarations from the original drawing.
    fn single(&self, kind: ElementKind, index: usize) -> Result<(Vec<u8>, Range<usize>)> {
        let anchor = self.anchor(kind, index)?;
        let xml = self.edit.staged.blob(&self.drawing)?;
        let data = anchor
            .replacement
            .as_deref()
            .unwrap_or(&xml[anchor.span.clone()]);
        let mut reader = quick_xml::Reader::from_reader(xml);
        loop {
            match reader.read_event().map_err(|_| unsupported_drawing())? {
                quick_xml::events::Event::Start(root) => {
                    let start = reader.buffer_position() as usize;
                    let mut one = xml[..start].to_vec();
                    one.extend_from_slice(data);
                    let end = one.len();
                    one.extend_from_slice(b"</");
                    one.extend_from_slice(root.name().as_ref());
                    one.push(b'>');
                    return Ok((one, start..end));
                },
                quick_xml::events::Event::Eof => return Err(unsupported_drawing()),
                _ => {},
            }
        }
    }

    /// Update an anchor in its current position.
    ///
    /// # Errors
    /// Returns the anchor writer's errors. Click relationships need the
    /// entire drawing and are edited separately.
    pub fn set(
        &mut self,
        kind: ElementKind,
        index: usize,
        change: &Change,
        format: &PictureFormat,
    ) -> Result<bool> {
        if format.hyperlink.is_some() {
            return Err(unsupported_drawing());
        }
        let (mut xml, range) = self.single(kind, index)?;
        let tail = xml.len() - range.end;
        let mut changed = false;
        if format != &PictureFormat::default() {
            if !self.checked {
                self.edit.checked_drawing(self.sheet)?;
                self.checked = true;
            }
            let rels = self.edit.staged.opc().get_part(&self.drawing)?.rels();
            if let Some((updated, _)) =
                objects::format_picture(&xml, rels, 0, format, &self.limits)?
            {
                xml = updated;
                changed = true;
            }
        }
        if change != &Change::default()
            && let Some(updated) = objects::change(&xml, kind, 0, change, &self.limits)?
        {
            xml = updated;
            changed = true;
        }
        if changed {
            let body = &xml[range.start..xml.len() - tail];
            let bytes = self.bytes - range.len() + body.len();
            if bytes > self.limits.max_drawing_bytes {
                return Err(unsupported_drawing());
            }
            let slot = self.indices(kind)?[index];
            let anchor = &mut self.anchors[slot];
            self.bytes = bytes;
            let old = anchor
                .replacement
                .as_deref()
                .unwrap_or(&self.edit.staged.blob(&self.drawing)?[anchor.span.clone()]);
            quotes(&mut self.references, old, false);
            quotes(&mut self.references, body, true);
            anchor.replacement = Some(body.to_vec());
            anchor.placement = change.placement.or(anchor.placement);
        }
        Ok(changed)
    }

    /// Detach an anchor and release its unreferenced images.
    ///
    /// # Errors
    /// Returns the anchor writer's errors for an invalid object.
    #[inline(never)]
    pub fn remove(&mut self, kind: ElementKind, index: usize) -> Result<()> {
        let (xml, range) = self.single(kind, index)?;
        let detached = objects::detach(&xml, kind, 0, &self.limits)?;
        quotes(&mut self.references, &xml[range.clone()], false);
        for id in detached.released {
            if self.references.get(&id).copied().unwrap_or(0) == 0 {
                self.release(&id)?;
            }
        }
        let slots = if kind == ElementKind::Picture {
            &mut self.pictures
        } else {
            &mut self.shapes
        };
        let slot = slots.remove(index).ok_or_else(unsupported_drawing)?;
        self.anchors[slot].replacement = Some(Vec::new());
        self.bytes -= range.len();
        self.removed += 1;
        while self.ids.peek().is_some_and(|&(_, slot)| {
            self.anchors
                .get(slot)
                .is_some_and(|a| a.replacement.as_ref().is_some_and(Vec::is_empty))
        }) {
            self.ids.pop();
        }
        Ok(())
    }

    fn release(&mut self, id: &str) -> Result<()> {
        let Some(rel) = self.rels.remove(id) else {
            return Ok(());
        };
        if let Some(n) = id.strip_prefix("rId").and_then(|n| n.parse::<usize>().ok()) {
            self.next_rel = self.next_rel.min(n.max(1));
        }
        if rel.is_external() {
            return Ok(());
        }
        let target = rel.target_partname()?;
        let name = target.as_str().to_ascii_lowercase();
        let count = self.owners.get_mut(&name).ok_or_else(unsupported_drawing)?;
        *count -= 1;
        if *count == 0 && self.media.remove(&name) {
            let stored = if let Some(part) = self.edit.staged.opc().part_metadata(&target) {
                if !part.rels().is_empty() {
                    return Err(unsupported_drawing());
                }
                let stored = part.partname().clone();
                self.edit.staged.touch(&stored);
                stored
            } else {
                target
            };
            self.changes.push(BlobChange::Remove(stored));
            if let Some((n, ext)) = name
                .strip_prefix("/xl/media/image")
                .and_then(|s| s.split_once('.'))
                && let Ok(n) = n.parse::<usize>()
                && let Some(i) = EXTENSIONS.iter().position(|&e| e == ext)
            {
                self.next_media[i] = self.next_media[i].min(n.max(1));
            }
        }
        Ok(())
    }

    /// Splice the resulting anchors and validate the package.
    ///
    /// # Errors
    /// Returns the drawing and package validation errors.
    pub fn commit(mut self) -> Result<Commit> {
        let xml = self.edit.staged.blob(&self.drawing)?;
        let mut data = Vec::with_capacity(self.bytes);
        let mut added = Vec::new();
        let mut start = 0;
        for a in self.anchors {
            if a.span.is_empty() {
                added.extend(a.replacement.unwrap_or_default());
            } else if let Some(body) = a.replacement {
                data.extend_from_slice(&xml[start..a.span.start]);
                data.extend(body);
                start = a.span.end;
            }
        }
        data.extend_from_slice(&xml[start..]);
        if !added.is_empty() {
            data = objects::append(
                &data,
                std::str::from_utf8(&added).map_err(|_| invalid("invalid anchor"))?,
                &self.limits,
            )?;
        }
        // One checked mutable graph borrow for the complete run. Acquiring
        // one per image would walk all preceding relationships every time.
        if data != xml || !self.changes.is_empty() {
            let opc = self.edit.staged.opc_mut()?;
            let part = opc.get_part_mut(&self.drawing)?;
            part.set_blob(data);
            *part.rels_mut() = self.rels;
            let added: Vec<_> = self
                .changes
                .iter()
                .filter_map(|c| match c {
                    BlobChange::Put(part) => Some(litchi_opc::Part::partname(&**part).clone()),
                    BlobChange::Remove(_) => None,
                })
                .collect();
            opc.change_blob_parts(self.changes);
            self.edit.staged.touch(&self.drawing);
            for name in added {
                if self.media.contains(&name.as_str().to_ascii_lowercase()) {
                    self.edit.staged.touch(&name);
                }
            }
        }
        self.edit.commit()
    }
}
