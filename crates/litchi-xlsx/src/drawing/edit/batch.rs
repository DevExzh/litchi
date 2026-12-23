//! Keep original anchor spans stable while editing one drawing. Object
//! ordinals index slots, so deleting a picture never renumbers the shapes.

use super::{
    BlobPart, Change, Commit, Edit, ElementKind, Limits, PackURI, PictureFormat, PictureSpec,
    Placement, Result, ShapeSpec, invalid, objects, rt, unsupported_drawing,
};
use std::collections::{HashSet, VecDeque};
use std::ops::Range;

struct Anchor {
    span: Range<usize>,
    placement: Option<Placement>,
    replacement: Option<Vec<u8>>,
}

/// A single worksheet's drawing commands. An error discards the run at the
/// caller. Removals are last so later additions can reuse freed media names
/// and object ids in a fresh run.
pub struct Batch {
    edit: Edit,
    drawing: PackURI,
    sheet: usize,
    strict: bool,
    limits: Limits,
    anchors: Vec<Anchor>,
    pictures: VecDeque<usize>,
    shapes: VecDeque<usize>,
    next_id: u32,
    next_rel: usize,
    media: HashSet<String>,
    next_media: [usize; 5],
    released: HashSet<String>,
    bytes: usize,
    removed: usize,
}

impl Edit {
    /// Index the top-level picture and shape anchors of one worksheet.
    ///
    /// # Errors
    /// Returns the drawing editor's worksheet and markup errors.
    pub fn batch(mut self, sheet: usize) -> Result<Batch> {
        let drawing = self.drawing(sheet)?;
        let limits = Limits::from_source_limits(self.staged.opc().read_limits());
        let xml = self.staged.blob(&drawing)?;
        let mut pictures = VecDeque::new();
        let mut shapes = VecDeque::new();
        let mut anchors = Vec::new();
        for element in self.elements(sheet)? {
            match element.kind {
                ElementKind::Picture => pictures.push_back(anchors.len()),
                ElementKind::Shape => shapes.push_back(anchors.len()),
                _ => {},
            }
            anchors.push(Anchor {
                span: element.anchor_span(),
                placement: element.placement,
                replacement: None,
            });
        }
        Ok(Batch {
            bytes: xml.len(),
            strict: super::picture::strict_drawing(xml),
            next_id: objects::next_id(xml, &limits)?,
            next_rel: 1,
            next_media: [1; 5],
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
            released: HashSet::new(),
            removed: 0,
        })
    }
}

impl Batch {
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
        if self.removed != 0
            || self.anchors.len() >= self.limits.max_elements
            || fragment.len() > self.limits.max_drawing_bytes - self.bytes
        {
            return Err(unsupported_drawing());
        }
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
        self.next_id = self.next_id.saturating_add(1);
        Ok(slots.len() - 1)
    }

    /// Append a preset shape, returning its position among shapes.
    ///
    /// # Errors
    /// Returns the shape writer's errors or refuses an add after removal.
    pub fn add_shape(&mut self, spec: &ShapeSpec) -> Result<usize> {
        spec.placement.validate()?;
        let fragment = objects::shape_fragment(spec, self.next_id, &self.limits)?;
        self.append(ElementKind::Shape, spec.placement, fragment)
    }

    /// Append a picture, returning its position among pictures.
    ///
    /// # Errors
    /// Returns the picture writer's errors or refuses an add after removal.
    pub fn add_picture(&mut self, spec: &PictureSpec) -> Result<usize> {
        objects::check_picture(spec, &self.limits)?;
        let ext = &spec.extension;
        let bucket = ["png", "jpeg", "gif", "bmp", "tiff"]
            .iter()
            .position(|s| s == ext)
            .ok_or_else(unsupported_drawing)?;
        let cursor = &mut self.next_media[bucket];
        let name = loop {
            if *cursor > 1_000_000 {
                return Err(unsupported_drawing());
            }
            let name = format!("/xl/media/image{cursor}.{ext}");
            *cursor += 1;
            if self.media.insert(name.clone()) {
                break name;
            }
        };
        let media = PackURI::new(name).map_err(|_| unsupported_drawing())?;
        let opc = self.edit.staged.opc_mut()?;
        let part = opc.get_part_mut(&self.drawing)?;
        let id = loop {
            let id = format!("rId{}", self.next_rel);
            self.next_rel += 1;
            if part.rels().get(&id).is_none() {
                break id;
            }
        };
        let fragment = objects::picture_fragment(spec, self.next_id, &id, &self.limits)?;
        part.rels_mut().add_relationship(
            if self.strict {
                rt::STRICT_IMAGE
            } else {
                rt::IMAGE
            }
            .to_owned(),
            media.relative_ref(self.drawing.base_uri()),
            id,
            false,
        );
        opc.add_part(Box::new(BlobPart::new(
            media.clone(),
            spec.content_type.clone(),
            spec.image.clone(),
        )));
        self.edit.staged.touch(&media);
        self.append(ElementKind::Picture, spec.placement, fragment)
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
        if self.removed != 0 || format.hyperlink.is_some() {
            return Err(unsupported_drawing());
        }
        let (mut xml, range) = self.single(kind, index)?;
        let tail = xml.len() - range.end;
        let mut changed = false;
        if format != &PictureFormat::default() {
            self.edit.checked_drawing(self.sheet)?;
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
            self.bytes = self.bytes - range.len() + body.len();
            if self.bytes > self.limits.max_drawing_bytes {
                return Err(unsupported_drawing());
            }
            let slot = self.indices(kind)?[index];
            let anchor = &mut self.anchors[slot];
            anchor.replacement = Some(body.to_vec());
            anchor.placement = change.placement.or(anchor.placement);
        }
        Ok(changed)
    }

    /// Detach an anchor. Cleanup of unreferenced images happens at commit.
    ///
    /// # Errors
    /// Returns the anchor writer's errors for an invalid object.
    pub fn remove(&mut self, kind: ElementKind, index: usize) -> Result<()> {
        let (xml, range) = self.single(kind, index)?;
        let detached = objects::detach(&xml, kind, 0, &self.limits)?;
        self.released.extend(detached.released);
        let slots = if kind == ElementKind::Picture {
            &mut self.pictures
        } else {
            &mut self.shapes
        };
        let slot = slots.remove(index).ok_or_else(unsupported_drawing)?;
        self.anchors[slot].replacement = Some(Vec::new());
        self.bytes -= range.len();
        self.removed += 1;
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
        if !self.released.is_empty() {
            for word in data.split(|b| *b == b'"') {
                if let Ok(word) = std::str::from_utf8(word) {
                    self.released.remove(word);
                }
            }
            let opc = self.edit.staged.opc_mut()?;
            let part = opc.get_part_mut(&self.drawing)?;
            let mut targets = Vec::new();
            for id in self.released {
                if let Some(rel) = part.rels_mut().remove(&id)
                    && !rel.is_external()
                    && let Ok(target) = rel.target_partname()
                {
                    targets.push(target);
                }
            }
            let linked: HashSet<_> = crate::part_edit::internal_links(opc)
                .filter_map(|r| r.target_partname().ok())
                .map(|p| p.as_str().to_ascii_lowercase())
                .collect();
            for target in targets {
                if !linked.contains(&target.as_str().to_ascii_lowercase())
                    && let Some(part) = self.edit.staged.opc().part_metadata(&target)
                {
                    let stored = part.partname().clone();
                    self.edit.staged.opc_mut()?.remove_part(&stored);
                    self.edit.staged.touch(&stored);
                }
            }
        }
        self.edit.staged.replace_blob(&self.drawing, data)?;
        self.edit.commit()
    }
}
