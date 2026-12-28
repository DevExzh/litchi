//! Stage picture resources once, including references to earlier additions.
use super::{DrawingSpec, Edit, FamilyResult, Resource, drawing::Placement, invalid_family};
use crate::document::{Addition, Package, rebuild_package, validate_resource_size};
use litchi_odf_common::media::authoring::allocate_picture_path_from;
use std::{collections::HashMap, sync::Arc};

/// Pictures to insert together in one worksheet, in command order.
#[derive(Debug, Default)]
pub struct PictureBatch {
    frames: Vec<(DrawingSpec, Placement)>,
    images: Vec<Resource>,
    paths: HashMap<String, usize>,
    bytes: HashMap<Arc<[u8]>, usize>,
    next: HashMap<String, u32>,
    staged: usize,
}

impl PictureBatch {
    /// Number of staged frames.
    #[must_use]
    pub fn len(&self) -> usize {
        self.frames.len()
    }

    /// Whether any frames have been staged.
    #[must_use]
    pub fn is_empty(&self) -> bool {
        self.frames.is_empty()
    }

    /// Resolve a reference to an earlier image in this batch.
    #[must_use]
    pub fn image(&self, path: &str) -> Option<&Resource> {
        self.images.get(*self.paths.get(path)?)
    }

    /// Queue a frame with a resource prepared by the source package.
    ///
    /// # Errors
    /// Returns an error for incompatible images or exhausted member names.
    pub fn push(
        &mut self,
        source: &Package,
        mut spec: DrawingSpec,
        placement: Placement,
        mut image: Resource,
    ) -> FamilyResult<()> {
        validate_resource_size(image.bytes.len(), source.limits())?;
        let path = image.path();
        if spec.image.as_deref() != Some(path) {
            return invalid_family("ODS drawing image and resource disagree");
        }
        let i = if let Some(&i) = self
            .paths
            .get(path)
            .filter(|&&i| Arc::ptr_eq(&self.images[i].bytes, &image.bytes))
        {
            i
        } else if self.paths.contains_key(path)
            && let Some(&i) = self.bytes.get(&image.bytes)
        {
            i
        } else {
            self.staged = self.staged.saturating_add(image.bytes.len());
            if self.staged > source.limits().max_package_bytes() {
                return invalid_family("picture resources exceed the package budget");
            }
            if self.paths.contains_key(path) {
                let Some((_, ext)) = path.rsplit_once('.') else {
                    return invalid_family("missing image extension");
                };
                let archive = source.package.package().package()?;
                image.path = allocate_picture_path_from(
                    ext,
                    self.next.entry(ext.to_owned()).or_default(),
                    |p| {
                        self.paths.contains_key(p)
                            || archive.has_file(p)
                            || archive.manifest().entries.contains_key(p)
                    },
                )?;
            }
            let i = self.images.len();
            self.paths.insert(image.path.clone(), i);
            self.bytes.insert(image.bytes.clone(), i);
            self.images.push(image);
            i
        };
        spec.image = Some(self.images[i].path.clone());
        self.frames.push((spec, placement));
        Ok(())
    }
}

impl Edit {
    /// Insert pictures and return each position at insertion and after the run.
    ///
    /// # Errors
    /// Returns an error for invalid placements, resources or a failed publication.
    pub fn add_sheet_pictures(
        &mut self,
        sheet: &str,
        batch: PictureBatch,
    ) -> FamilyResult<Vec<(usize, usize)>> {
        self.require_drawing_prefixes()?;
        let mut additions = Vec::new();
        for image in batch.images {
            validate_resource_size(image.bytes.len(), self.before.limits)?;
            if self.package.package().has_file(image.path())? {
                if self
                    .package
                    .package()
                    .package()?
                    .manifest()
                    .get_media_type(image.path())
                    != Some(image.media_type())
                    || self.package.package().get_file(image.path())? != image.as_bytes()
                {
                    return invalid_family("ODS resource destination is not equivalent");
                }
            } else {
                additions.push(Addition {
                    path: image.path,
                    media_type: image.media_type,
                    bytes: image.bytes.to_vec(),
                });
            }
        }
        // Each single put inserts its member ahead of prior package members.
        additions.reverse();
        let bytes;
        let source = if additions.is_empty() {
            self.candidate.as_slice()
        } else {
            bytes = rebuild_package(
                self.package.package(),
                self.package.content_xml(),
                additions,
                Vec::new(),
                Vec::<String>::new(),
                Vec::<String>::new(),
            )?;
            &bytes
        };
        let (out, positions) = super::drawing::pictures::insert(
            source,
            sheet,
            &batch.frames,
            self.before.limits.package_bytes,
        )?;
        self.stage_spliced("drawing.add", sheet, out)?;
        Ok(positions)
    }
}
