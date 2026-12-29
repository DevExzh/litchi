//! Contextual authoring operations for the PPT semantic writer model.

#[cfg(feature = "encryption")]
use super::WriterEncryption;
use super::{
    Builder, HyperlinkCollection, Pictures, PositionedMedia, ShapeProperties, ShapeType,
    TextAlignment, WritableGroup, WritableGroupChild, WritableShape, WritableSlide, WriteError,
    WriterModifyPassword,
};
use crate::animation::AnimationInfo;
use crate::embedded::object::ObjectSubtype;
#[cfg(feature = "encryption")]
use crate::encryption::{EncryptionEntropy, EncryptionProfile, validate_writer_password};
use crate::font::{
    EmbeddedFont, Facet as FontFacet, Font, FontCollection, FontCollections, FontEmbeddingFlags,
    Scope as FontScope,
};
use crate::header_footer::{
    HeaderFooter, HeaderFooterParent, HeaderFooterParentOrdinal, HeaderFooterScope,
};
use crate::modify_password::{ModifyPassword, validate_value as validate_modify_password};
use crate::transition::TransitionInfo;
use crate::writer::blip::{Id as PictureId, Kind as PictureKind};
use crate::writer::chart::{Chart, PositionedChart, PositionedOle};
use crate::writer::comments::SlideComment;
use crate::writer::core::codec::sound_collection_error;
use crate::writer::custom_shows::CustomShow;
use crate::writer::escher::{ChildAnchor, EscherSpgrData, FreeformGeometry};
use crate::writer::hyperlink::Hyperlink;
use crate::writer::notes::NotesPage;
use crate::writer::shape_options::ShapeOptions;
use crate::writer::shape_style::{ArrowStyle, FillStyle, LineStyleConfig, ShapeStyle};
use crate::writer::slide_timing::SlideTiming;
use crate::writer::smart_tags::{SmartTagDefinition, SmartTagIndex};
use crate::writer::table::{PositionedTable, Table};
use crate::writer::text_format::{FontEntity, Paragraph, TextAlign};
use litchi_core::unit::pt_to_emu_i32;
use std::collections::BTreeMap;
use std::sync::Arc;
use zeroize::Zeroizing;

impl ShapeProperties {
    /// Check the dimensions and the OfficeArt geometry of this shape.
    ///
    /// # Errors
    ///
    /// Returns an error for negative dimensions or invalid freeform geometry.
    pub fn validate(&self) -> Result<(), WriteError> {
        if self.width < 0 || self.height < 0 {
            return Err(WriteError::InvalidData(
                "shape dimensions must not be negative".to_string(),
            ));
        }
        if let Some(geometry) = &self.freeform_geometry {
            geometry.validate()?;
        } else if self.shape_type == ShapeType::Freeform {
            return Err(WriteError::InvalidData(
                "freeform shapes require explicit geometry".to_string(),
            ));
        }
        Ok(())
    }
}

fn master_bounds(
    x: i32,
    y: i32,
    width: i32,
    height: i32,
) -> Result<(i32, i32, i32, i32), WriteError> {
    if width <= 0 || height <= 0 {
        return Err(WriteError::InvalidData(
            "master decoration dimensions must be positive".into(),
        ));
    }
    let right = i64::from(x) + i64::from(width);
    let bottom = i64::from(y) + i64::from(height);
    let to_master = |value: i64| {
        value
            .checked_mul(8)
            .and_then(|value| i32::try_from(value).ok())
            .ok_or_else(|| {
                WriteError::InvalidData(
                    "master decoration coordinates exceed the PowerPoint range".into(),
                )
            })
    };
    let left = to_master(i64::from(x))?;
    let top = to_master(i64::from(y))?;
    let right = to_master(right)?;
    let bottom = to_master(bottom)?;
    if right <= left || bottom <= top {
        return Err(WriteError::InvalidData(
            "master decoration bounds must have positive extent".into(),
        ));
    }
    Ok((left, top, right, bottom))
}

impl Builder {
    /// Create a new PPT writer with standard 4:3 slide dimensions
    #[must_use]
    pub fn new() -> Self {
        Self::with_dimensions(9_144_000, 6_858_000) // 10" x 7.5" in EMUs
    }

    /// Create a new PPT writer with widescreen 16:9 dimensions
    #[must_use]
    pub fn new_widescreen() -> Self {
        Self::with_dimensions(9_144_000, 5_143_500) // 10" x 5.625" in EMUs
    }

    /// Create a new PPT writer with custom dimensions
    ///
    /// # Arguments
    ///
    /// * `width` - Slide width in EMUs (914400 EMUs = 1 inch)
    /// * `height` - Slide height in EMUs
    #[must_use]
    pub fn with_dimensions(width: i32, height: i32) -> Self {
        Self {
            slides: Vec::new(),
            master_count: 1,
            master_drawings: vec![1],
            next_drawing: 2,
            free_drawings: Vec::new(),
            master_shapes: vec![None],
            title_parents: vec![None],
            master_header_footers: vec![None],
            master_content: vec![Vec::new()],
            properties: litchi_ole_common::property_set::SummaryProperties::new(),
            slide_width: width,
            slide_height: height,
            blip_store: Pictures::new(),
            hyperlinks: HyperlinkCollection::new(),
            fonts: default_font_collections(),
            sound_resources: BTreeMap::new(),
            next_sound_resource_id: 21,
            custom_shows: Vec::new(),
            smart_tags: Vec::new(),
            slide_view_info: None,
            notes_view_info: None,
            presentation_header_footer: None,
            notes_and_handouts_header_footer: None,
            main_master_header_footer: None,
            #[cfg(feature = "encryption")]
            encryption: None,
            #[cfg(feature = "encryption")]
            encryption_entropy: None,
            modify_password: None,
            vba_project: None,
            active_group_slide: None,
            active_group_path: Vec::new(),
        }
    }

    /// Protect the generated presentation with `CryptoAPI` password-to-open encryption.
    ///
    /// Validation is atomic: invalid input leaves any previous setting unchanged.
    ///
    /// # Errors
    ///
    /// Returns an error if the operation fails.
    #[cfg(feature = "encryption")]
    pub fn set_password(
        &mut self,
        password: impl Into<String>,
        profile: EncryptionProfile,
    ) -> Result<(), WriteError> {
        let protected_password = Zeroizing::new(password.into());
        validate_writer_password(profile, protected_password.as_str())
            .map_err(WriteError::InvalidData)?;
        self.encryption = Some(WriterEncryption {
            profile,
            password: protected_password,
        });
        Ok(())
    }

    /// Supply one-use salt and verifier bytes for a subsequent encrypted build.
    ///
    /// PPT CryptoAPI RC4 authoring never consults ambient randomness. The token
    /// is consumed by the next encrypted build attempt, including attempts
    /// that fail during validation or package admission. Plain builds leave a
    /// pending token untouched.
    #[cfg(feature = "encryption")]
    pub fn set_encryption_entropy(&mut self, entropy: EncryptionEntropy) {
        self.encryption_entropy = Some(entropy);
    }

    /// Remove password-to-open protection and wipe the stored password.
    #[cfg(feature = "encryption")]
    pub fn clear_password(&mut self) {
        self.encryption = None;
    }

    /// Return the configured encryption profile without exposing the password.
    #[cfg(feature = "encryption")]
    #[must_use]
    pub fn encryption_profile(&self) -> Option<EncryptionProfile> {
        self.encryption.as_ref().map(|value| value.profile)
    }

    /// Configure a complete inert VBA project with safe limits and zlib storage.
    ///
    /// # Errors
    ///
    /// Returns an error if the operation fails.
    #[cfg(feature = "vba-inspection")]
    pub fn set_vba(&mut self, project: litchi_vba::build::Project) -> Result<(), WriteError> {
        self.set_vba_with(
            project,
            &litchi_vba::Limits::default(),
            crate::VbaProjectCompression::Zlib,
        )
    }

    /// Configure a complete inert VBA project with explicit limits and storage.
    ///
    /// The inner CFB and optional outer zlib stream are fully serialized before
    /// writer state changes. Module source is never compiled or executed.
    ///
    /// # Errors
    ///
    /// Returns an error if the operation fails.
    #[cfg(feature = "vba-inspection")]
    pub fn set_vba_with(
        &mut self,
        project: litchi_vba::build::Project,
        limits: &litchi_vba::Limits,
        compression: crate::VbaProjectCompression,
    ) -> Result<(), WriteError> {
        let payload = project.finish(limits)?;
        self.put_vba_with(payload, compression)
    }

    /// Configure an already validated inert VBA project using zlib storage.
    ///
    /// # Errors
    ///
    /// Returns an error if the operation fails.
    #[cfg(feature = "vba-inspection")]
    pub fn put_vba(&mut self, payload: litchi_vba::Payload) -> Result<(), WriteError> {
        self.put_vba_with(payload, crate::VbaProjectCompression::Zlib)
    }

    /// Configure an already validated inert VBA project with explicit storage.
    ///
    /// Import standalone CFB bytes through [`litchi_vba::Payload::read`] first.
    ///
    /// # Errors
    ///
    /// Returns an error if the operation fails.
    #[cfg(feature = "vba-inspection")]
    pub fn put_vba_with(
        &mut self,
        payload: litchi_vba::Payload,
        compression: crate::VbaProjectCompression,
    ) -> Result<(), WriteError> {
        use std::io::Write;

        let cfb = payload.into_bytes();
        let storage = match compression {
            crate::VbaProjectCompression::Uncompressed => {
                crate::embedded::storage::Storage::uncompressed(
                    crate::embedded::storage::Kind::VbaProject,
                    cfb,
                )
                .map_err(|error| WriteError::InvalidData(error.to_string()))?
            },
            crate::VbaProjectCompression::Zlib => {
                let uncompressed_len = u32::try_from(cfb.len()).map_err(|_err| {
                    WriteError::InvalidData(
                        "PowerPoint VBA project CFB exceeds the 32-bit size limit".to_string(),
                    )
                })?;
                let mut encoder =
                    flate2::write::ZlibEncoder::new(Vec::new(), flate2::Compression::default());
                encoder.write_all(&cfb)?;
                let data = encoder.finish()?;
                crate::embedded::storage::Storage::compressed(
                    crate::embedded::storage::Kind::VbaProject,
                    uncompressed_len,
                    data,
                )
                .map_err(|error| WriteError::InvalidData(error.to_string()))?
            },
        };
        storage
            .to_record_bytes()
            .map_err(|error| WriteError::InvalidData(error.to_string()))?;
        self.vba_project = Some(storage);
        Ok(())
    }

    /// Remove the configured VBA project and its persisted metadata.
    #[cfg(feature = "vba-inspection")]
    pub fn clear_vba(&mut self) {
        self.vba_project = None;
    }

    /// Whether a complete VBA project is configured for output.
    #[cfg(feature = "vba-inspection")]
    #[must_use]
    pub fn has_vba(&self) -> bool {
        self.vba_project.is_some()
    }

    /// Set the inert password required by `PowerPoint` to modify the presentation.
    ///
    /// The secret is stored in zeroizing memory. Password-to-open encryption
    /// must also be configured before the presentation can be written.
    /// Validation is atomic and does not replace an existing valid value.
    ///
    /// # Errors
    ///
    /// Returns an error if the operation fails.
    pub fn set_modify_password(&mut self, password: impl Into<String>) -> Result<(), WriteError> {
        let protected_password = Zeroizing::new(password.into());
        validate_modify_password(protected_password.as_str())
            .map_err(|error| WriteError::InvalidData(error.to_string()))?;
        self.modify_password = Some(WriterModifyPassword {
            password: protected_password,
        });
        Ok(())
    }

    /// Remove the modify-password atom and wipe the stored secret.
    pub fn clear_modify_password(&mut self) {
        self.modify_password = None;
    }

    /// Add a document-wide `PowerPoint` 11 smart tag and return its zero-based index.
    ///
    /// The returned index can be attached to one or more rich-text runs with
    /// [`crate::writer::text_format::TextRun::with_smart_tag`].
    ///
    /// # Errors
    ///
    /// Returns an error if the operation fails.
    pub fn add_smart_tag(
        &mut self,
        definition: SmartTagDefinition,
    ) -> Result<SmartTagIndex, WriteError> {
        crate::writer::smart_tags::validate_definition(&definition)?;
        let index = u32::try_from(self.smart_tags.len()).map_err(|_err| {
            WriteError::InvalidData("PowerPoint smart-tag count exceeds u32".to_string())
        })?;
        self.smart_tags.push(definition);
        Ok(SmartTagIndex::new(index))
    }

    /// Return the number of document-wide smart tags.
    #[must_use]
    pub fn smart_tag_count(&self) -> usize {
        self.smart_tags.len()
    }

    /// Return the configured value through the redacted typed password model.
    #[must_use]
    pub fn modify_password(&self) -> Option<ModifyPassword> {
        self.modify_password
            .as_ref()
            .and_then(|value| ModifyPassword::new(value.password.as_str()).ok())
    }
}

impl Builder {
    fn allocate_drawing(&mut self) -> Result<u32, WriteError> {
        if let Some(id) = self.free_drawings.pop() {
            return Ok(id);
        }
        if self.next_drawing > 0x0fff {
            return Err(WriteError::InvalidData(
                "OfficeArt drawing identifiers are exhausted".into(),
            ));
        }
        let id = self.next_drawing;
        self.next_drawing += 1;
        Ok(id)
    }

    /// Add a new blank slide
    ///
    /// # Returns
    ///
    /// * `Result<usize, WriteError>` - Slide index or error
    ///
    /// # Errors
    ///
    /// Returns an error if the operation fails.
    pub fn add_slide(&mut self) -> Result<usize, WriteError> {
        let index = self.slides.len();
        let drawing_id = self.allocate_drawing()?;
        self.slides.push(WritableSlide {
            drawing_id,
            master_index: 0,
            layout: crate::writer::spec::SlideLayoutType::Blank,
            layout_placeholders: [0; 8],
            show_master_shapes: true,
            background: None,
            animation_tree: Vec::new(),
            animation_builds: Vec::new(),
            shapes: Vec::new(),
            groups: Vec::new(),
            tables: Vec::new(),
            charts: Vec::new(),
            ole_objects: Vec::new(),
            media_objects: Vec::new(),
            notes: None,
            notes_page: None,
            comments: Vec::new(),
            timing: None,
            transition: None,
            transition_sound: None,
            header_footer: None,
        });
        Ok(index)
    }

    /// Return the number of top-level OfficeArt shapes currently authored on a slide.
    ///
    /// Groups, tables, charts and media frames are separate native containers
    /// and are intentionally not included in this count.
    pub fn slide_shape_count(&self, slide: usize) -> Result<usize, WriteError> {
        self.slides
            .get(slide)
            .map(|slide| slide.shapes.len())
            .ok_or_else(|| WriteError::InvalidData(format!("Slide {slide} does not exist")))
    }

    /// The OfficeArt identifier of an ordinary top-level shape in the current drawing layout.
    /// The identifier follows the shape when slides move or masters are added.
    ///
    /// # Errors
    ///
    /// Returns an error for an unknown shape or an unrepresentable identifier.
    pub fn slide_shape_id(&self, slide: usize, shape: usize) -> Result<u32, WriteError> {
        if shape >= self.slide_shape_count(slide)? {
            return Err(WriteError::InvalidData(
                "animation target is outside the slide drawing".into(),
            ));
        }
        u32::try_from(shape)
            .ok()
            .and_then(|index| {
                (self.slides[slide].drawing_id << 10)
                    .checked_add(2)?
                    .checked_add(index)
            })
            .ok_or_else(|| {
                WriteError::InvalidData("slide shape identifier exceeds the OfficeArt range".into())
            })
    }

    /// Set the PowerPoint 2002 timing tree of a slide ([MS-PPT] 2.8.15).
    ///
    /// # Errors
    ///
    /// Returns an error for an unknown slide or invalid timing records.
    pub fn set_animation_tree(
        &mut self,
        slide: usize,
        tree: &crate::animation::ExtendedTimeNode,
    ) -> Result<(), WriteError> {
        let item = self
            .slides
            .get_mut(slide)
            .ok_or_else(|| WriteError::InvalidData(format!("Slide {slide} does not exist")))?;
        item.animation_tree = crate::animation::writer::write_extended_time_node(tree)
            .map_err(|e| WriteError::InvalidData(e.to_string()))?;
        Ok(())
    }

    /// Set the slide's native PowerPoint 2002 build list ([MS-PPT] 2.8.2).
    ///
    /// # Errors
    ///
    /// Returns an error for an unknown slide or invalid build records.
    pub fn set_animation_builds(
        &mut self,
        slide: usize,
        builds: &crate::animation::BuildList,
    ) -> Result<(), WriteError> {
        let item = self
            .slides
            .get_mut(slide)
            .ok_or_else(|| WriteError::InvalidData(format!("Slide {slide} does not exist")))?;
        item.animation_builds = crate::animation::writer::write_build_list(builds)
            .map_err(|e| WriteError::InvalidData(e.to_string()))?;
        Ok(())
    }

    /// Add an independent main-master draft and return its zero-based handle.
    pub fn add_master(&mut self) -> Result<usize, WriteError> {
        let index = self.master_count;
        let drawing = self.allocate_drawing()?;
        self.master_drawings.push(drawing);
        self.master_count = self
            .master_count
            .checked_add(1)
            .ok_or_else(|| WriteError::InvalidData("master count overflows".into()))?;
        self.master_header_footers.push(None);
        self.master_content.push(Vec::new());
        self.master_shapes.push(None);
        self.title_parents.push(None);
        Ok(index)
    }

    /// Set the typed header/footer record carried by one main master.
    pub fn set_master_header_footer(
        &mut self,
        master: usize,
        value: HeaderFooter,
    ) -> Result<(), WriteError> {
        let slot = self
            .master_header_footers
            .get_mut(master)
            .ok_or_else(|| WriteError::InvalidData(format!("Master {master} does not exist")))?;
        *slot = Some(value);
        Ok(())
    }

    /// Add a visible text decoration to one main master. Coordinates are in
    /// points and are encoded in the native master coordinate space.
    pub fn add_master_text_box(
        &mut self,
        master: usize,
        x: i32,
        y: i32,
        width: i32,
        height: i32,
        text: impl Into<String>,
    ) -> Result<(), WriteError> {
        let content = self
            .master_content
            .get_mut(master)
            .ok_or_else(|| WriteError::InvalidData(format!("Master {master} does not exist")))?;
        let (left, top, right, bottom) = master_bounds(x, y, width, height)?;
        content.push(crate::writer::master_drawing::MasterContent::Text(
            crate::writer::master_drawing::MasterTextBox {
                left,
                top,
                right,
                bottom,
                text: text.into(),
            },
        ));
        Ok(())
    }

    /// Add a native picture decoration to one main master.
    pub fn add_master_picture(
        &mut self,
        master: usize,
        x: i32,
        y: i32,
        width: i32,
        height: i32,
        image_data: Vec<u8>,
        kind: PictureKind,
    ) -> Result<(), WriteError> {
        if master >= self.master_content.len() {
            return Err(WriteError::InvalidData(format!(
                "Master {master} does not exist"
            )));
        }
        let (left, top, right, bottom) = master_bounds(x, y, width, height)?;
        let blip_id = self.add_picture_data_as(image_data, kind)?;
        self.push_master_picture_id(master, left, top, right, bottom, blip_id)
    }

    /// Add a native picture decoration referring to an existing validated BLIP.
    pub fn add_master_picture_id(
        &mut self,
        master: usize,
        x: i32,
        y: i32,
        width: i32,
        height: i32,
        blip_id: PictureId,
    ) -> Result<(), WriteError> {
        let (left, top, right, bottom) = master_bounds(x, y, width, height)?;
        self.push_master_picture_id(master, left, top, right, bottom, blip_id)
    }

    fn push_master_picture_id(
        &mut self,
        master: usize,
        left: i32,
        top: i32,
        right: i32,
        bottom: i32,
        blip_id: PictureId,
    ) -> Result<(), WriteError> {
        if master >= self.master_content.len() {
            return Err(WriteError::InvalidData(format!(
                "Master {master} does not exist"
            )));
        }
        if right <= left || bottom <= top {
            return Err(WriteError::InvalidData(
                "master decoration bounds must have positive extent".into(),
            ));
        }
        let raw = usize::from(blip_id.get());
        if raw == 0 || raw > self.blip_store.len() {
            return Err(WriteError::InvalidData(
                "master picture ID does not refer to a registered BLIP".into(),
            ));
        }
        let content = self
            .master_content
            .get_mut(master)
            .ok_or_else(|| WriteError::InvalidData(format!("Master {master} does not exist")))?;
        content.push(crate::writer::master_drawing::MasterContent::Picture(
            crate::writer::master_drawing::MasterPicture {
                left,
                top,
                right,
                bottom,
                blip_id: u32::from(blip_id),
            },
        ));
        Ok(())
    }

    /// Set the slide's own background fill. Passing `None` restores master inheritance.
    ///
    /// # Errors
    ///
    /// Returns an error for an unknown slide or picture identifier.
    pub fn set_slide_background(
        &mut self,
        slide: usize,
        fill: Option<FillStyle>,
    ) -> Result<(), WriteError> {
        if let Some(id) = fill.as_ref().and_then(|style| style.picture_index)
            && usize::from(id.get()) > self.blip_store.len()
        {
            return Err(WriteError::InvalidData(
                "background picture is not registered".into(),
            ));
        }
        self.slides
            .get_mut(slide)
            .ok_or_else(|| WriteError::InvalidData(format!("Slide {slide} does not exist")))?
            .background = fill;
        Ok(())
    }

    /// Add a title master linked to an existing main master.
    ///
    /// # Errors
    ///
    /// Returns an error for an unknown parent or a parent that is itself a title master.
    pub fn add_title_master(&mut self, parent: usize) -> Result<usize, WriteError> {
        if self.title_parents.get(parent) != Some(&None) {
            return Err(WriteError::InvalidData(
                "a title master requires a main master".into(),
            ));
        }
        let master = self.add_master()?;
        self.title_parents[master] = Some(parent);
        self.master_shapes[master] = Some(Vec::new());
        Ok(master)
    }

    /// Supply a master's ordered shapes, including its placeholder shapes.
    /// Text and picture decorations added separately follow this drawing.
    ///
    /// # Errors
    ///
    /// Returns an error for an unknown master, a negative extent or invalid freeform geometry.
    pub fn set_master_shapes(
        &mut self,
        master: usize,
        shapes: Vec<(ShapeProperties, ShapeOptions)>,
    ) -> Result<(), WriteError> {
        let slot = self
            .master_shapes
            .get_mut(master)
            .ok_or_else(|| WriteError::InvalidData(format!("Master {master} does not exist")))?;
        let converted = shapes
            .into_iter()
            .map(|(properties, options)| {
                properties.validate()?;
                Ok(WritableShape {
                    properties,
                    options,
                    animation_info: None,
                })
            })
            .collect::<Result<Vec<_>, WriteError>>()?;
        *slot = Some(converted);
        Ok(())
    }

    /// Set the slide layout geometry, placeholder types and master shape visibility.
    ///
    /// # Errors
    ///
    /// Returns an error for an unknown slide.
    pub fn set_slide_layout(
        &mut self,
        slide: usize,
        layout: crate::writer::spec::SlideLayoutType,
        placeholders: [u8; 8],
        show_master_shapes: bool,
    ) -> Result<(), WriteError> {
        if !layout.accepts_slide_placeholders(&placeholders) {
            return Err(WriteError::InvalidData(
                "placeholder hints do not match the slide layout".into(),
            ));
        }
        let item = self
            .slides
            .get_mut(slide)
            .ok_or_else(|| WriteError::InvalidData(format!("Slide {slide} does not exist")))?;
        item.layout = layout;
        item.layout_placeholders = placeholders;
        item.show_master_shapes = show_master_shapes;
        Ok(())
    }

    /// Attach a slide to one of the typed main-master drafts.
    pub fn set_slide_master(&mut self, slide: usize, master: usize) -> Result<(), WriteError> {
        if master >= self.master_count {
            return Err(WriteError::InvalidData(format!(
                "Master {master} does not exist"
            )));
        }
        let slide_data = self
            .slides
            .get_mut(slide)
            .ok_or_else(|| WriteError::InvalidData(format!("Slide {slide} does not exist")))?;
        slide_data.master_index = master;
        Ok(())
    }

    /// Delete a slide
    ///
    /// # Arguments
    ///
    /// * `index` - Slide index (0-based)
    ///
    /// # Errors
    ///
    /// Returns an error if the operation fails.
    pub fn delete_slide(&mut self, index: usize) -> Result<(), WriteError> {
        if index >= self.slides.len() {
            return Err(WriteError::InvalidData(format!(
                "Slide {index} does not exist"
            )));
        }
        self.free_drawings
            .push(self.slides.remove(index).drawing_id);
        self.reindex_slide_header_footers();
        Ok(())
    }

    /// Move a slide to a new position
    ///
    /// # Arguments
    ///
    /// * `from_index` - Current slide index
    /// * `to_index` - New slide index
    ///
    /// # Errors
    ///
    /// Returns an error if the operation fails.
    pub fn move_slide(&mut self, from_index: usize, to_index: usize) -> Result<(), WriteError> {
        if from_index >= self.slides.len() || to_index >= self.slides.len() {
            return Err(WriteError::InvalidData("Invalid slide index".to_string()));
        }

        let slide = self.slides.remove(from_index);
        self.slides.insert(to_index, slide);
        self.reindex_slide_header_footers();
        Ok(())
    }

    fn validated_header_footer(
        mut value: HeaderFooter,
        scope: HeaderFooterScope,
    ) -> Result<HeaderFooter, WriteError> {
        value.scope = scope;
        value
            .to_record_bytes()
            .map_err(|error| WriteError::InvalidData(error.to_string()))?;
        Ok(value)
    }

    fn reindex_slide_header_footers(&mut self) {
        for (index, slide) in self.slides.iter_mut().enumerate() {
            if let Some(value) = &mut slide.header_footer {
                value.scope = HeaderFooterScope::Local {
                    parent: HeaderFooterParent::Slide,
                    parent_ordinal: HeaderFooterParentOrdinal::new(index),
                };
            }
        }
    }
}

impl Builder {
    /// Add an inert legacy audio/video object and its visible frame.
    ///
    /// The media definition retains only validated record metadata and never
    /// opens or follows an external path. Embedded WAV payloads reference the
    /// sound collection registered with [`Self::add_embedded_sound`].
    pub fn add_external_media(
        &mut self,
        slide: usize,
        x: i32,
        y: i32,
        width: i32,
        height: i32,
        object: crate::external_media::Object,
    ) -> Result<(), WriteError> {
        if width <= 0 || height <= 0 {
            return Err(WriteError::InvalidData(
                "media frame dimensions must be positive".into(),
            ));
        }
        object
            .to_record_bytes()
            .map_err(|error| WriteError::InvalidData(error.to_string()))?;
        let slide_data = self
            .slides
            .get_mut(slide)
            .ok_or_else(|| WriteError::InvalidData(format!("Slide {slide} does not exist")))?;
        slide_data.media_objects.push(PositionedMedia {
            x: pt_to_emu_i32(x),
            y: pt_to_emu_i32(y),
            width: pt_to_emu_i32(width),
            height: pt_to_emu_i32(height),
            object,
            position: None,
            hidden: false,
            preview: None,
        });
        Ok(())
    }

    /// Set presentation-wide header/footer defaults for ordinary slides.
    ///
    /// # Errors
    ///
    /// Returns an error if the operation fails.
    pub fn set_presentation_header_footer(
        &mut self,
        value: HeaderFooter,
    ) -> Result<(), WriteError> {
        let validated =
            Self::validated_header_footer(value, HeaderFooterScope::PresentationSlides)?;
        self.presentation_header_footer = Some(validated);
        Ok(())
    }

    /// Remove presentation-wide header/footer defaults for ordinary slides.
    pub fn clear_presentation_header_footer(&mut self) {
        self.presentation_header_footer = None;
    }

    /// Return presentation-wide header/footer defaults for ordinary slides.
    #[must_use]
    pub fn presentation_header_footer(&self) -> Option<&HeaderFooter> {
        self.presentation_header_footer.as_ref()
    }

    /// Set presentation-wide header/footer defaults for notes pages and handouts.
    ///
    /// # Errors
    ///
    /// Returns an error if the operation fails.
    pub fn set_notes_and_handouts_header_footer(
        &mut self,
        value: HeaderFooter,
    ) -> Result<(), WriteError> {
        let validated = Self::validated_header_footer(value, HeaderFooterScope::NotesAndHandouts)?;
        self.notes_and_handouts_header_footer = Some(validated);
        Ok(())
    }

    /// Remove presentation-wide header/footer defaults for notes pages and handouts.
    pub fn clear_notes_and_handouts_header_footer(&mut self) {
        self.notes_and_handouts_header_footer = None;
    }

    /// Return presentation-wide header/footer defaults for notes pages and handouts.
    #[must_use]
    pub fn notes_and_handouts_header_footer(&self) -> Option<&HeaderFooter> {
        self.notes_and_handouts_header_footer.as_ref()
    }

    /// Set the header/footer defaults attached directly to the main master.
    ///
    /// # Errors
    ///
    /// Returns an error if the operation fails.
    pub fn set_main_master_header_footer(&mut self, value: HeaderFooter) -> Result<(), WriteError> {
        let validated = Self::validated_header_footer(
            value,
            HeaderFooterScope::Local {
                parent: HeaderFooterParent::MainMaster,
                parent_ordinal: HeaderFooterParentOrdinal::new(0),
            },
        )?;
        self.main_master_header_footer = Some(validated);
        Ok(())
    }

    /// Remove the header/footer defaults attached directly to the main master.
    pub fn clear_main_master_header_footer(&mut self) {
        self.main_master_header_footer = None;
    }

    /// Return the header/footer defaults attached directly to the main master.
    #[must_use]
    pub fn main_master_header_footer(&self) -> Option<&HeaderFooter> {
        self.main_master_header_footer.as_ref()
    }

    /// Set a header/footer override attached directly to one slide.
    ///
    /// # Errors
    ///
    /// Returns an error if the operation fails.
    pub fn set_slide_header_footer(
        &mut self,
        slide: usize,
        value: HeaderFooter,
    ) -> Result<(), WriteError> {
        if slide >= self.slides.len() {
            return Err(WriteError::InvalidData(format!(
                "Slide {slide} does not exist"
            )));
        }
        let validated = Self::validated_header_footer(
            value,
            HeaderFooterScope::Local {
                parent: HeaderFooterParent::Slide,
                parent_ordinal: HeaderFooterParentOrdinal::new(slide),
            },
        )?;
        self.slides[slide].header_footer = Some(validated);
        Ok(())
    }

    /// Remove a header/footer override attached directly to one slide.
    ///
    /// # Errors
    ///
    /// Returns an error if the operation fails.
    pub fn clear_slide_header_footer(&mut self, slide: usize) -> Result<(), WriteError> {
        let slide_data = self
            .slides
            .get_mut(slide)
            .ok_or_else(|| WriteError::InvalidData(format!("Slide {slide} does not exist")))?;
        slide_data.header_footer = None;
        Ok(())
    }

    /// Return the header/footer override attached directly to one slide.
    ///
    /// # Errors
    ///
    /// Returns an error if the operation fails.
    pub fn slide_header_footer(&self, slide: usize) -> Result<Option<&HeaderFooter>, WriteError> {
        self.slides
            .get(slide)
            .map(|slide_data| slide_data.header_footer.as_ref())
            .ok_or_else(|| WriteError::InvalidData(format!("Slide {slide} does not exist")))
    }

    /// Add a text box to a slide
    ///
    /// # Arguments
    ///
    /// * `slide` - Slide index
    /// * `x` - X position (in points, 72 points = 1 inch)
    /// * `y` - Y position (in points)
    /// * `width` - Width (in points)
    /// * `height` - Height (in points)
    /// * `text` - Text content
    ///
    /// # Errors
    ///
    /// Returns an error if the operation fails.
    pub fn add_textbox(
        &mut self,
        slide: usize,
        x: i32,
        y: i32,
        width: i32,
        height: i32,
        text: &str,
    ) -> Result<(), WriteError> {
        let shape = WritableShape {
            properties: ShapeProperties {
                shape_type: ShapeType::TextBox,
                x: pt_to_emu_i32(x),
                y: pt_to_emu_i32(y),
                width: pt_to_emu_i32(width),
                height: pt_to_emu_i32(height),
                text: Some(text.to_string()),
                alignment: TextAlignment::Left,
                ..Default::default()
            },
            animation_info: None,
            options: ShapeOptions::default(),
        };

        self.push_writable_shape(slide, shape)
    }

    /// Add a text box with rich formatting
    ///
    /// # Arguments
    ///
    /// * `slide` - Slide index
    /// * `x` - X position (in points)
    /// * `y` - Y position (in points)
    /// * `width` - Width (in points)
    /// * `height` - Height (in points)
    /// * `paragraphs` - Rich text paragraphs with formatting
    ///
    /// # Errors
    ///
    /// Returns an error if the operation fails.
    pub fn add_rich_textbox(
        &mut self,
        slide: usize,
        x: i32,
        y: i32,
        width: i32,
        height: i32,
        paragraphs: Vec<Paragraph>,
    ) -> Result<(), WriteError> {
        let shape = WritableShape {
            properties: ShapeProperties {
                shape_type: ShapeType::TextBox,
                x: pt_to_emu_i32(x),
                y: pt_to_emu_i32(y),
                width: pt_to_emu_i32(width),
                height: pt_to_emu_i32(height),
                text: None,
                paragraphs: Some(paragraphs),
                alignment: TextAlignment::Left,
                fill: Some(FillStyle::none()),
                ..Default::default()
            },
            animation_info: None,
            options: ShapeOptions::default(),
        };

        self.push_writable_shape(slide, shape)
    }

    /// Add a rectangle shape to a slide
    ///
    /// # Arguments
    ///
    /// * `slide` - Slide index
    /// * `x` - X position (in points)
    /// * `y` - Y position (in points)
    /// * `width` - Width (in points)
    /// * `height` - Height (in points)
    ///
    /// # Errors
    ///
    /// Returns an error if the operation fails.
    pub fn add_rectangle(
        &mut self,
        slide: usize,
        x: i32,
        y: i32,
        width: i32,
        height: i32,
    ) -> Result<(), WriteError> {
        self.add_shape(slide, ShapeType::Rectangle, x, y, width, height)
    }

    /// Add an ellipse (oval) shape to a slide
    ///
    /// # Errors
    ///
    /// Returns an error if the operation fails.
    pub fn add_ellipse(
        &mut self,
        slide: usize,
        x: i32,
        y: i32,
        width: i32,
        height: i32,
    ) -> Result<(), WriteError> {
        self.add_shape(slide, ShapeType::Ellipse, x, y, width, height)
    }

    /// Add a custom/freeform shape to a slide.
    ///
    /// The anchor is specified in points. Geometry vertices and segment words
    /// use the internal coordinate space declared by `geometry`.
    ///
    /// # Errors
    ///
    /// Returns an error if the operation fails.
    pub fn add_freeform(
        &mut self,
        slide: usize,
        x: i32,
        y: i32,
        width: i32,
        height: i32,
        geometry: FreeformGeometry,
    ) -> Result<(), WriteError> {
        self.add_styled_freeform(slide, x, y, width, height, geometry, ShapeStyle::default())
    }

    /// Add a styled custom/freeform shape to a slide.
    ///
    /// # Errors
    ///
    /// Returns an error if the operation fails.
    pub fn add_styled_freeform(
        &mut self,
        slide: usize,
        x: i32,
        y: i32,
        width: i32,
        height: i32,
        geometry: FreeformGeometry,
        style: ShapeStyle,
    ) -> Result<(), WriteError> {
        geometry.validate()?;
        self.push_writable_shape(
            slide,
            WritableShape {
                properties: ShapeProperties {
                    shape_type: ShapeType::Freeform,
                    x: pt_to_emu_i32(x),
                    y: pt_to_emu_i32(y),
                    width: pt_to_emu_i32(width),
                    height: pt_to_emu_i32(height),
                    freeform_geometry: Some(geometry),
                    fill: Some(style.fill),
                    line: Some(style.line),
                    shadow: Some(style.shadow),
                    ..Default::default()
                },
                animation_info: None,
                options: ShapeOptions::default(),
            },
        )
    }

    /// Add a line to a slide
    ///
    /// # Arguments
    ///
    /// * `slide` - Slide index
    /// * `x1`, `y1` - Start point (in points)
    /// * `x2`, `y2` - End point (in points)
    ///
    /// # Errors
    ///
    /// Returns an error if the operation fails.
    pub fn add_line(
        &mut self,
        slide: usize,
        x1: i32,
        y1: i32,
        x2: i32,
        y2: i32,
    ) -> Result<(), WriteError> {
        let x = x1.min(x2);
        let y = y1.min(y2);
        let width = (x2 - x1).abs();
        let height = (y2 - y1).abs();

        let shape = WritableShape {
            properties: ShapeProperties {
                shape_type: ShapeType::Line,
                x: pt_to_emu_i32(x),
                y: pt_to_emu_i32(y),
                width: pt_to_emu_i32(width),
                height: pt_to_emu_i32(height),
                fill: Some(FillStyle::none()),
                line: Some(LineStyleConfig::default_line()),
                flip_h: x2 < x1,
                flip_v: y2 < y1,
                ..Default::default()
            },
            animation_info: None,
            options: ShapeOptions::default(),
        };

        self.push_writable_shape(slide, shape)
    }

    /// Add a straight connector to a slide
    ///
    /// # Arguments
    ///
    /// * `slide` - Slide index
    /// * `x1`, `y1` - Start point (in points)
    /// * `x2`, `y2` - End point (in points)
    ///
    /// # Errors
    ///
    /// Returns an error if the operation fails.
    pub fn add_connector(
        &mut self,
        slide: usize,
        x1: i32,
        y1: i32,
        x2: i32,
        y2: i32,
    ) -> Result<(), WriteError> {
        let x = x1.min(x2);
        let y = y1.min(y2);
        let width = (x2 - x1).abs();
        let height = (y2 - y1).abs();

        let shape = WritableShape {
            properties: ShapeProperties {
                shape_type: ShapeType::Connector,
                x: pt_to_emu_i32(x),
                y: pt_to_emu_i32(y),
                width: pt_to_emu_i32(width),
                height: pt_to_emu_i32(height),
                fill: Some(FillStyle::none()),
                line: Some(LineStyleConfig::default_line()),
                flip_h: x2 < x1,
                flip_v: y2 < y1,
                ..Default::default()
            },
            animation_info: None,
            options: ShapeOptions::default(),
        };

        self.push_writable_shape(slide, shape)
    }

    /// Add an arrow line to a slide
    ///
    /// # Arguments
    ///
    /// * `slide` - Slide index
    /// * `x1`, `y1` - Start point (in points)
    /// * `x2`, `y2` - End point (arrow head location, in points)
    ///
    /// # Errors
    ///
    /// Returns an error if the operation fails.
    pub fn add_arrow_line(
        &mut self,
        slide: usize,
        x1: i32,
        y1: i32,
        x2: i32,
        y2: i32,
    ) -> Result<(), WriteError> {
        let x = x1.min(x2);
        let y = y1.min(y2);
        let width = (x2 - x1).abs();
        let height = (y2 - y1).abs();

        let mut line_style = LineStyleConfig::default_line();
        line_style.end_arrow = ArrowStyle::Triangle;

        let shape = WritableShape {
            properties: ShapeProperties {
                shape_type: ShapeType::Line,
                x: pt_to_emu_i32(x),
                y: pt_to_emu_i32(y),
                width: pt_to_emu_i32(width),
                height: pt_to_emu_i32(height),
                fill: Some(FillStyle::none()),
                line: Some(line_style),
                flip_h: x2 < x1,
                flip_v: y2 < y1,
                ..Default::default()
            },
            animation_info: None,
            options: ShapeOptions::default(),
        };

        self.push_writable_shape(slide, shape)
    }

    /// Add a generic shape to a slide
    fn add_shape(
        &mut self,
        slide: usize,
        shape_type: ShapeType,
        x: i32,
        y: i32,
        width: i32,
        height: i32,
    ) -> Result<(), WriteError> {
        let shape = WritableShape {
            properties: ShapeProperties {
                shape_type,
                x: pt_to_emu_i32(x),
                y: pt_to_emu_i32(y),
                width: pt_to_emu_i32(width),
                height: pt_to_emu_i32(height),
                ..Default::default()
            },
            animation_info: None,
            options: ShapeOptions::default(),
        };

        self.push_writable_shape(slide, shape)
    }

    /// Add a styled shape to a slide
    ///
    /// # Arguments
    ///
    /// * `slide` - Slide index
    /// * `shape_type` - Type of shape
    /// * `x`, `y` - Position (in points)
    /// * `width`, `height` - Size (in points)
    /// * `style` - Visual style (fill, line, shadow)
    ///
    /// # Errors
    ///
    /// Returns an error if the operation fails.
    pub fn add_styled_shape(
        &mut self,
        slide: usize,
        shape_type: ShapeType,
        x: i32,
        y: i32,
        width: i32,
        height: i32,
        style: ShapeStyle,
    ) -> Result<(), WriteError> {
        if shape_type == ShapeType::Freeform {
            return Err(WriteError::InvalidData(
                "freeform shapes require explicit geometry; use add_styled_freeform".to_string(),
            ));
        }
        let shape = WritableShape {
            properties: ShapeProperties {
                shape_type,
                x: pt_to_emu_i32(x),
                y: pt_to_emu_i32(y),
                width: pt_to_emu_i32(width),
                height: pt_to_emu_i32(height),
                fill: Some(style.fill),
                line: Some(style.line),
                shadow: Some(style.shadow),
                ..Default::default()
            },
            animation_info: None,
            options: ShapeOptions::default(),
        };

        self.push_writable_shape(slide, shape)
    }

    /// Add a shape with EMU-precise properties and the settings
    /// [`ShapeProperties`] cannot express: any `OfficeArt` shape type, a
    /// placeholder role and the text-body layout.
    ///
    /// Unlike the point-based helpers, the position and size in
    /// `properties` are used as given, in EMUs.
    ///
    /// # Errors
    ///
    /// Returns an error if the slide does not exist, a freeform shape has
    /// no valid geometry, or a dimension is negative.
    pub fn add_shape_with(
        &mut self,
        slide: usize,
        properties: ShapeProperties,
        options: ShapeOptions,
    ) -> Result<(), WriteError> {
        properties.validate()?;
        self.push_writable_shape(
            slide,
            WritableShape {
                properties,
                animation_info: None,
                options,
            },
        )
    }

    /// Begin a native nested OfficeArt group. Shapes added until
    /// [`Self::end_group`] become its direct children.
    ///
    /// `x`, `y`, `width` and `height` place the group in points, on the
    /// slide or, for a group opened inside another, in the parent group's
    /// child coordinate space. `child_x`, `child_y`, `child_width` and
    /// `child_height` give the group's own child coordinate space in EMU,
    /// the unit the point positions of its members are stored in.
    pub fn begin_group(
        &mut self,
        slide: usize,
        x: i32,
        y: i32,
        width: i32,
        height: i32,
        child_x: i32,
        child_y: i32,
        child_width: i32,
        child_height: i32,
    ) -> Result<(), WriteError> {
        if width < 0 || height < 0 || child_width <= 0 || child_height <= 0 {
            return Err(WriteError::InvalidData(
                "group dimensions must be non-negative and child bounds must be positive".into(),
            ));
        }
        if self
            .active_group_slide
            .is_some_and(|active| active != slide)
        {
            return Err(WriteError::InvalidData(
                "a group is already open on another slide".into(),
            ));
        }
        self.slides
            .get(slide)
            .ok_or_else(|| WriteError::InvalidData(format!("Slide {slide} does not exist")))?;
        let group = WritableGroup {
            frame: None,
            anchor: ChildAnchor {
                left: pt_to_emu_i32(x),
                top: pt_to_emu_i32(y),
                right: pt_to_emu_i32(x.saturating_add(width)),
                bottom: pt_to_emu_i32(y.saturating_add(height)),
            },
            coordinate_space: EscherSpgrData {
                left: child_x,
                top: child_y,
                right: child_x.saturating_add(child_width),
                bottom: child_y.saturating_add(child_height),
            },
            children: Vec::new(),
        };
        let index = if self.active_group_path.is_empty() {
            let slide_data = &mut self.slides[slide];
            slide_data.groups.push(group);
            slide_data.groups.len() - 1
        } else {
            let path = self.active_group_path.clone();
            let parent = group_mut(&mut self.slides[slide].groups, &path)?;
            parent.children.push(WritableGroupChild::Group(group));
            parent.children.len() - 1
        };
        self.active_group_slide = Some(slide);
        self.active_group_path.push(index);
        Ok(())
    }

    /// Finish the innermost native OfficeArt group.
    pub fn end_group(&mut self, slide: usize) -> Result<(), WriteError> {
        if self.active_group_slide != Some(slide) || self.active_group_path.pop().is_none() {
            return Err(WriteError::InvalidData(
                "no group is open on this slide".into(),
            ));
        }
        if self.active_group_path.is_empty() {
            self.active_group_slide = None;
        }
        Ok(())
    }

    fn push_writable_shape(
        &mut self,
        slide: usize,
        shape: WritableShape,
    ) -> Result<(), WriteError> {
        let slide_data = self
            .slides
            .get_mut(slide)
            .ok_or_else(|| WriteError::InvalidData(format!("Slide {slide} does not exist")))?;
        if self.active_group_slide == Some(slide) && !self.active_group_path.is_empty() {
            let group = group_mut(&mut slide_data.groups, &self.active_group_path)?;
            group
                .children
                .push(WritableGroupChild::Shape(Box::new(shape)));
        } else {
            slide_data.shapes.push(shape);
        }
        Ok(())
    }

    /// The click interaction a shape or text range carries for the
    /// hyperlink `hyperlink_id` from [`Self::add_hyperlink`], for use in
    /// [`ShapeProperties::interactions`] or a
    /// [`TextInteraction`](crate::TextInteraction); `None` for an unknown
    /// identifier.
    #[must_use]
    pub fn hyperlink_interaction(&self, hyperlink_id: u32) -> Option<crate::Interaction> {
        super::super::codec::interaction_for_hyperlink(hyperlink_id, &self.hyperlinks)
    }

    /// Add a table to a slide
    ///
    /// The table is emitted as an `OfficeArt` table group (group shape with
    /// one rectangle cell shape per grid position), readable through the
    /// table extraction APIs after save/reopen.
    ///
    /// # Arguments
    ///
    /// * `slide` - Slide index
    /// * `x`, `y` - Position of the table's top-left corner (in points)
    /// * `table` - Table grid, cell texts, and dimensions (see [`Table`])
    ///
    /// # Errors
    ///
    /// Returns an error if the operation fails.
    pub fn add_table(
        &mut self,
        slide: usize,
        x: i32,
        y: i32,
        table: Table,
    ) -> Result<(), WriteError> {
        let slide_data = self
            .slides
            .get_mut(slide)
            .ok_or_else(|| WriteError::InvalidData(format!("Slide {slide} does not exist")))?;

        slide_data.tables.push(PositionedTable {
            x: pt_to_emu_i32(x),
            y: pt_to_emu_i32(y),
            table,
        });
        Ok(())
    }

    /// Validate and add a bounded standalone Graph chart.
    ///
    /// The complete Graph package, object metadata, and shape payload are
    /// prepared before the slide collection is changed. Invalid chart
    /// definitions, frames, or slide indexes continue to return
    /// [`WriteError::InvalidData`], while bounded Graph grammar failures are
    /// returned through [`WriteError::Graph`].
    ///
    /// # Arguments
    ///
    /// * `slide` - Slide index
    /// * `x`, `y` - Position (in points)
    /// * `width`, `height` - Size (in points)
    /// * `chart` - The chart definition (kind, title, categories, series)
    ///
    /// # Errors
    ///
    /// Returns an error if the operation fails.
    pub fn add_chart(
        &mut self,
        slide: usize,
        x: i32,
        y: i32,
        width: i32,
        height: i32,
        chart: Chart,
    ) -> Result<(), WriteError> {
        if width <= 0 || height <= 0 {
            return Err(WriteError::InvalidData(
                "chart frame dimensions must be positive".to_string(),
            ));
        }
        let x_emu = pt_to_emu_i32(x);
        let y_emu = pt_to_emu_i32(y);
        let width_emu = pt_to_emu_i32(width);
        let height_emu = pt_to_emu_i32(height);
        x_emu.checked_add(width_emu).ok_or_else(|| {
            WriteError::InvalidData("chart frame horizontal extent is too large".to_string())
        })?;
        y_emu.checked_add(height_emu).ok_or_else(|| {
            WriteError::InvalidData("chart frame vertical extent is too large".to_string())
        })?;
        chart.validate()?;
        if chart
            .preview()
            .is_some_and(|id| usize::from(id.get()) > self.blip_store.len())
        {
            return Err(WriteError::InvalidData(
                "chart preview is not a registered picture".into(),
            ));
        }
        let total: usize = self.slides.iter().map(|entry| entry.charts.len()).sum();
        if total >= crate::writer::chart::MAX_CHART_OBJECTS {
            return Err(WriteError::InvalidData(format!(
                "presentation exceeds {} chart objects",
                crate::writer::chart::MAX_CHART_OBJECTS
            )));
        }
        self.slides
            .get(slide)
            .ok_or_else(|| WriteError::InvalidData(format!("Slide {slide} does not exist")))?;
        let workbook = Arc::from(chart.to_graph_package()?.into_boxed_slice());
        let slide_data = self
            .slides
            .get_mut(slide)
            .ok_or_else(|| WriteError::InvalidData(format!("Slide {slide} does not exist")))?;
        slide_data.charts.push(PositionedChart {
            x: x_emu,
            y: y_emu,
            width: width_emu,
            height: height_emu,
            workbook,
            preview: chart.preview(),
        });
        Ok(())
    }
}

impl Builder {
    /// Add an inert embedded OLE object and its visible frame to a slide.
    pub fn add_ole_object(
        &mut self,
        slide: usize,
        x: i32,
        y: i32,
        width: i32,
        height: i32,
        payload: Vec<u8>,
        subtype: ObjectSubtype,
        prog_id: impl Into<String>,
        clipboard_name: impl Into<String>,
    ) -> Result<(), WriteError> {
        if width <= 0 || height <= 0 {
            return Err(WriteError::InvalidData(
                "OLE frame dimensions must be positive".into(),
            ));
        }
        let slide_data = self
            .slides
            .get_mut(slide)
            .ok_or_else(|| WriteError::InvalidData(format!("Slide {slide} does not exist")))?;
        slide_data.ole_objects.push(PositionedOle {
            x: pt_to_emu_i32(x),
            y: pt_to_emu_i32(y),
            width: pt_to_emu_i32(width),
            height: pt_to_emu_i32(height),
            payload: payload.into(),
            subtype,
            prog_id: prog_id.into(),
            clipboard_name: clipboard_name.into(),
        });
        Ok(())
    }

    /// Add a picture to a slide
    ///
    /// # Arguments
    ///
    /// * `slide` - Slide index
    /// * `x`, `y` - Position (in points)
    /// * `width`, `height` - Size (in points)
    /// * `image_data` - Raw image bytes (JPEG, PNG, etc.)
    ///
    /// # Errors
    ///
    /// Returns an error if the operation fails.
    pub fn add_picture(
        &mut self,
        slide: usize,
        x: i32,
        y: i32,
        width: i32,
        height: i32,
        image_data: Vec<u8>,
    ) -> Result<(), WriteError> {
        if slide >= self.slides.len() {
            return Err(WriteError::InvalidData(format!(
                "Slide {slide} does not exist"
            )));
        }
        // Add picture to BLIP store
        let blip_id = self.add_picture_data(image_data)?;

        let shape = WritableShape {
            properties: ShapeProperties {
                shape_type: ShapeType::Picture,
                x: pt_to_emu_i32(x),
                y: pt_to_emu_i32(y),
                width: pt_to_emu_i32(width),
                height: pt_to_emu_i32(height),
                picture_index: Some(blip_id),
                fill: Some(FillStyle::picture(blip_id)),
                ..Default::default()
            },
            animation_info: None,
            options: ShapeOptions::default(),
        };

        self.push_writable_shape(slide, shape)
    }

    /// Add a picture with explicit type
    ///
    /// # Errors
    ///
    /// Returns an error if the operation fails.
    pub fn add_picture_as(
        &mut self,
        slide: usize,
        x: i32,
        y: i32,
        width: i32,
        height: i32,
        image_data: Vec<u8>,
        kind: PictureKind,
    ) -> Result<(), WriteError> {
        if slide >= self.slides.len() {
            return Err(WriteError::InvalidData(format!(
                "Slide {slide} does not exist"
            )));
        }
        let blip_id = self.add_picture_data_as(image_data, kind)?;

        let shape = WritableShape {
            properties: ShapeProperties {
                shape_type: ShapeType::Picture,
                x: pt_to_emu_i32(x),
                y: pt_to_emu_i32(y),
                width: pt_to_emu_i32(width),
                height: pt_to_emu_i32(height),
                picture_index: Some(blip_id),
                fill: Some(FillStyle::picture(blip_id)),
                ..Default::default()
            },
            animation_info: None,
            options: ShapeOptions::default(),
        };

        self.push_writable_shape(slide, shape)
    }

    /// Register picture data in the BLIP store and return its 1-based index.
    ///
    /// Use the returned index with [`FillStyle::picture`] to create a picture
    /// or texture fill without adding a picture-frame shape.
    ///
    /// # Errors
    ///
    /// Returns an error if the operation fails.
    pub fn add_picture_data(&mut self, image_data: Vec<u8>) -> Result<PictureId, WriteError> {
        self.blip_store.add(image_data).map_err(WriteError::Io)
    }

    /// Register explicitly typed picture data and return its checked ID.
    ///
    /// # Errors
    ///
    /// Returns an error if the operation fails.
    pub fn add_picture_data_as(
        &mut self,
        image_data: Vec<u8>,
        kind: PictureKind,
    ) -> Result<PictureId, WriteError> {
        self.blip_store
            .add_as(image_data, kind)
            .map_err(WriteError::Io)
    }

    /// Add a hyperlink and return its ID
    ///
    /// The returned ID can be used with [`Self::set_last_shape_hyperlink`] to attach
    /// the hyperlink to a shape.
    pub fn add_hyperlink(&mut self, hyperlink: Hyperlink) -> u32 {
        self.hyperlinks.add(hyperlink)
    }
}

impl Builder {
    /// Set the rotation of the last shape on a slide, in degrees.
    ///
    /// # Errors
    ///
    /// Returns an error if the operation fails.
    pub fn set_last_shape_rotation(
        &mut self,
        slide: usize,
        degrees: f32,
    ) -> Result<(), WriteError> {
        if !degrees.is_finite() {
            return Err(WriteError::InvalidData(
                "shape rotation must be finite".to_string(),
            ));
        }
        let slide_data = self
            .slides
            .get_mut(slide)
            .ok_or_else(|| WriteError::InvalidData(format!("Slide {slide} does not exist")))?;
        let shape = slide_data
            .shapes
            .last_mut()
            .ok_or_else(|| WriteError::InvalidData("No shapes on slide".to_string()))?;
        shape.properties.rotation = degrees;
        Ok(())
    }

    /// Set one of the ten `OfficeArt` adjustment values on the last shape.
    ///
    /// # Errors
    ///
    /// Returns an error if the operation fails.
    pub fn set_last_shape_adjustment(
        &mut self,
        slide: usize,
        index: usize,
        value: i32,
    ) -> Result<(), WriteError> {
        if index >= 10 {
            return Err(WriteError::InvalidData(
                "shape adjustment index must be in the range 0..10".to_string(),
            ));
        }
        let slide_data = self
            .slides
            .get_mut(slide)
            .ok_or_else(|| WriteError::InvalidData(format!("Slide {slide} does not exist")))?;
        let shape = slide_data
            .shapes
            .last_mut()
            .ok_or_else(|| WriteError::InvalidData("No shapes on slide".to_string()))?;
        if shape.properties.adjust_values.len() <= index {
            shape.properties.adjust_values.resize(index + 1, 0);
        }
        shape.properties.adjust_values[index] = value;
        Ok(())
    }

    /// Set horizontal alignment for all text in the last shape on a slide.
    ///
    /// # Errors
    ///
    /// Returns an error if the operation fails.
    pub fn set_last_shape_text_alignment(
        &mut self,
        slide: usize,
        alignment: TextAlignment,
    ) -> Result<(), WriteError> {
        let slide_data = self
            .slides
            .get_mut(slide)
            .ok_or_else(|| WriteError::InvalidData(format!("Slide {slide} does not exist")))?;
        let shape = slide_data
            .shapes
            .last_mut()
            .ok_or_else(|| WriteError::InvalidData("No shapes on slide".to_string()))?;
        if shape.properties.text.is_none() && shape.properties.paragraphs.is_none() {
            return Err(WriteError::InvalidData(
                "Last shape has no text".to_string(),
            ));
        }
        shape.properties.alignment = alignment;
        if let Some(paragraphs) = &mut shape.properties.paragraphs {
            let text_align = TextAlign::from(alignment);
            for paragraph in paragraphs {
                paragraph.alignment = text_align;
            }
        }
        Ok(())
    }

    /// Add a font to the base collection and return its ordinal.
    ///
    /// This compatibility method refuses invalid or over-capacity additions and
    /// returns `u16::MAX`. New code should use [`Self::add_font_checked`] so the
    /// validation error is retained.
    pub fn add_font(&mut self, font: FontEntity) -> u16 {
        self.add_font_checked(font).unwrap_or(u16::MAX)
    }

    /// Atomically add a legacy writer font to the base collection.
    ///
    /// # Errors
    ///
    /// Returns an error if the operation fails.
    pub fn add_font_checked(&mut self, font: FontEntity) -> Result<u16, WriteError> {
        self.add_font_model(FontScope::Base, font.into())
    }

    /// Atomically add a typed font to the selected collection.
    ///
    /// The collection is serialized before publication, enforcing the 129-font
    /// limit, exact UTF-16 face-name rules, reserved authoring bits, facet order,
    /// and aggregate embedded-font limits.
    ///
    /// # Errors
    ///
    /// Returns an error if the operation fails.
    pub fn add_font_model(&mut self, scope: FontScope, font: Font) -> Result<u16, WriteError> {
        let mut candidate = self
            .fonts
            .collection(scope)
            .cloned()
            .unwrap_or_else(|| FontCollection::new(scope));
        if candidate.len() >= 129 {
            return Err(WriteError::InvalidData(
                "PowerPoint font collection exceeds the 129-font format limit".to_string(),
            ));
        }
        let index = candidate
            .try_push(font)
            .map_err(|error| WriteError::InvalidData(error.to_string()))?;
        candidate
            .to_record_bytes()
            .map_err(|error| WriteError::InvalidData(error.to_string()))?;
        match scope {
            FontScope::Base => self.fonts.base = Some(candidate),
            FontScope::International => self.fonts.international = Some(candidate),
        }
        Ok(index)
    }

    /// Atomically add or replace one inert EOT facet.
    ///
    /// # Errors
    ///
    /// Returns an error if the operation fails.
    pub fn set_embedded_font(
        &mut self,
        scope: FontScope,
        index: u16,
        facet: FontFacet,
        data: impl Into<crate::font::SharedFontData>,
    ) -> Result<Option<EmbeddedFont>, WriteError> {
        let mut candidate = self.fonts.collection(scope).cloned().ok_or_else(|| {
            WriteError::InvalidData(format!("PowerPoint {scope:?} font collection is absent"))
        })?;
        let replaced = candidate
            .set_facet(index, facet, data)
            .map_err(|error| WriteError::InvalidData(error.to_string()))?;
        candidate
            .to_record_bytes()
            .map_err(|error| WriteError::InvalidData(error.to_string()))?;
        match scope {
            FontScope::Base => self.fonts.base = Some(candidate),
            FontScope::International => self.fonts.international = Some(candidate),
        }
        Ok(replaced)
    }

    /// Prepare and atomically publish one inert `PowerPoint` EOT font facet.
    ///
    /// The facet is derived from `font.style`. This validates the actual
    /// OpenType `OS/2.fsType`, enforces the explicit document intent and EOT
    /// bounds, and never installs, loads, renders, or executes the font.
    ///
    /// # Errors
    ///
    /// Returns an error if the operation fails.
    #[cfg(feature = "fonts")]
    pub fn set_prepared_font(
        &mut self,
        scope: FontScope,
        index: u16,
        font: &mut crate::font::PreparedFont,
        intent: crate::font::EotIntent,
        limits: crate::font::EotLimits,
    ) -> Result<Option<EmbeddedFont>, WriteError> {
        self.set_prepared_font_with_limits(
            scope,
            index,
            font,
            intent,
            limits,
            crate::font::Limits::default(),
        )
    }

    /// Prepare and atomically publish an inert EOT facet under explicit PPT
    /// record and aggregate-font limits.
    ///
    /// # Errors
    ///
    /// Returns an error if the operation fails.
    #[cfg(feature = "fonts")]
    pub(crate) fn set_prepared_font_with_limits(
        &mut self,
        scope: FontScope,
        index: u16,
        font: &mut crate::font::PreparedFont,
        intent: crate::font::EotIntent,
        eot_limits: crate::font::EotLimits,
        ppt_limits: crate::font::Limits,
    ) -> Result<Option<EmbeddedFont>, WriteError> {
        let facet = crate::font::prepared::facet_for_style(font.style);
        let subsetted = font.subsetted;
        self.fonts
            .validate_with_limits(ppt_limits)
            .map_err(|error| WriteError::InvalidData(error.to_string()))?;
        let mut collection = self.fonts.collection(scope).cloned().ok_or_else(|| {
            WriteError::InvalidData(format!("PowerPoint {scope:?} font collection is absent"))
        })?;
        collection
            .to_record_bytes_with_limits(ppt_limits)
            .map_err(|error| WriteError::InvalidData(error.to_string()))?;
        let current = collection.get(index).ok_or_else(|| {
            WriteError::InvalidData(format!("unknown PowerPoint font ordinal {index}"))
        })?;
        if current
            .embedded_fonts
            .iter()
            .any(|embedded| embedded.style != facet as u8)
            && current.embedded_subset != subsetted
        {
            return Err(WriteError::InvalidData(
                "one PowerPoint face cannot mix subsetted and complete embedded facets".into(),
            ));
        }

        let data = litchi_fonts::embedding::powerpoint::encode(font, intent, eot_limits).map_err(
            |error| WriteError::InvalidData(format!("font preparation failed: {error}")),
        )?;
        let replaced = crate::font::prepared::stage_facet(&mut collection, index, facet, data);
        let staged = collection.get_mut(index).ok_or_else(|| {
            WriteError::InvalidData(format!("unknown PowerPoint font ordinal {index}"))
        })?;
        staged.embedded_subset = subsetted;
        if subsetted {
            staged.font_flags |= 1;
        } else {
            staged.font_flags &= !1;
        }
        let mut candidate = self.fonts.clone();
        match scope {
            FontScope::Base => candidate.base = Some(collection),
            FontScope::International => candidate.international = Some(collection),
        }
        if let Err(error) = candidate.validate_with_limits(ppt_limits) {
            if let Err(restore) = crate::font::prepared::restore_staged(
                font,
                &mut candidate,
                scope,
                index,
                facet,
                eot_limits,
            ) {
                return Err(WriteError::InvalidData(format!(
                    "prepared-font rollback invariant failed: {restore}"
                )));
            }
            return Err(WriteError::InvalidData(error.to_string()));
        }
        let Some(staged_collection) = candidate.collection(scope) else {
            return Err(WriteError::InvalidData(
                "staged font collection is missing after publication".to_string(),
            ));
        };
        let serialized = staged_collection.to_record_bytes_with_limits(ppt_limits);
        if let Err(error) = serialized {
            if let Err(restore) = crate::font::prepared::restore_staged(
                font,
                &mut candidate,
                scope,
                index,
                facet,
                eot_limits,
            ) {
                return Err(WriteError::InvalidData(format!(
                    "prepared-font rollback invariant failed: {restore}"
                )));
            }
            return Err(WriteError::InvalidData(error.to_string()));
        }
        self.fonts = candidate;
        Ok(replaced)
    }

    /// Set or clear the `PowerPoint` 10 document-wide embedding flags.
    ///
    /// # Errors
    ///
    /// Returns an error if the operation fails.
    pub fn set_font_embedding_flags(
        &mut self,
        flags: Option<FontEmbeddingFlags>,
    ) -> Result<(), WriteError> {
        let mut candidate = self.fonts.clone();
        candidate.embedding_flags = flags;
        candidate
            .powerpoint10_records()
            .map_err(|error| WriteError::InvalidData(error.to_string()))?;
        self.fonts = candidate;
        Ok(())
    }

    /// Return the complete inert font catalog configured for fresh output.
    #[must_use]
    pub const fn font_collections(&self) -> &FontCollections {
        &self.fonts
    }

    /// Set slide notes (simple text)
    ///
    /// # Arguments
    ///
    /// * `slide` - Slide index
    /// * `notes` - Notes text
    ///
    /// # Errors
    ///
    /// Returns an error if the operation fails.
    pub fn set_slide_notes(&mut self, slide: usize, notes: &str) -> Result<(), WriteError> {
        let slide_data = self
            .slides
            .get_mut(slide)
            .ok_or_else(|| WriteError::InvalidData(format!("Slide {slide} does not exist")))?;

        slide_data.notes = Some(notes.to_string());
        Ok(())
    }

    /// Set rich notes page for a slide
    ///
    /// # Arguments
    ///
    /// * `slide` - Slide index
    /// * `notes_page` - Full notes page with formatting
    ///
    /// # Errors
    ///
    /// Returns an error if the operation fails.
    pub fn set_notes_page(
        &mut self,
        slide: usize,
        notes_page: NotesPage,
    ) -> Result<(), WriteError> {
        let slide_data = self
            .slides
            .get_mut(slide)
            .ok_or_else(|| WriteError::InvalidData(format!("Slide {slide} does not exist")))?;

        slide_data.notes_page = Some(notes_page);
        Ok(())
    }

    /// Set animation for a specific shape
    ///
    /// # Arguments
    ///
    /// * `slide` - Slide index
    /// * `shape_index` - Shape index on the slide (0-based)
    /// * `animation` - Animation info to attach to the shape
    ///
    /// # Errors
    ///
    /// Returns an error if the operation fails.
    pub fn set_shape_animation(
        &mut self,
        slide: usize,
        shape_index: usize,
        animation: AnimationInfo,
    ) -> Result<(), WriteError> {
        let slide_data = self
            .slides
            .get_mut(slide)
            .ok_or_else(|| WriteError::InvalidData(format!("Slide {slide} does not exist")))?;

        let shape = slide_data.shapes.get_mut(shape_index).ok_or_else(|| {
            WriteError::InvalidData(format!(
                "Shape {shape_index} does not exist on slide {slide}"
            ))
        })?;

        shape.animation_info = Some(animation);
        Ok(())
    }

    /// Get number of pictures in the presentation
    #[must_use]
    pub fn picture_count(&self) -> usize {
        self.blip_store.len()
    }

    /// Get number of hyperlinks in the presentation
    #[must_use]
    pub fn hyperlink_count(&self) -> usize {
        self.hyperlinks.len()
    }

    /// Get number of fonts in the presentation
    #[must_use]
    pub fn font_count(&self) -> usize {
        self.fonts.base_font_count()
    }

    /// Get the number of `PowerPoint` 10 international fonts.
    pub fn international_font_count(&self) -> usize {
        self.fonts
            .international
            .as_ref()
            .map_or(0, FontCollection::len)
    }

    /// Register an exact embedded WAV or AIFF resource for interactions or animations.
    ///
    /// Validation is atomic. The returned non-zero writer-local ID can be
    /// passed to [`crate::Interaction::with_sound_reference`].
    ///
    /// # Errors
    ///
    /// Returns an error if the operation fails.
    pub fn add_embedded_sound(
        &mut self,
        name: impl Into<String>,
        data: Vec<u8>,
    ) -> Result<std::num::NonZeroU32, WriteError> {
        if self.sound_resources.len()
            >= crate::writer::sound_collection::SoundCollectionLimits::default().max_sounds
        {
            return Err(WriteError::InvalidData(
                "sound collection exceeds the configured sound count".to_string(),
            ));
        }
        let next = self
            .next_sound_resource_id
            .checked_add(1)
            .ok_or_else(|| WriteError::InvalidData("sound resource ID overflow".to_string()))?;
        let Some(id) = std::num::NonZeroU32::new(self.next_sound_resource_id) else {
            return Err(WriteError::InvalidData(
                "sound resource ID must be non-zero".to_string(),
            ));
        };
        let sound_type = crate::animation::SoundType::Embedded {
            name: name.into(),
            data,
        };
        let mut validator = crate::writer::sound_collection::SoundCollectionBuilder::new(
            crate::writer::sound_collection::SoundCollectionLimits::default(),
        );
        validator
            .register(id.get(), &sound_type)
            .map_err(sound_collection_error)?;

        self.sound_resources.insert(id.get(), sound_type);
        self.next_sound_resource_id = next;
        Ok(id)
    }

    /// Atomically replace one explicitly registered embedded sound.
    ///
    /// # Errors
    ///
    /// Returns an error if the operation fails.
    pub fn replace_embedded_sound(
        &mut self,
        id: std::num::NonZeroU32,
        name: impl Into<String>,
        data: Vec<u8>,
    ) -> Result<(), WriteError> {
        if !self.sound_resources.contains_key(&id.get()) {
            return Err(WriteError::InvalidData(format!(
                "sound resource {id} does not exist"
            )));
        }
        let sound_type = crate::animation::SoundType::Embedded {
            name: name.into(),
            data,
        };
        let mut validator = crate::writer::sound_collection::SoundCollectionBuilder::new(
            crate::writer::sound_collection::SoundCollectionLimits::default(),
        );
        validator
            .register(id.get(), &sound_type)
            .map_err(sound_collection_error)?;
        self.sound_resources.insert(id.get(), sound_type);
        Ok(())
    }

    /// Remove one explicit sound resource.
    ///
    /// Any remaining reference to this ID causes serialization to fail rather
    /// than producing a dangling `SoundIdRef`.
    pub fn remove_embedded_sound(&mut self, id: std::num::NonZeroU32) -> bool {
        self.sound_resources.remove(&id.get()).is_some()
    }

    /// Number of explicitly registered embedded sound resources.
    #[must_use]
    pub fn embedded_sound_count(&self) -> usize {
        self.sound_resources.len()
    }

    /// Add a comment to a slide.
    ///
    /// # Arguments
    ///
    /// * `slide` - Slide index (0-based)
    /// * `comment` - The comment to add
    ///
    /// # Errors
    ///
    /// Returns an error if the operation fails.
    pub fn add_comment(&mut self, slide: usize, comment: SlideComment) -> Result<(), WriteError> {
        let slide_data = self
            .slides
            .get_mut(slide)
            .ok_or_else(|| WriteError::InvalidData(format!("Slide {slide} does not exist")))?;
        slide_data.comments.push(comment);
        Ok(())
    }

    /// Set per-slide timing (auto-advance, hidden, etc.).
    ///
    /// # Arguments
    ///
    /// * `slide` - Slide index (0-based)
    /// * `timing` - Timing configuration
    ///
    /// # Errors
    ///
    /// Returns an error if the operation fails.
    pub fn set_slide_timing(
        &mut self,
        slide: usize,
        timing: SlideTiming,
    ) -> Result<(), WriteError> {
        let slide_data = self
            .slides
            .get_mut(slide)
            .ok_or_else(|| WriteError::InvalidData(format!("Slide {slide} does not exist")))?;
        slide_data.timing = Some(timing);
        Ok(())
    }

    /// Set the slide transition effect.
    ///
    /// The transition owns the slide's `SSSlideInfoAtom` record (MS-PPT 2.6.6),
    /// so per-slide timing set via [`Builder::set_slide_timing`] is emitted only
    /// for slides without a transition; a hidden-slide flag is preserved either
    /// way.
    ///
    /// Transition sounds are refused: the create-side writer only builds the
    /// `SoundCollection` from shape and animation references, so a transition
    /// `soundIdRef` would dangle.
    ///
    /// # Arguments
    ///
    /// * `slide` - Slide index (0-based)
    /// * `transition` - Transition configuration
    ///
    /// # Errors
    ///
    /// Returns an error if the slide does not exist or the transition carries a
    /// sound.
    pub fn set_slide_transition(
        &mut self,
        slide: usize,
        transition: TransitionInfo,
    ) -> Result<(), WriteError> {
        if transition.sound.is_some() {
            return Err(WriteError::InvalidData(
                "transition sounds are not supported by the create-side writer".to_string(),
            ));
        }
        if crate::transition::encode_visual(
            transition.transition_type,
            transition.direction,
            transition.speed,
        )
        .is_none()
        {
            return Err(WriteError::InvalidData(
                "transition type/direction is not representable by [MS-PPT] 2.6.6".to_string(),
            ));
        }
        let slide_data = self
            .slides
            .get_mut(slide)
            .ok_or_else(|| WriteError::InvalidData(format!("Slide {slide} does not exist")))?;
        slide_data.transition = Some(transition);
        Ok(())
    }

    /// Add a custom slide show (named show).
    ///
    /// # Arguments
    ///
    /// * `show` - Custom show definition with name and slide indices
    pub fn add_custom_show(&mut self, show: CustomShow) {
        self.custom_shows.push(show);
    }

    /// Get the number of custom shows.
    #[must_use]
    pub fn custom_show_count(&self) -> usize {
        self.custom_shows.len()
    }
}

impl Builder {
    /// Replaces the presentation's metadata with `metadata`.
    ///
    /// The fields are written to the `\x05SummaryInformation` and
    /// `\x05DocumentSummaryInformation` streams by the shared
    /// [`SummaryProperties`](litchi_ole_common::property_set::SummaryProperties)
    /// conversion
    /// ([`SummaryProperties::merge_metadata`](litchi_ole_common::property_set::SummaryProperties::merge_metadata)
    /// lists the mapping). It replaces every property set earlier, including
    /// custom ones, so set custom properties through
    /// [`Self::summary_properties_mut`] afterwards. Empty metadata writes only
    /// the litchi application name, exactly as a builder that never set one.
    /// Nothing reads the clock: a creation or save time is written only when
    /// given. Properties cannot be combined with password-to-open encryption.
    ///
    /// ```
    /// let mut builder = litchi_ppt::Builder::new();
    /// builder.set_metadata(litchi_core::Metadata {
    ///     title: Some("Roadmap".to_owned()),
    ///     ..litchi_core::Metadata::default()
    /// })?;
    /// let package = builder.build()?;
    /// assert_eq!(package.metadata()?.title.as_deref(), Some("Roadmap"));
    /// # Ok::<(), Box<dyn std::error::Error>>(())
    /// ```
    ///
    /// # Errors
    ///
    /// Returns [`WriteError::Metadata`], leaving the properties unchanged, for
    /// a field the property sets cannot store (`identifier`,
    /// `hyperlink_base`, unzoned timestamps) or a refused value.
    pub fn set_metadata(&mut self, metadata: litchi_core::Metadata) -> Result<(), WriteError> {
        self.properties =
            litchi_ole_common::property_set::SummaryProperties::from_metadata(&metadata)?;
        Ok(())
    }

    /// The presentation properties the builder writes, including typed counts
    /// and custom properties that [`litchi_core::Metadata`] does not carry.
    #[must_use]
    pub const fn summary_properties(&self) -> &litchi_ole_common::property_set::SummaryProperties {
        &self.properties
    }

    /// Mutable access to the presentation properties, for custom properties
    /// and typed section edits.
    pub fn summary_properties_mut(
        &mut self,
    ) -> &mut litchi_ole_common::property_set::SummaryProperties {
        &mut self.properties
    }

    /// Get the number of slides
    #[must_use]
    pub fn slide_count(&self) -> usize {
        self.slides.len()
    }
}

impl Default for Builder {
    fn default() -> Self {
        Self::new()
    }
}

fn default_font_collections() -> FontCollections {
    let mut base = FontCollection::new(FontScope::Base);
    base.try_push(FontEntity::arial().into())
        .expect("the built-in Arial font is valid");
    FontCollections {
        base: Some(base),
        international: None,
        embedding_flags: None,
    }
}

pub(super) fn group_mut<'a>(
    groups: &'a mut [WritableGroup],
    path: &[usize],
) -> Result<&'a mut WritableGroup, WriteError> {
    let (&index, rest) = path
        .split_first()
        .ok_or_else(|| WriteError::InvalidData("group path is empty".into()))?;
    let group_count = groups.len();
    let group = groups.get_mut(index).ok_or_else(|| {
        WriteError::InvalidData(format!(
            "group path root index {index} is outside {} groups",
            group_count
        ))
    })?;
    if rest.is_empty() {
        return Ok(group);
    }
    group_mut_inner(group, rest)
}

fn group_mut_inner<'a>(
    group: &'a mut WritableGroup,
    path: &[usize],
) -> Result<&'a mut WritableGroup, WriteError> {
    let child_index = path[0];
    let nested = match group.children.get_mut(child_index) {
        Some(WritableGroupChild::Group(nested)) => nested,
        _ => {
            return Err(WriteError::InvalidData(format!(
                "group path child index {child_index} is not a nested group"
            )));
        },
    };
    if path.len() == 1 {
        return Ok(nested);
    }
    group_mut_inner(nested, &path[1..])
}
