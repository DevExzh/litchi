use super::{
    AssociatedStringSlot, BookmarkEntry, Builder, CharacterFormatting, CommentEntry,
    DocumentAssociatedStrings, EncryptionProfile, FloatingAnchorKind, FootnoteEntry,
    FormattingRevision, GlossaryMetadata, HEADER_SLOT_BASE, HeaderAnchor, HeaderFooterBlock,
    HeaderFooterBlockData, HeaderFooterParagraph, HeaderFooterTable, HeaderFooterTableCell,
    HeaderKind, ListFormatOverride, ListLevelFormatting, ListNamesTable, ListStructure,
    ListStructureMetadata, ListTemplateTable, NumberingWriter, ParagraphFormatting,
    ProofingFeature, ProofingStateTable, ProofingTables, SavedByTable, SectionHeaderFooter,
    SectionHeaderFooterKind, SmartTagEntry, SmartTagRecognizerRange, TableCell, TableRow, TextRun,
    WritableParagraph, WritableTable, WriteError, WriterEncryption, WriterPicture, WriterShape,
    Zeroizing, validate_header_footer_blocks, validate_writer_password,
    writable_paragraph_from_runs,
};

/// Append one textbox story (main or header) to the text stream.
///
/// Per text box: its paragraphs (each `\r`-terminated, with `\n`/`\r`/`"\r\n"`
/// as input separators) plus a trailing CR; one story-final CR is included
/// in the returned story character count. Returns the story-relative start
/// CP of each text box and the total story length (a ccp value).

impl Builder {
    /// Register a font definition for the FFN table. Returns false if its
    /// strings cannot fit in an FFN or the table is full.
    pub fn define_font(&mut self, font: crate::writer::font_table::FontDefinition<'_>) -> bool {
        if self.font_definitions.len() >= crate::parts::fonts::MAX_FONTS
            && !self.font_definitions.contains_key(font.name)
        {
            return false;
        }
        let Some(bytes) = font.encode() else {
            return false;
        };
        self.font_definitions.insert(font.name.to_owned(), bytes);
        true
    }
    /// Start a typed path at a top-level table.
    #[must_use]
    pub const fn table_path(table_idx: usize) -> TablePath {
        TablePath {
            root: table_idx,
            locations: Vec::new(),
        }
    }

    /// Create a new DOC writer
    #[must_use]
    pub fn new() -> Self {
        Self {
            paragraphs: Vec::new(),
            equations: Vec::new(),
            font_definitions: Default::default(),
            tables: Vec::new(),
            flow_tables: Vec::new(),
            header_even: None,
            header_odd: None,
            header_first: None,
            footer_even: None,
            footer_odd: None,
            footer_first: None,
            facing_pages: None,
            section_header_footers: Vec::new(),
            footnotes: Vec::new(),
            endnotes: Vec::new(),
            comments: Vec::new(),
            bookmarks: Vec::new(),
            smart_tags: Vec::new(),
            smart_tag_recognizer_ranges: Vec::new(),
            proofing_tables: ProofingTables::default(),
            associated_strings: DocumentAssociatedStrings::default(),
            saved_by_table: None,
            template: false,
            glossary_metadata: None,
            attached_glossary: None,
            section_formatting_revision: None,
            section_columns: None,
            section_column_layouts: Vec::new(),
            section_right_to_left: false,
            section_text_flow: crate::TextFlow::default(),
            section_page_borders: None,
            page_setup: Vec::new(),
            section_breaks: Vec::new(),
            numbering: NumberingWriter::new(),
            styles: Vec::new(),
            pictures: Vec::new(),
            shapes: Vec::new(),
            header_shapes: Vec::new(),
            header_pictures: Vec::new(),
            header_anchors: Vec::new(),
            next_shape_id: crate::writer::images::FIRST_PICTURE_SHAPE_ID,
            encryption: None,
            vba_project: None,
            properties: litchi_ole_common::property_set::SummaryProperties::new(),
            protection: None,
        }
    }

    /// Set the typed document-editing protection flags for the generated DOP.
    pub fn set_protection(
        &mut self,
        protection: crate::parts::document_properties::ProtectionSettings,
    ) -> Result<(), WriteError> {
        let mut dop = crate::parts::document_properties::DocumentProperties::parse_bytes(
            &crate::writer::dop::generate_minimal_dop(),
        )
        .map_err(|error| WriteError::InvalidData(error.to_string()))?;
        dop.base_mut()
            .set_protection(protection)
            .map_err(|error| WriteError::InvalidData(error.to_string()))?;
        self.protection = Some(protection);
        Ok(())
    }

    /// Protect the generated document with a password-to-open profile.
    ///
    /// Validation is atomic: an invalid password or profile leaves any previous
    /// password setting unchanged.
    pub fn set_password(
        &mut self,
        password: impl Into<String>,
        profile: EncryptionProfile,
    ) -> Result<(), WriteError> {
        let password = Zeroizing::new(password.into());
        validate_writer_password(profile, password.as_str()).map_err(WriteError::InvalidData)?;
        self.encryption = Some(WriterEncryption { profile, password });
        Ok(())
    }

    /// Remove password-to-open protection and wipe the stored password.
    pub fn clear_password(&mut self) {
        self.encryption = None;
    }

    /// Return the configured password-to-open profile without exposing the password.
    #[must_use]
    pub fn encryption_profile(&self) -> Option<EncryptionProfile> {
        self.encryption.as_ref().map(|value| value.profile)
    }

    /// Configure a complete inert VBA project with safe default limits.
    pub fn set_vba(&mut self, project: litchi_vba::build::Project) -> Result<(), WriteError> {
        self.set_vba_with(project, &litchi_vba::Limits::default())
    }

    /// Configure a complete inert VBA project using explicit resource limits.
    ///
    /// Validation and serialization complete before writer state is changed.
    pub fn set_vba_with(
        &mut self,
        project: litchi_vba::build::Project,
        limits: &litchi_vba::Limits,
    ) -> Result<(), WriteError> {
        let payload = project.finish(limits)?;
        self.put_vba(payload);
        Ok(())
    }

    /// Configure an already validated and serialized inert VBA project.
    ///
    /// Import standalone CFB bytes through [`litchi_vba::Payload::read`] first.
    pub fn put_vba(&mut self, payload: litchi_vba::Payload) {
        self.vba_project = Some(payload);
    }

    /// Remove the configured VBA project storage.
    pub fn clear_vba(&mut self) {
        self.vba_project = None;
    }

    /// Whether a complete VBA project is configured for output.
    #[must_use]
    pub fn has_vba(&self) -> bool {
        self.vba_project.is_some()
    }

    /// Insert or replace a spelling or grammar proofing-state table.
    ///
    /// Character positions use the concatenated DOC document-part coordinate
    /// space. The final CP ceiling is validated when output is generated.
    pub fn set_proofing_table(&mut self, table: ProofingStateTable) -> Option<ProofingStateTable> {
        self.proofing_tables.set(table)
    }

    /// Replace both optional proofing tables.
    pub fn set_proofing_tables(&mut self, tables: ProofingTables) {
        self.proofing_tables = tables;
    }

    /// Access one configured proofing table.
    #[must_use]
    pub fn proofing_table(&self, feature: ProofingFeature) -> Option<&ProofingStateTable> {
        self.proofing_tables.get(feature)
    }

    /// Remove and return one configured proofing table.
    pub fn clear_proofing_table(&mut self, feature: ProofingFeature) -> Option<ProofingStateTable> {
        self.proofing_tables.remove(feature)
    }

    /// Replace all 18 associated-document string slots.
    pub fn set_associated_strings(&mut self, strings: DocumentAssociatedStrings) {
        self.associated_strings = strings;
    }

    /// Access the associated-document string table that will be written.
    #[must_use]
    pub fn associated_strings(&self) -> &DocumentAssociatedStrings {
        &self.associated_strings
    }

    /// Replace one associated-document string slot atomically.
    pub fn set_associated_string(
        &mut self,
        slot: AssociatedStringSlot,
        value: impl Into<String>,
    ) -> Result<String, WriteError> {
        self.associated_strings
            .set(slot, value)
            .map_err(|error| WriteError::InvalidData(error.to_string()))
    }

    /// Reset all associated-document string slots to empty strings.
    ///
    /// The mandatory `SttbfAssoc` structure is still emitted.
    pub fn reset_associated_strings(&mut self) {
        self.associated_strings = DocumentAssociatedStrings::default();
    }

    /// Configure the optional Word 97/2000 save-history table.
    pub fn set_saved_by_table(&mut self, table: SavedByTable) -> Option<SavedByTable> {
        self.saved_by_table.replace(table)
    }

    /// Access the configured save-history table.
    #[must_use]
    pub fn saved_by_table(&self) -> Option<&SavedByTable> {
        self.saved_by_table.as_ref()
    }

    /// Remove and return the configured save-history table.
    pub fn clear_saved_by_table(&mut self) -> Option<SavedByTable> {
        self.saved_by_table.take()
    }

    /// Configure this output as a glossary-only DOC.
    ///
    /// Item ranges use main-story UTF-16 character positions and may cover
    /// formatted text, tables, drawings, or pictures. The metadata's `ccpText`
    /// is checked against the generated main story before output is modified.
    pub fn set_glossary_metadata(
        &mut self,
        metadata: GlossaryMetadata,
    ) -> Option<GlossaryMetadata> {
        self.glossary_metadata.replace(metadata)
    }

    /// Access the configured glossary-only metadata.
    #[must_use]
    pub fn glossary_metadata(&self) -> Option<&GlossaryMetadata> {
        self.glossary_metadata.as_ref()
    }

    /// Return this writer to ordinary-document output.
    pub fn clear_glossary_metadata(&mut self) -> Option<GlossaryMetadata> {
        self.glossary_metadata.take()
    }

    /// Attach a distinct glossary-only document to this template.
    ///
    /// The attached writer must have [`Builder::set_glossary_metadata`]
    /// configured. Its main story becomes the template's `AutoText` story.
    ///
    /// # Errors
    ///
    /// Returns an error for nested or independently encrypted glossary
    /// documents and independent VBA projects. Those configurations cannot be
    /// represented by the shared DOC stream topology.
    pub fn set_attached_glossary(
        &mut self,
        glossary: Builder,
    ) -> Result<Option<Builder>, WriteError> {
        glossary.validate_as_attached_glossary()?;
        Ok(self
            .attached_glossary
            .replace(Box::new(glossary))
            .map(|previous| *previous))
    }

    /// Access the attached glossary writer.
    #[must_use]
    pub fn attached_glossary(&self) -> Option<&Builder> {
        self.attached_glossary.as_deref()
    }

    /// Mutably access the attached glossary writer.
    pub fn attached_glossary_mut(&mut self) -> Option<&mut Builder> {
        self.attached_glossary.as_deref_mut()
    }

    /// Remove and return the attached glossary writer.
    pub fn clear_attached_glossary(&mut self) -> Option<Builder> {
        self.attached_glossary.take().map(|glossary| *glossary)
    }
}

impl Builder {
    /// Add a custom paragraph, character, table, or numbering style.
    ///
    /// Custom styles occupy consecutive indices beginning at 15. The returned
    /// index can be used by the corresponding formatting properties.
    pub fn add_style(
        &mut self,
        style: crate::writer::stylesheet::StyleDefinition,
    ) -> Result<u16, WriteError> {
        let index = 15usize
            .checked_add(self.styles.len())
            .and_then(|index| u16::try_from(index).ok())
            .filter(|index| *index <= 0x0FFC)
            .ok_or_else(|| {
                WriteError::InvalidData("DOC stylesheet exceeds 4093 style slots".to_string())
            })?;
        self.styles.push(style);
        Ok(index)
    }

    /// Add a paragraph with plain text
    ///
    /// # Arguments
    ///
    /// * `text` - Paragraph text
    ///
    /// # Returns
    ///
    /// * `Result<(), WriteError>` - Success or error
    pub fn add_paragraph(&mut self, text: &str) -> Result<(), WriteError> {
        self.paragraphs.push(WritableParagraph {
            references: Vec::new(),
            runs: vec![TextRun {
                text: text.to_string(),
                formatting: CharacterFormatting::default(),
                picture_index: None,
                shape_index: None,
            }],
            formatting: ParagraphFormatting::default(),
        });
        Ok(())
    }

    /// Add a paragraph with paragraph formatting (default character formatting)
    pub fn add_formatted_paragraph(
        &mut self,
        text: &str,
        para_fmt: ParagraphFormatting,
    ) -> Result<(), WriteError> {
        self.add_paragraph_with_format(text, CharacterFormatting::default(), para_fmt)
    }

    /// Add a paragraph with formatting
    ///
    /// # Arguments
    ///
    /// * `text` - Paragraph text
    /// * `char_fmt` - Character formatting
    /// * `para_fmt` - Paragraph formatting
    pub fn add_paragraph_with_format(
        &mut self,
        text: &str,
        char_fmt: CharacterFormatting,
        para_fmt: ParagraphFormatting,
    ) -> Result<(), WriteError> {
        self.paragraphs.push(WritableParagraph {
            references: Vec::new(),
            runs: vec![TextRun {
                text: text.to_string(),
                formatting: char_fmt,
                picture_index: None,
                shape_index: None,
            }],
            formatting: para_fmt,
        });
        Ok(())
    }

    /// Add a paragraph composed of multiple runs (rich text)
    ///
    /// Each tuple is (text, character formatting) and the whole paragraph shares the
    /// given paragraph formatting.
    pub fn add_paragraph_runs(
        &mut self,
        runs: Vec<(String, CharacterFormatting)>,
        para_fmt: ParagraphFormatting,
    ) -> Result<(), WriteError> {
        if runs.is_empty() {
            return self.add_paragraph_with_format("", CharacterFormatting::default(), para_fmt);
        }
        let mut wruns = Vec::with_capacity(runs.len());
        for (text, formatting) in runs {
            wruns.push(TextRun {
                text,
                formatting,
                picture_index: None,
                shape_index: None,
            });
        }
        self.paragraphs.push(WritableParagraph {
            references: Vec::new(),
            runs: wruns,
            formatting: para_fmt,
        });
        Ok(())
    }

    /// Insert an inline picture as its own paragraph.
    ///
    /// The picture is written as a single 0x0001 picture character with
    /// sprmCFSpec and sprmCPicLocation applied ([MS-DOC] 1.3); the character
    /// points to an `OfficeArtWordDrawing` block (PICF + `OfficeArtSpContainer` +
    /// `OfficeArtFBSE` with an embedded BLIP) in the Data stream. The image
    /// bytes are stored verbatim — no re-encoding is performed.
    /// Adds a paragraph of text runs and pictures in reading order.
    ///
    /// # Errors
    ///
    /// Returns [`WriteError::InvalidData`] when the picture or shape count
    /// leaves the 32-bit range.
    pub fn add_paragraph_items(
        &mut self,
        items: Vec<super::ParagraphItem>,
        para_fmt: ParagraphFormatting,
    ) -> Result<(), WriteError> {
        let paragraph = self.writable_paragraph_from_items(items, para_fmt)?;
        if paragraph.runs.is_empty() && paragraph.references.is_empty() {
            return self.add_paragraph_with_format(
                "",
                CharacterFormatting::default(),
                paragraph.formatting,
            );
        }
        self.paragraphs.push(paragraph);
        Ok(())
    }

    fn writable_paragraph_from_items(
        &mut self,
        items: Vec<super::ParagraphItem>,
        para_fmt: ParagraphFormatting,
    ) -> Result<WritableParagraph, WriteError> {
        let mut references = Vec::new();
        let mut runs = Vec::with_capacity(items.len());
        for item in items {
            let (text, formatting, picture) = match item {
                super::ParagraphItem::Reference(id) => {
                    references.push((runs.len(), id));
                    continue;
                },
                super::ParagraphItem::Text(text, formatting) => (text, formatting, None),
                super::ParagraphItem::Picture(picture, mut formatting) => {
                    formatting.special = Some(true);
                    ("\u{0001}".to_string(), formatting, Some((picture, None)))
                },
                super::ParagraphItem::FloatingPicture(picture, position, mut formatting) => {
                    formatting.special = Some(true);
                    (
                        "\u{0008}".to_string(),
                        formatting,
                        Some((picture, Some(position))),
                    )
                },
            };
            let picture_index = match picture {
                Some((picture, floating)) => {
                    let index = u32::try_from(self.pictures.len()).map_err(|_| {
                        WriteError::InvalidData(
                            "DOC picture count exceeds the 32-bit range".to_string(),
                        )
                    })?;
                    let shape_id = self.allocate_shape_id()?;
                    self.pictures.push(WriterPicture {
                        picture,
                        shape_id,
                        floating,
                    });
                    Some(index)
                },
                None => None,
            };
            runs.push(TextRun {
                text,
                formatting,
                picture_index,
                shape_index: None,
            });
        }
        Ok(WritableParagraph {
            references,
            runs,
            formatting: para_fmt,
        })
    }

    pub fn insert_picture(
        &mut self,
        picture: crate::writer::images::Picture,
    ) -> Result<(), WriteError> {
        self.insert_picture_run(picture, None, "\u{0001}")
    }

    /// Insert a floating picture anchored to its own paragraph.
    ///
    /// The anchor is a single 0x0008 character with sprmCFSpec applied
    /// ([MS-DOC] 1.3). The image is stored as a delayed OfficeArt BLIP in the
    /// WordDocument stream and selected by the picture-frame shape's BSE. The
    /// anchor character position is recorded in the Main Document's
    /// `PlcfSpa` together with an `OfficeArtContent` drawing group
    /// (fcDggInfo), so readers can resolve the anchor to position and image.
    pub fn insert_floating_picture(
        &mut self,
        picture: crate::writer::images::Picture,
        position: crate::writer::images::FloatingPosition,
    ) -> Result<(), WriteError> {
        self.insert_picture_run(picture, Some(position), "\u{0008}")
    }

    /// Shared tail of `insert_picture`/`insert_floating_picture`: queue the
    /// picture and append a single-character anchor paragraph.
    fn insert_picture_run(
        &mut self,
        picture: crate::writer::images::Picture,
        floating: Option<crate::writer::images::FloatingPosition>,
        anchor: &str,
    ) -> Result<(), WriteError> {
        let picture_index = u32::try_from(self.pictures.len()).map_err(|_| {
            WriteError::InvalidData("DOC picture count exceeds the 32-bit range".to_string())
        })?;
        let shape_id = self.allocate_shape_id()?;
        self.pictures.push(WriterPicture {
            picture,
            shape_id,
            floating,
        });
        self.paragraphs.push(WritableParagraph {
            references: Vec::new(),
            runs: vec![TextRun {
                text: anchor.to_string(),
                formatting: CharacterFormatting {
                    special: Some(true),
                    ..CharacterFormatting::default()
                },
                picture_index: Some(picture_index),
                shape_index: None,
            }],
            formatting: ParagraphFormatting::default(),
        });
        Ok(())
    }

    /// Shared tail of `insert_floating_shape`/`insert_floating_text_box`.
    fn insert_shape_run(
        &mut self,
        shape: crate::writer::shapes::Shape,
        position: crate::writer::images::FloatingPosition,
        text: Option<String>,
    ) -> Result<(), WriteError> {
        let shape_index = u32::try_from(self.shapes.len()).map_err(|_| {
            WriteError::InvalidData("DOC shape count exceeds the 32-bit range".to_string())
        })?;
        let shape_id = self.allocate_shape_id()?;
        self.shapes.push(WriterShape {
            shape,
            shape_id,
            position,
            text,
        });
        self.paragraphs.push(WritableParagraph {
            references: Vec::new(),
            runs: vec![TextRun {
                text: "\u{0008}".to_string(),
                formatting: CharacterFormatting {
                    special: Some(true),
                    ..CharacterFormatting::default()
                },
                picture_index: None,
                shape_index: Some(shape_index),
            }],
            formatting: ParagraphFormatting::default(),
        });
        Ok(())
    }

    /// Insert a floating primitive drawing shape anchored to its own paragraph.
    ///
    /// The anchor is a single 0x0008 character with sprmCFSpec applied, and
    /// the shape is emitted into the document's drawing group (fcDggInfo
    /// `OfficeArtContent`) with its position recorded in the Main Document's
    /// `PlcfSpa` — the same mechanism as floating pictures ([MS-DOC] 1.3).
    ///
    /// Shape text (text boxes) is not supported; see
    /// [`crate::writer::shapes::Shape`].
    pub fn insert_floating_shape(
        &mut self,
        shape: crate::writer::shapes::Shape,
        position: crate::writer::images::FloatingPosition,
    ) -> Result<(), WriteError> {
        self.insert_shape_run(shape, position, None)
    }

    /// Insert a floating text box anchored to its own paragraph.
    ///
    /// Anchoring and positioning work like [`Self::insert_floating_shape`],
    /// but the shape is emitted as an msosptTextBox with an
    /// `OfficeArtClientTextbox` record whose TXID links it to an entry in the
    /// textbox story ([MS-DOC] `PlcftxbxTxt`). The story text is appended to
    /// the `WordDocument` stream after the endnote story and counted in
    /// ccpTxbx. The text is plain: `\n` (or `\r` / `"\r\n"`) separates
    /// paragraphs; no character or paragraph formatting is applied.
    pub fn insert_floating_text_box(
        &mut self,
        shape: crate::writer::shapes::Shape,
        position: crate::writer::images::FloatingPosition,
        text: impl Into<String>,
    ) -> Result<(), WriteError> {
        self.insert_shape_run(shape, position, Some(text.into()))
    }

    /// Insert a text box anchored in the given header.
    ///
    /// The anchor is a single 0x0008 paragraph appended to that header's
    /// paragraphs (created when absent); position and wrapping work like
    /// [`Self::insert_floating_text_box`], but the shape position is recorded
    /// in the Header Document's `PlcfSpaHdr`, the text goes to the header
    /// textbox story (counted in ccpHdrTxbx, linked through `PlcfHdrtxbxTxt`),
    /// and the shape joins the Header Document drawing of the fcDggInfo
    /// `OfficeArtContent`. Header floating items use their own shape-id cluster
    /// starting at 2049, so they never collide with main-story shapes.
    ///
    /// Set or replace header paragraphs BEFORE calling this method: the
    /// anchor lives in paragraphs this method appends, and replacing the
    /// header's paragraph list afterwards drops the anchor.
    pub fn insert_header_text_box(
        &mut self,
        kind: HeaderKind,
        shape: crate::writer::shapes::Shape,
        position: crate::writer::images::FloatingPosition,
        text: impl Into<String>,
    ) -> Result<(), WriteError> {
        let shape_id = self.allocate_header_shape_id()?;
        let item_index = u32::try_from(self.header_shapes.len()).map_err(|_| {
            WriteError::InvalidData(
                "DOC header text box count exceeds the 32-bit range".to_string(),
            )
        })?;
        self.header_shapes.push(WriterShape {
            shape,
            shape_id,
            position,
            text: Some(text.into()),
        });
        self.append_header_anchor(kind, FloatingAnchorKind::Shape(item_index))
    }

    /// Insert a floating picture anchored in the given header (the classic
    /// letterhead logo / watermark pattern).
    ///
    /// Anchoring works like the header text-box path: the image is
    /// stored as a delayed OfficeArt BLIP in the WordDocument stream
    /// selected by the picture-frame shape's BSE. The 0x0008 anchor character
    /// is positioned through the `PlcfSpaHdr` and rendered as a
    /// picture-frame shape in the Header Document drawing.
    pub fn insert_header_picture(
        &mut self,
        kind: HeaderKind,
        picture: crate::writer::images::Picture,
        position: crate::writer::images::FloatingPosition,
    ) -> Result<(), WriteError> {
        let shape_id = self.allocate_header_shape_id()?;
        let item_index = u32::try_from(self.header_pictures.len()).map_err(|_| {
            WriteError::InvalidData("DOC header picture count exceeds the 32-bit range".to_string())
        })?;
        self.header_pictures.push(WriterPicture {
            picture,
            shape_id,
            floating: Some(position),
        });
        self.append_header_anchor(kind, FloatingAnchorKind::Picture(item_index))
    }

    /// Insert a floating picture into a section-specific header or footer.
    ///
    /// The picture is retained in the selected story and its anchor is
    /// emitted after that story's existing paragraphs. This is useful when a
    /// source package has a picture in a section-owned header or footer;
    /// callers that need a paragraph-relative inline placement can use the
    /// same story selection and provide the source's resolved position.
    pub fn insert_section_header_picture(
        &mut self,
        section: usize,
        kind: SectionHeaderFooterKind,
        picture: crate::writer::images::Picture,
        position: crate::writer::images::FloatingPosition,
    ) -> Result<(), WriteError> {
        let shape_id = self.allocate_header_shape_id()?;
        let item_index = u32::try_from(self.header_pictures.len()).map_err(|_| {
            WriteError::InvalidData("DOC header picture count exceeds the 32-bit range".to_string())
        })?;
        self.header_pictures.push(WriterPicture {
            picture,
            shape_id,
            floating: Some(position),
        });
        if self.section_header_footers.len() <= section {
            self.section_header_footers
                .resize_with(section + 1, SectionHeaderFooter::default);
        }
        let selected = &mut self.section_header_footers[section];
        let blocks = match kind {
            SectionHeaderFooterKind::OddHeader => &mut selected.odd_header,
            SectionHeaderFooterKind::EvenHeader => &mut selected.even_header,
            SectionHeaderFooterKind::FirstHeader => &mut selected.first_header,
            SectionHeaderFooterKind::OddFooter => &mut selected.odd_footer,
            SectionHeaderFooterKind::EvenFooter => &mut selected.even_footer,
            SectionHeaderFooterKind::FirstFooter => &mut selected.first_footer,
        };
        let blocks = blocks.get_or_insert_with(Vec::new);
        let paragraph_index = Self::header_data_paragraph_count(blocks);
        blocks.push(HeaderFooterBlockData::Paragraph(
            writable_paragraph_from_runs(
                vec![(
                    "\u{0008}".to_string(),
                    CharacterFormatting {
                        special: Some(true),
                        ..CharacterFormatting::default()
                    },
                )],
                ParagraphFormatting::default(),
            ),
        ));
        let slot = section
            .checked_mul(6)
            .and_then(|base| base.checked_add(HEADER_SLOT_BASE + kind.relative_slot()))
            .ok_or_else(|| {
                WriteError::InvalidData("DOC header picture section slot overflows".to_string())
            })?;
        self.header_anchors.push(HeaderAnchor {
            slot,
            paragraph_index,
            kind: FloatingAnchorKind::Picture(item_index),
        });
        Ok(())
    }

    /// Allocate the next header-drawing shape id from the header cluster.
    fn allocate_header_shape_id(&mut self) -> Result<u32, WriteError> {
        let count = self.header_shapes.len() + self.header_pictures.len();
        let index = u32::try_from(count).map_err(|_| {
            WriteError::InvalidData(
                "DOC header floating item count exceeds the 32-bit range".to_string(),
            )
        })?;
        Ok(crate::writer::images::HEADER_FIRST_SHAPE_ID + index)
    }

    /// Append a 0x0008 anchor paragraph to the given header and record it.
    fn append_header_anchor(
        &mut self,
        kind: HeaderKind,
        anchor_kind: FloatingAnchorKind,
    ) -> Result<(), WriteError> {
        let blocks = match kind {
            HeaderKind::Odd => &mut self.header_odd,
            HeaderKind::Even => &mut self.header_even,
            HeaderKind::FirstPage => &mut self.header_first,
        };
        let blocks = blocks.get_or_insert_with(Vec::new);
        let paragraph_index = Self::header_data_paragraph_count(blocks);
        blocks.push(HeaderFooterBlockData::Paragraph(
            writable_paragraph_from_runs(
                vec![(
                    "\u{0008}".to_string(),
                    CharacterFormatting {
                        special: Some(true),
                        ..CharacterFormatting::default()
                    },
                )],
                ParagraphFormatting::default(),
            ),
        ));
        self.header_anchors.push(HeaderAnchor {
            slot: kind.slot(),
            paragraph_index,
            kind: anchor_kind,
        });
        Ok(())
    }

    /// Allocate the next shape id from the sequence shared by pictures and
    /// drawing shapes (group shape ids start one below the first picture id).
    pub(in crate::writer::core) fn allocate_shape_id(&mut self) -> Result<u32, WriteError> {
        let shape_id = self.next_shape_id;
        self.next_shape_id = self
            .next_shape_id
            .checked_add(1)
            .ok_or_else(|| WriteError::InvalidData("DOC shape ids exhausted".to_string()))?;
        Ok(shape_id)
    }

    /// Add a hyperlink paragraph using Word field codes (HYPERLINK)
    ///
    /// This creates a field sequence:
    /// - 0x0013 (field begin, fSpec=1)
    /// - Instruction text: `HYPERLINK "url"` (field-vanished)
    /// - 0x0014 (field separator, fSpec=1)
    /// - Display text
    /// - 0x0015 (field end, fSpec=1)
    ///
    /// # Arguments
    /// - `display_text` - Visible link text shown in the document
    /// - `url` - Target URL for the hyperlink (quotes will be escaped)
    /// - `para_fmt` - Paragraph formatting to apply to this paragraph
    pub fn add_hyperlink(
        &mut self,
        display_text: &str,
        url: &str,
        mut para_fmt: ParagraphFormatting,
    ) -> Result<(), WriteError> {
        // Stage: Implementing hyperlinks using field codes

        // Escape quotes inside URL by doubling them per Word field syntax
        let escaped = url.replace('"', "\"\"");
        let instr = format!("HYPERLINK \"{escaped}\"");

        // Default hyperlink visual style (blue + single underline)
        let link_fmt = CharacterFormatting {
            underline: Some(true),
            color: Some((0x00, 0x00, 0xFF)),
            ..CharacterFormatting::default()
        };

        // Field begin/separator/end special chars
        let spec_fmt = CharacterFormatting {
            special: Some(true),
            ..CharacterFormatting::default()
        };

        // Field instruction should be hidden (vanished) but not special
        let instr_fmt = CharacterFormatting {
            field_vanish: Some(true),
            ..CharacterFormatting::default()
        };

        let runs = vec![
            ("\u{0013}".to_string(), spec_fmt.clone()), // fldBegin
            (instr, instr_fmt),                         // instruction text (hidden)
            ("\u{0014}".to_string(), spec_fmt.clone()), // fldSep
            (display_text.to_string(), link_fmt),       // display text
            ("\u{0015}".to_string(), spec_fmt),         // fldEnd
        ];

        // Keep consistent paragraph spacing defaults for hyperlink paragraph (no auto spacing)
        if para_fmt.space_before_auto.is_none() {
            para_fmt.space_before_auto = Some(false);
        }
        if para_fmt.space_after_auto.is_none() {
            para_fmt.space_after_auto = Some(false);
        }

        self.add_paragraph_runs(runs, para_fmt)
    }

    /// Choose whether even pages use their own header and footer stories.
    /// By default, supplying an even header or footer enables facing pages.
    pub fn set_facing_pages(&mut self, enabled: bool) {
        self.facing_pages = Some(enabled);
    }

    /// Set the odd-page header text (`HeaderStories` index 7)
    pub fn set_odd_header(&mut self, text: &str) {
        self.header_odd = Some(vec![HeaderFooterBlockData::Paragraph(
            writable_paragraph_from_runs(
                vec![(text.to_owned(), CharacterFormatting::default())],
                ParagraphFormatting::default(),
            ),
        )]);
    }
    /// Set the even-page header text (`HeaderStories` index 6)
    pub fn set_even_header(&mut self, text: &str) {
        self.header_even = Some(vec![HeaderFooterBlockData::Paragraph(
            writable_paragraph_from_runs(
                vec![(text.to_owned(), CharacterFormatting::default())],
                ParagraphFormatting::default(),
            ),
        )]);
    }
    /// Set the first-page header text (`HeaderStories` index 10)
    pub fn set_first_header(&mut self, text: &str) {
        self.header_first = Some(vec![HeaderFooterBlockData::Paragraph(
            writable_paragraph_from_runs(
                vec![(text.to_owned(), CharacterFormatting::default())],
                ParagraphFormatting::default(),
            ),
        )]);
    }
    /// Set the odd-page footer text (`HeaderStories` index 9)
    pub fn set_odd_footer(&mut self, text: &str) {
        self.footer_odd = Some(vec![HeaderFooterBlockData::Paragraph(
            writable_paragraph_from_runs(
                vec![(text.to_owned(), CharacterFormatting::default())],
                ParagraphFormatting::default(),
            ),
        )]);
    }
    /// Set the even-page footer text (`HeaderStories` index 8)
    pub fn set_even_footer(&mut self, text: &str) {
        self.footer_even = Some(vec![HeaderFooterBlockData::Paragraph(
            writable_paragraph_from_runs(
                vec![(text.to_owned(), CharacterFormatting::default())],
                ParagraphFormatting::default(),
            ),
        )]);
    }
    /// Set the first-page footer text (`HeaderStories` index 11)
    pub fn set_first_footer(&mut self, text: &str) {
        self.footer_first = Some(vec![HeaderFooterBlockData::Paragraph(
            writable_paragraph_from_runs(
                vec![(text.to_owned(), CharacterFormatting::default())],
                ParagraphFormatting::default(),
            ),
        )]);
    }

    /// Set formatted odd-page header paragraphs (`HeaderStories` index 7).
    pub fn set_odd_header_paragraphs(
        &mut self,
        paragraphs: Vec<HeaderFooterParagraph>,
    ) -> Result<(), WriteError> {
        let blocks = self.materialize_header_blocks(
            7,
            paragraphs
                .into_iter()
                .map(HeaderFooterBlock::Paragraph)
                .collect(),
        )?;
        self.header_odd = Some(blocks);
        Ok(())
    }

    /// Set formatted even-page header paragraphs (`HeaderStories` index 6).
    pub fn set_even_header_paragraphs(
        &mut self,
        paragraphs: Vec<HeaderFooterParagraph>,
    ) -> Result<(), WriteError> {
        let blocks = self.materialize_header_blocks(
            6,
            paragraphs
                .into_iter()
                .map(HeaderFooterBlock::Paragraph)
                .collect(),
        )?;
        self.header_even = Some(blocks);
        Ok(())
    }

    /// Set formatted first-page header paragraphs (`HeaderStories` index 10).
    pub fn set_first_header_paragraphs(
        &mut self,
        paragraphs: Vec<HeaderFooterParagraph>,
    ) -> Result<(), WriteError> {
        let blocks = self.materialize_header_blocks(
            10,
            paragraphs
                .into_iter()
                .map(HeaderFooterBlock::Paragraph)
                .collect(),
        )?;
        self.header_first = Some(blocks);
        Ok(())
    }

    /// Set formatted odd-page footer paragraphs (`HeaderStories` index 9).
    pub fn set_odd_footer_paragraphs(
        &mut self,
        paragraphs: Vec<HeaderFooterParagraph>,
    ) -> Result<(), WriteError> {
        let blocks = self.materialize_header_blocks(
            9,
            paragraphs
                .into_iter()
                .map(HeaderFooterBlock::Paragraph)
                .collect(),
        )?;
        self.footer_odd = Some(blocks);
        Ok(())
    }

    /// Set formatted even-page footer paragraphs (`HeaderStories` index 8).
    pub fn set_even_footer_paragraphs(
        &mut self,
        paragraphs: Vec<HeaderFooterParagraph>,
    ) -> Result<(), WriteError> {
        let blocks = self.materialize_header_blocks(
            8,
            paragraphs
                .into_iter()
                .map(HeaderFooterBlock::Paragraph)
                .collect(),
        )?;
        self.footer_even = Some(blocks);
        Ok(())
    }

    /// Set formatted first-page footer paragraphs (`HeaderStories` index 11).
    pub fn set_first_footer_paragraphs(
        &mut self,
        paragraphs: Vec<HeaderFooterParagraph>,
    ) -> Result<(), WriteError> {
        let blocks = self.materialize_header_blocks(
            11,
            paragraphs
                .into_iter()
                .map(HeaderFooterBlock::Paragraph)
                .collect(),
        )?;
        self.footer_first = Some(blocks);
        Ok(())
    }

    /// Set formatted header or footer paragraphs for one main-story section.
    pub fn set_section_header_footer(
        &mut self,
        section: usize,
        kind: SectionHeaderFooterKind,
        paragraphs: Vec<HeaderFooterParagraph>,
    ) -> Result<(), WriteError> {
        self.set_section_header_footer_blocks(
            section,
            kind,
            paragraphs
                .into_iter()
                .map(HeaderFooterBlock::Paragraph)
                .collect(),
        )
    }

    /// Set a section-specific header or footer from typed paragraphs and
    /// tables, preserving their document order.
    pub fn set_section_header_footer_blocks(
        &mut self,
        section: usize,
        kind: SectionHeaderFooterKind,
        blocks: Vec<HeaderFooterBlock>,
    ) -> Result<(), WriteError> {
        let slot = section
            .checked_mul(6)
            .and_then(|base| base.checked_add(HEADER_SLOT_BASE + kind.relative_slot()))
            .ok_or_else(|| {
                WriteError::InvalidData("DOC header/footer section slot overflows".to_string())
            })?;
        let blocks = self.materialize_header_blocks(slot, blocks)?;
        if self.section_header_footers.len() <= section {
            self.section_header_footers
                .resize_with(section + 1, SectionHeaderFooter::default);
        }
        let target = &mut self.section_header_footers[section];
        match kind {
            SectionHeaderFooterKind::OddHeader => target.odd_header = Some(blocks),
            SectionHeaderFooterKind::EvenHeader => target.even_header = Some(blocks),
            SectionHeaderFooterKind::FirstHeader => target.first_header = Some(blocks),
            SectionHeaderFooterKind::OddFooter => target.odd_footer = Some(blocks),
            SectionHeaderFooterKind::EvenFooter => target.even_footer = Some(blocks),
            SectionHeaderFooterKind::FirstFooter => target.first_footer = Some(blocks),
        }
        Ok(())
    }

    /// Set a section-specific header or footer from typed text and picture
    /// items, preserving each picture's paragraph/run position.
    pub fn set_section_header_footer_items(
        &mut self,
        section: usize,
        kind: SectionHeaderFooterKind,
        paragraphs: Vec<HeaderFooterParagraph>,
    ) -> Result<(), WriteError> {
        self.set_section_header_footer_blocks(
            section,
            kind,
            paragraphs
                .into_iter()
                .map(HeaderFooterBlock::Paragraph)
                .collect(),
        )
    }

    fn materialize_header_blocks(
        &mut self,
        slot: usize,
        blocks: Vec<HeaderFooterBlock>,
    ) -> Result<Vec<HeaderFooterBlockData>, WriteError> {
        validate_header_footer_blocks(&blocks)?;
        let mut paragraph_index = 0usize;
        blocks
            .into_iter()
            .map(|block| self.materialize_header_block(slot, block, &mut paragraph_index))
            .collect()
    }

    fn materialize_header_block(
        &mut self,
        slot: usize,
        block: HeaderFooterBlock,
        paragraph_index: &mut usize,
    ) -> Result<HeaderFooterBlockData, WriteError> {
        match block {
            HeaderFooterBlock::Paragraph(paragraph) => {
                let paragraph =
                    self.materialize_header_paragraph(slot, paragraph, *paragraph_index)?;
                *paragraph_index = paragraph_index.saturating_add(1);
                Ok(HeaderFooterBlockData::Paragraph(paragraph))
            },
            HeaderFooterBlock::Table(table) => Ok(HeaderFooterBlockData::Table(
                self.materialize_header_table(slot, table, paragraph_index)?,
            )),
        }
    }

    fn materialize_header_table(
        &mut self,
        slot: usize,
        table: HeaderFooterTable,
        paragraph_index: &mut usize,
    ) -> Result<WritableTable, WriteError> {
        let rows = table
            .rows
            .into_iter()
            .map(|row| {
                let cells = row
                    .cells
                    .into_iter()
                    .map(|cell| self.materialize_header_cell(slot, cell, paragraph_index))
                    .collect::<Result<Vec<_>, _>>()?;
                Ok(TableRow {
                    cells,
                    formatting: row.formatting,
                })
            })
            .collect::<Result<Vec<_>, WriteError>>()?;
        Ok(WritableTable {
            rows,
            after_paragraphs: None,
        })
    }

    fn materialize_header_cell(
        &mut self,
        slot: usize,
        cell: HeaderFooterTableCell,
        paragraph_index: &mut usize,
    ) -> Result<TableCell, WriteError> {
        let mut paragraphs = Vec::new();
        let mut nested_tables = Vec::new();
        for block in cell.blocks {
            match block {
                HeaderFooterBlock::Paragraph(paragraph) => {
                    paragraphs.push(self.materialize_header_paragraph(
                        slot,
                        paragraph,
                        *paragraph_index,
                    )?);
                    *paragraph_index = paragraph_index.saturating_add(1);
                },
                HeaderFooterBlock::Table(table) => {
                    if paragraphs.is_empty() {
                        paragraphs.push(writable_paragraph_from_runs(
                            Vec::new(),
                            ParagraphFormatting::default(),
                        ));
                        *paragraph_index = paragraph_index.saturating_add(1);
                    }
                    let mut nested = self.materialize_header_table(slot, table, paragraph_index)?;
                    nested.after_paragraphs = Some(paragraphs.len());
                    nested_tables.push(nested);
                },
            }
        }
        if paragraphs.is_empty() {
            paragraphs.push(writable_paragraph_from_runs(
                vec![(String::new(), CharacterFormatting::default())],
                ParagraphFormatting::default(),
            ));
            *paragraph_index = paragraph_index.saturating_add(1);
        }
        Ok(TableCell {
            paragraphs,
            nested_tables,
        })
    }

    fn materialize_header_paragraph(
        &mut self,
        slot: usize,
        paragraph: HeaderFooterParagraph,
        paragraph_index: usize,
    ) -> Result<WritableParagraph, WriteError> {
        let Some(items) = paragraph.items() else {
            return Ok(writable_paragraph_from_runs(
                paragraph.runs,
                paragraph.formatting,
            ));
        };
        let mut runs = Vec::with_capacity(items.len());
        for (run_index, item) in items.iter().enumerate() {
            match item {
                super::ParagraphItem::Reference(_) => {
                    return Err(WriteError::InvalidData(
                        "DOC headers and footers cannot contain note references".into(),
                    ));
                },
                super::ParagraphItem::Text(text, formatting) => {
                    runs.push(TextRun {
                        text: text.clone(),
                        formatting: formatting.clone(),
                        picture_index: None,
                        shape_index: None,
                    });
                },
                super::ParagraphItem::Picture(picture, formatting)
                | super::ParagraphItem::FloatingPicture(picture, _, formatting) => {
                    let floating = match item {
                        super::ParagraphItem::FloatingPicture(_, position, _) => Some(*position),
                        super::ParagraphItem::Picture(_, _) => None,
                        super::ParagraphItem::Reference(_) | super::ParagraphItem::Text(_, _) => {
                            unreachable!()
                        },
                    };
                    let shape_id = self.allocate_header_shape_id()?;
                    let picture_index =
                        u32::try_from(self.header_pictures.len()).map_err(|_| {
                            WriteError::InvalidData(
                                "DOC header picture count exceeds the 32-bit range".to_string(),
                            )
                        })?;
                    self.header_pictures.push(WriterPicture {
                        picture: picture.clone(),
                        shape_id,
                        floating,
                    });
                    let mut formatting = formatting.clone();
                    formatting.special = Some(true);
                    let text = if floating.is_some() {
                        "\u{0008}"
                    } else {
                        "\u{0001}"
                    };
                    runs.push(TextRun {
                        text: text.to_string(),
                        formatting,
                        picture_index: Some(picture_index),
                        shape_index: None,
                    });
                    let _ = (slot, paragraph_index, run_index);
                },
            }
        }
        Ok(WritableParagraph {
            references: Vec::new(),
            runs,
            formatting: paragraph.formatting,
        })
    }

    fn header_data_paragraph_count(blocks: &[HeaderFooterBlockData]) -> usize {
        blocks
            .iter()
            .map(|block| match block {
                HeaderFooterBlockData::Paragraph(_) => 1,
                HeaderFooterBlockData::Table(table) => table
                    .rows
                    .iter()
                    .flat_map(|row| row.cells.iter())
                    .map(|cell| {
                        cell.paragraphs.len()
                            + cell
                                .nested_tables
                                .iter()
                                .map(|nested| {
                                    Self::header_data_paragraph_count(&[
                                        HeaderFooterBlockData::Table(nested.clone()),
                                    ])
                                })
                                .sum::<usize>()
                    })
                    .sum::<usize>()
                    .saturating_add(1),
            })
            .sum()
    }

    /// Add a footnote to the document.
    ///
    /// The `ref_position` in `FootnoteEntry` is the character position
    /// in the main document where the footnote reference marker appears.
    pub fn add_footnote(&mut self, entry: FootnoteEntry) {
        self.footnotes.push(entry.into());
    }

    /// Add an endnote to the document.
    pub fn add_endnote(&mut self, entry: FootnoteEntry) {
        self.endnotes.push(entry.into());
    }

    /// Add a point or ranged comment to the document.
    pub fn add_comment(&mut self, entry: CommentEntry) {
        self.comments.push((entry, None));
    }

    /// Add a comment and keep the host paragraph mark independent of its reference.
    pub fn add_comment_with_mark(
        &mut self,
        entry: CommentEntry,
        end: crate::writer::footnotes::MarkFormat,
    ) -> crate::writer::footnotes::Reference {
        let index = self.comments.len();
        self.comments.push((entry, Some(end)));
        crate::writer::footnotes::Reference(crate::writer::footnotes::ReferenceId::Comment(index))
    }

    /// Add a standard bookmark to the document.
    pub fn add_bookmark(&mut self, entry: BookmarkEntry) {
        self.bookmarks.push(entry);
    }

    /// Add an inert smart-tag bookmark and property bag.
    pub fn add_smart_tag(&mut self, entry: SmartTagEntry) {
        self.smart_tags.push(entry);
    }

    /// Add one contiguous smart-tag recognizer-state range.
    ///
    /// Ranges are serialized in insertion order and must form a contiguous CP
    /// sequence when the document is saved.
    pub fn add_smart_tag_recognizer_range(&mut self, range: SmartTagRecognizerRange) {
        self.smart_tag_recognizer_ranges.push(range);
    }

    /// Add a list structure definition.
    pub fn add_list(&mut self, list: ListStructure) {
        self.numbering.add_list(list);
    }

    /// Add a list structure definition whose levels carry their formatting,
    /// in level order. A bullet level keeps its single number-text character.
    pub fn add_formatted_list(
        &mut self,
        list: ListStructure,
        definition: ListStructureMetadata,
        levels: Vec<ListLevelFormatting>,
    ) {
        self.numbering.add_formatted_list(list, definition, levels);
    }

    /// Add a list format override.
    pub fn add_list_override(&mut self, lfo: ListFormatOverride) {
        self.numbering.add_override(lfo);
    }

    /// Add per-level start overrides to one list instance.
    pub fn add_list_override_start_values(
        &mut self,
        lfo: ListFormatOverride,
        overrides: &[(u8, u32)],
    ) -> Result<(), WriteError> {
        self.numbering.add_override_start_values(lfo, overrides)
    }

    /// Set names parallel to the document's list definitions.
    pub fn set_list_names(&mut self, table: ListNamesTable) {
        self.numbering.set_list_names(table);
    }

    /// Set template codes parallel to the document's list definitions.
    pub fn set_list_templates(&mut self, table: ListTemplateTable) {
        self.numbering.set_list_templates(table);
    }
}

impl Builder {
    /// A table nested in one cell of a document table.
    ///
    /// DOC stores nested tables in the same text stream as their containing
    /// cell.  The handle returned here keeps that relationship while callers
    /// populate the nested rows and cells.
    pub fn add_nested_table_in_cell(
        &mut self,
        table_idx: usize,
        row: usize,
        col: usize,
        rows: usize,
        cols: usize,
    ) -> Result<NestedTable<'_>, WriteError> {
        if rows == 0 || cols == 0 {
            return Err(WriteError::InvalidData(
                "Nested table must have at least 1 row and 1 column".to_string(),
            ));
        }
        if cols > 63 {
            return Err(WriteError::InvalidData(
                "DOC nested table rows cannot exceed 63 cells".to_string(),
            ));
        }
        let mut table = WritableTable {
            rows: Vec::new(),
            after_paragraphs: None,
        };
        for _ in 0..rows {
            let mut row_data = TableRow {
                cells: Vec::with_capacity(cols),
                formatting: crate::writer::tap::TableRow {
                    cells: Vec::with_capacity(cols),
                    ..crate::writer::tap::TableRow::default()
                },
            };
            for column in 0..cols {
                row_data.cells.push(TableCell {
                    paragraphs: vec![WritableParagraph {
                        references: Vec::new(),
                        runs: vec![TextRun {
                            text: String::new(),
                            formatting: CharacterFormatting::default(),
                            picture_index: None,
                            shape_index: None,
                        }],
                        formatting: ParagraphFormatting::default(),
                    }],
                    nested_tables: Vec::new(),
                });
                const DEFAULT_TABLE_WIDTH: u32 = 8640;
                let left = DEFAULT_TABLE_WIDTH * column as u32 / cols as u32;
                let right = DEFAULT_TABLE_WIDTH * (column + 1) as u32 / cols as u32;
                row_data
                    .formatting
                    .cells
                    .push(crate::writer::tap::TableCell {
                        width: (right - left) as u16,
                        merged: false,
                        ..crate::writer::tap::TableCell::default()
                    });
            }
            table.rows.push(row_data);
        }
        let cell = self.table_cell_mut(table_idx, row, col)?;
        let nested_index = cell.nested_tables.len();
        cell.nested_tables.push(table);
        Ok(NestedTable {
            builder: self,
            table_idx,
            row,
            col,
            nested_index,
        })
    }

    fn nested_table_mut(
        &mut self,
        table_idx: usize,
        row: usize,
        col: usize,
        nested_index: usize,
    ) -> Result<&mut WritableTable, WriteError> {
        let cell = self.table_cell_mut(table_idx, row, col)?;
        cell.nested_tables
            .get_mut(nested_index)
            .ok_or_else(|| WriteError::InvalidData("Nested table not found".to_string()))
    }

    /// Add a nested table below a previously returned table path.
    pub fn add_nested_table_path_in_cell(
        &mut self,
        parent: &TablePath,
        row: usize,
        col: usize,
        rows: usize,
        cols: usize,
    ) -> Result<TablePath, WriteError> {
        if rows == 0 || cols == 0 || cols > 63 {
            return Err(WriteError::InvalidData(
                "Nested table dimensions are outside the supported range".to_string(),
            ));
        }
        let mut table = WritableTable {
            rows: Vec::new(),
            after_paragraphs: None,
        };
        for _ in 0..rows {
            let mut row_data = TableRow {
                cells: Vec::with_capacity(cols),
                formatting: crate::writer::tap::TableRow {
                    cells: Vec::with_capacity(cols),
                    ..crate::writer::tap::TableRow::default()
                },
            };
            for column in 0..cols {
                row_data.cells.push(TableCell {
                    paragraphs: vec![WritableParagraph {
                        references: Vec::new(),
                        runs: vec![TextRun {
                            text: String::new(),
                            formatting: CharacterFormatting::default(),
                            picture_index: None,
                            shape_index: None,
                        }],
                        formatting: ParagraphFormatting::default(),
                    }],
                    nested_tables: Vec::new(),
                });
                let left = 8640_u32 * column as u32 / cols as u32;
                let right = 8640_u32 * (column + 1) as u32 / cols as u32;
                row_data
                    .formatting
                    .cells
                    .push(crate::writer::tap::TableCell {
                        width: (right - left) as u16,
                        merged: false,
                        ..crate::writer::tap::TableCell::default()
                    });
            }
            table.rows.push(row_data);
        }
        let current = self.table_path_mut(parent)?;
        let cell = current
            .rows
            .get_mut(row)
            .and_then(|row| row.cells.get_mut(col))
            .ok_or_else(|| WriteError::InvalidData("Nested table cell not found".to_string()))?;
        let nested_index = cell.nested_tables.len();
        cell.nested_tables.push(table);
        let mut path = parent.clone();
        path.locations.push(NestedLocation {
            row,
            col,
            nested_index,
        });
        Ok(path)
    }

    /// Place a nested table after this many paragraphs of its parent cell.
    #[doc(hidden)]
    pub fn position_nested_table(
        &mut self,
        path: &TablePath,
        paragraphs: usize,
    ) -> Result<(), WriteError> {
        self.table_path_mut(path)?.after_paragraphs = Some(paragraphs);
        Ok(())
    }

    pub fn set_table_path_cell_paragraph_runs(
        &mut self,
        path: &TablePath,
        row: usize,
        col: usize,
        runs: Vec<(String, CharacterFormatting)>,
        formatting: ParagraphFormatting,
    ) -> Result<(), WriteError> {
        let table = self.table_path_mut(path)?;
        let cell = table
            .rows
            .get_mut(row)
            .and_then(|row| row.cells.get_mut(col))
            .ok_or_else(|| WriteError::InvalidData("Nested table cell not found".to_string()))?;
        cell.paragraphs = vec![writable_paragraph_from_runs(runs, formatting)];
        Ok(())
    }

    /// Replace a nested table cell with one paragraph composed of typed text
    /// and picture items.
    pub fn set_table_path_cell_paragraph_items(
        &mut self,
        path: &TablePath,
        row: usize,
        col: usize,
        items: Vec<super::ParagraphItem>,
        formatting: ParagraphFormatting,
    ) -> Result<(), WriteError> {
        let paragraph = self.writable_paragraph_from_items(items, formatting)?;
        let table = self.table_path_mut(path)?;
        let cell = table
            .rows
            .get_mut(row)
            .and_then(|row| row.cells.get_mut(col))
            .ok_or_else(|| WriteError::InvalidData("Nested table cell not found".to_string()))?;
        cell.paragraphs = vec![paragraph];
        Ok(())
    }

    pub fn append_table_path_cell_paragraph_runs(
        &mut self,
        path: &TablePath,
        row: usize,
        col: usize,
        runs: Vec<(String, CharacterFormatting)>,
        formatting: ParagraphFormatting,
    ) -> Result<(), WriteError> {
        let table = self.table_path_mut(path)?;
        let cell = table
            .rows
            .get_mut(row)
            .and_then(|row| row.cells.get_mut(col))
            .ok_or_else(|| WriteError::InvalidData("Nested table cell not found".to_string()))?;
        cell.paragraphs
            .push(writable_paragraph_from_runs(runs, formatting));
        Ok(())
    }

    /// Append a paragraph composed of typed text and picture items to a
    /// nested table cell.
    pub fn append_table_path_cell_paragraph_items(
        &mut self,
        path: &TablePath,
        row: usize,
        col: usize,
        items: Vec<super::ParagraphItem>,
        formatting: ParagraphFormatting,
    ) -> Result<(), WriteError> {
        let paragraph = self.writable_paragraph_from_items(items, formatting)?;
        let table = self.table_path_mut(path)?;
        let cell = table
            .rows
            .get_mut(row)
            .and_then(|row| row.cells.get_mut(col))
            .ok_or_else(|| WriteError::InvalidData("Nested table cell not found".to_string()))?;
        cell.paragraphs.push(paragraph);
        Ok(())
    }

    pub fn set_table_path_row_formatting(
        &mut self,
        path: &TablePath,
        row: usize,
        formatting: crate::writer::tap::TableRow,
    ) -> Result<(), WriteError> {
        crate::writer::tap::generate_row_sprms(&formatting)
            .map_err(|error| WriteError::InvalidData(error.to_string()))?;
        self.table_path_mut(path)?
            .rows
            .get_mut(row)
            .ok_or_else(|| WriteError::InvalidData("Nested table row not found".to_string()))?
            .formatting = formatting;
        Ok(())
    }

    fn table_path_mut(&mut self, path: &TablePath) -> Result<&mut WritableTable, WriteError> {
        let table = self
            .tables
            .get_mut(path.root)
            .ok_or_else(|| WriteError::InvalidData("Table path root not found".to_string()))?;
        table_path_mut(table, &path.locations)
    }

    pub fn add_table(&mut self, rows: usize, cols: usize) -> Result<usize, WriteError> {
        if rows == 0 || cols == 0 {
            return Err(WriteError::InvalidData(
                "Table must have at least 1 row and 1 column".to_string(),
            ));
        }
        if cols > 63 {
            return Err(WriteError::InvalidData(
                "DOC table rows cannot exceed 63 cells".to_string(),
            ));
        }

        let mut table = WritableTable {
            rows: Vec::new(),
            after_paragraphs: None,
        };

        for _ in 0..rows {
            let mut row = TableRow {
                cells: Vec::new(),
                formatting: crate::writer::tap::TableRow {
                    cells: Vec::with_capacity(cols),
                    ..crate::writer::tap::TableRow::default()
                },
            };
            for _ in 0..cols {
                row.cells.push(TableCell {
                    paragraphs: vec![WritableParagraph {
                        references: Vec::new(),
                        runs: vec![TextRun {
                            text: String::new(),
                            formatting: CharacterFormatting::default(),
                            picture_index: None,
                            shape_index: None,
                        }],
                        formatting: ParagraphFormatting::default(),
                    }],
                    nested_tables: Vec::new(),
                });
            }
            for index in 0..cols {
                const DEFAULT_TABLE_WIDTH: u32 = 8640;
                let left = DEFAULT_TABLE_WIDTH * index as u32 / cols as u32;
                let right = DEFAULT_TABLE_WIDTH * (index + 1) as u32 / cols as u32;
                row.formatting.cells.push(crate::writer::tap::TableCell {
                    width: (right - left) as u16,
                    merged: false,
                    ..crate::writer::tap::TableCell::default()
                });
            }
            table.rows.push(row);
        }

        let index = self.tables.len();
        self.tables.push(table);
        Ok(index)
    }

    /// Mark the document section's properties as a tracked formatting change.
    ///
    /// The legacy writer currently emits one section spanning the document, so
    /// this revision applies to that complete section.
    /// Adds a table with `rows` rows and `cols` columns at the current end
    /// of the paragraph flow: after every paragraph added so far and before
    /// every paragraph added later. Each such table is followed by an empty
    /// paragraph that ends it.
    ///
    /// Returns the table index for the `set_table_*` methods.
    ///
    /// # Errors
    ///
    /// The errors of [`Self::add_table`].
    pub fn add_table_in_flow(&mut self, rows: usize, cols: usize) -> Result<usize, WriteError> {
        let index = self.add_table(rows, cols)?;
        self.flow_tables.push((self.paragraphs.len(), index));
        Ok(index)
    }

    pub fn set_section_formatting_revision(&mut self, revision: FormattingRevision) {
        self.section_formatting_revision = Some(revision);
    }

    /// Set validated column geometry for the writer's single section.
    pub fn set_section_columns(
        &mut self,
        columns: crate::section::columns::Layout,
    ) -> Result<(), WriteError> {
        columns
            .validate()
            .map_err(|error| WriteError::InvalidData(error.to_string()))?;
        self.section_columns = Some(columns);
        Ok(())
    }

    /// Return explicit section column geometry, or `None` for the file-format default.
    #[must_use]
    pub fn section_columns(&self) -> Option<&crate::section::columns::Layout> {
        self.section_columns.as_ref()
    }

    /// Remove the explicit column override and restore the single-column default.
    pub fn clear_section_columns(&mut self) {
        self.section_columns = None;
    }

    /// Set validated column geometry for one section in the initial SEPX.
    pub fn set_section_columns_for_section(
        &mut self,
        section: usize,
        columns: crate::section::columns::Layout,
    ) -> Result<(), WriteError> {
        columns
            .validate()
            .map_err(|error| WriteError::InvalidData(error.to_string()))?;
        if self.section_column_layouts.len() <= section {
            self.section_column_layouts.resize(section + 1, None);
        }
        self.section_column_layouts[section] = Some(columns);
        Ok(())
    }

    /// Select left-to-right or right-to-left section column population order.
    pub fn set_section_right_to_left(&mut self, value: bool) {
        self.section_right_to_left = value;
    }

    #[must_use]
    pub fn section_right_to_left(&self) -> bool {
        self.section_right_to_left
    }

    /// Set the section-wide text-flow mode.
    pub fn set_section_text_flow(&mut self, value: crate::TextFlow) {
        self.section_text_flow = value;
    }

    #[must_use]
    pub fn section_text_flow(&self) -> crate::TextFlow {
        self.section_text_flow
    }

    /// Set validated page borders for the writer's single section.
    pub fn set_section_page_borders(
        &mut self,
        borders: crate::section::borders::Borders,
    ) -> Result<(), WriteError> {
        borders
            .validate()
            .map_err(|error| WriteError::InvalidData(error.to_string()))?;
        self.section_page_borders = Some(borders);
        Ok(())
    }

    /// Return explicit page borders, or `None` for the file-format default.
    #[must_use]
    pub fn section_page_borders(&self) -> Option<&crate::section::borders::Borders> {
        self.section_page_borders.as_ref()
    }

    /// Remove all explicit page-border edges and placement controls.
    pub fn clear_section_page_borders(&mut self) {
        self.section_page_borders = None;
    }

    /// Start a new section at the main-story character position `cp`.
    ///
    /// The position must be after the first character and greater than every
    /// earlier section boundary. The section initially inherits the writer's
    /// default page setup and can be changed through the package edit API
    /// after the package is built.
    pub fn add_section_break_at_cp(&mut self, cp: u32) -> Result<(), WriteError> {
        if cp == 0 || self.section_breaks.last().is_some_and(|last| *last >= cp) {
            return Err(WriteError::InvalidData(
                "DOC section boundaries must be increasing and non-zero".to_owned(),
            ));
        }
        self.section_breaks.push(cp);
        Ok(())
    }

    /// Set text in a table cell
    ///
    /// # Arguments
    ///
    /// * `table_idx` - Table index
    /// * `row` - Row index (0-based)
    /// * `col` - Column index (0-based)
    /// * `text` - Cell text
    pub fn set_table_cell_text(
        &mut self,
        table_idx: usize,
        row: usize,
        col: usize,
        text: &str,
    ) -> Result<(), WriteError> {
        self.set_table_cell_paragraph_runs(
            table_idx,
            row,
            col,
            vec![(text.to_string(), CharacterFormatting::default())],
            ParagraphFormatting::default(),
        )
    }

    /// Replace a table cell with one paragraph composed of formatted runs.
    pub fn set_table_cell_paragraph_runs(
        &mut self,
        table_idx: usize,
        row: usize,
        col: usize,
        runs: Vec<(String, CharacterFormatting)>,
        formatting: ParagraphFormatting,
    ) -> Result<(), WriteError> {
        let paragraph = writable_paragraph_from_runs(runs, formatting);
        self.table_cell_mut(table_idx, row, col)?.paragraphs = vec![paragraph];
        Ok(())
    }

    /// Replace a table cell with one paragraph composed of typed text and
    /// picture items.
    pub fn set_table_cell_paragraph_items(
        &mut self,
        table_idx: usize,
        row: usize,
        col: usize,
        items: Vec<super::ParagraphItem>,
        formatting: ParagraphFormatting,
    ) -> Result<(), WriteError> {
        let paragraph = self.writable_paragraph_from_items(items, formatting)?;
        self.table_cell_mut(table_idx, row, col)?.paragraphs = vec![paragraph];
        Ok(())
    }

    /// Append a paragraph composed of formatted runs to a table cell.
    pub fn append_table_cell_paragraph_runs(
        &mut self,
        table_idx: usize,
        row: usize,
        col: usize,
        runs: Vec<(String, CharacterFormatting)>,
        formatting: ParagraphFormatting,
    ) -> Result<(), WriteError> {
        let paragraph = writable_paragraph_from_runs(runs, formatting);
        self.table_cell_mut(table_idx, row, col)?
            .paragraphs
            .push(paragraph);
        Ok(())
    }

    /// Append a paragraph composed of typed text and picture items to a table
    /// cell.
    pub fn append_table_cell_paragraph_items(
        &mut self,
        table_idx: usize,
        row: usize,
        col: usize,
        items: Vec<super::ParagraphItem>,
        formatting: ParagraphFormatting,
    ) -> Result<(), WriteError> {
        let paragraph = self.writable_paragraph_from_items(items, formatting)?;
        self.table_cell_mut(table_idx, row, col)?
            .paragraphs
            .push(paragraph);
        Ok(())
    }

    fn table_cell_mut(
        &mut self,
        table_idx: usize,
        row: usize,
        col: usize,
    ) -> Result<&mut TableCell, WriteError> {
        let table = self
            .tables
            .get_mut(table_idx)
            .ok_or_else(|| WriteError::InvalidData(format!("Table {table_idx} not found")))?;

        let row_data = table
            .rows
            .get_mut(row)
            .ok_or_else(|| WriteError::InvalidData(format!("Row {row} not found")))?;

        let cell = row_data
            .cells
            .get_mut(col)
            .ok_or_else(|| WriteError::InvalidData(format!("Column {col} not found")))?;
        Ok(cell)
    }

    /// Set the widths, horizontal merges, height, and header state for a table row.
    pub fn set_table_row_formatting(
        &mut self,
        table_idx: usize,
        row: usize,
        formatting: crate::writer::tap::TableRow,
    ) -> Result<(), WriteError> {
        let table = self
            .tables
            .get_mut(table_idx)
            .ok_or_else(|| WriteError::InvalidData(format!("Table {table_idx} not found")))?;
        let row_data = table
            .rows
            .get_mut(row)
            .ok_or_else(|| WriteError::InvalidData(format!("Row {row} not found")))?;
        if formatting.cells.len() != row_data.cells.len() {
            return Err(WriteError::InvalidData(format!(
                "Row {row} formatting has {} cells but the row contains {}",
                formatting.cells.len(),
                row_data.cells.len()
            )));
        }
        crate::writer::tap::generate_row_sprms(&formatting)
            .map_err(|error| WriteError::InvalidData(error.to_string()))?;
        row_data.formatting = formatting;
        Ok(())
    }

    /// Replaces the document's metadata with `metadata`.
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
    /// given.
    ///
    /// ```
    /// let mut builder = litchi_doc::Builder::new();
    /// builder.add_paragraph("Body")?;
    /// builder.set_metadata(litchi_core::Metadata {
    ///     title: Some("Quarterly report".to_owned()),
    ///     author: Some("Ada".to_owned()),
    ///     ..litchi_core::Metadata::default()
    /// })?;
    /// let package = builder.build()?;
    /// assert_eq!(package.metadata()?.title.as_deref(), Some("Quarterly report"));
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

    /// The document properties the builder writes, including typed counts and
    /// custom properties that [`litchi_core::Metadata`] does not carry.
    #[must_use]
    pub const fn summary_properties(&self) -> &litchi_ole_common::property_set::SummaryProperties {
        &self.properties
    }

    /// Mutable access to the document properties, for custom properties and
    /// typed section edits.
    pub fn summary_properties_mut(
        &mut self,
    ) -> &mut litchi_ole_common::property_set::SummaryProperties {
        &mut self.properties
    }
}

#[derive(Debug, Clone, PartialEq, Eq)]
struct NestedLocation {
    row: usize,
    col: usize,
    nested_index: usize,
}

/// A stable typed path to a nested DOC table.
#[derive(Debug, Clone, PartialEq, Eq)]
pub struct TablePath {
    root: usize,
    locations: Vec<NestedLocation>,
}

fn table_path_mut<'a>(
    table: &'a mut WritableTable,
    locations: &[NestedLocation],
) -> Result<&'a mut WritableTable, WriteError> {
    let Some(location) = locations.first() else {
        return Ok(table);
    };
    let nested = table
        .rows
        .get_mut(location.row)
        .and_then(|row| row.cells.get_mut(location.col))
        .and_then(|cell| cell.nested_tables.get_mut(location.nested_index))
        .ok_or_else(|| WriteError::InvalidData("Nested table path not found".to_string()))?;
    table_path_mut(nested, &locations[1..])
}

/// A handle used to populate a table nested in one document-table cell.
pub struct NestedTable<'a> {
    builder: &'a mut Builder,
    table_idx: usize,
    row: usize,
    col: usize,
    nested_index: usize,
}

impl NestedTable<'_> {
    /// Replace one nested cell with one formatted paragraph.
    pub fn set_cell_paragraph_runs(
        &mut self,
        row: usize,
        col: usize,
        runs: Vec<(String, CharacterFormatting)>,
        formatting: ParagraphFormatting,
    ) -> Result<(), WriteError> {
        let table =
            self.builder
                .nested_table_mut(self.table_idx, self.row, self.col, self.nested_index)?;
        let cell = table
            .rows
            .get_mut(row)
            .and_then(|row| row.cells.get_mut(col))
            .ok_or_else(|| WriteError::InvalidData("Nested table cell not found".to_string()))?;
        cell.paragraphs = vec![writable_paragraph_from_runs(runs, formatting)];
        Ok(())
    }

    /// Append a paragraph to one nested cell.
    pub fn append_cell_paragraph_runs(
        &mut self,
        row: usize,
        col: usize,
        runs: Vec<(String, CharacterFormatting)>,
        formatting: ParagraphFormatting,
    ) -> Result<(), WriteError> {
        let table =
            self.builder
                .nested_table_mut(self.table_idx, self.row, self.col, self.nested_index)?;
        let cell = table
            .rows
            .get_mut(row)
            .and_then(|row| row.cells.get_mut(col))
            .ok_or_else(|| WriteError::InvalidData("Nested table cell not found".to_string()))?;
        cell.paragraphs
            .push(writable_paragraph_from_runs(runs, formatting));
        Ok(())
    }

    /// Set typed formatting for one nested row.
    pub fn set_row_formatting(
        &mut self,
        row: usize,
        formatting: crate::writer::tap::TableRow,
    ) -> Result<(), WriteError> {
        let table =
            self.builder
                .nested_table_mut(self.table_idx, self.row, self.col, self.nested_index)?;
        let row_data = table
            .rows
            .get_mut(row)
            .ok_or_else(|| WriteError::InvalidData("Nested table row not found".to_string()))?;
        if formatting.cells.len() != row_data.cells.len() {
            return Err(WriteError::InvalidData(
                "Nested table row formatting has the wrong cell count".to_string(),
            ));
        }
        crate::writer::tap::generate_row_sprms(&formatting)
            .map_err(|error| WriteError::InvalidData(error.to_string()))?;
        row_data.formatting = formatting;
        Ok(())
    }
}

impl Default for Builder {
    fn default() -> Self {
        Self::new()
    }
}

// Implementation deferred - DOC binary format functions:
// These would be needed for full DOC file generation:
// - FIB (File Information Block) generation
// - Piece table builder for text storage
// - SPRM generation for CHP (Character Properties)
// - SPRM generation for PAP (Paragraph Properties)
// - FKP (Formatted Disk Page) builder
// - TAP (Table Properties) builder
//
// Recommendation: Use the DOCX writer (fully implemented) for production use.
