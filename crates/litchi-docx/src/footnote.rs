#![expect(
    clippy::shadow_reuse,
    reason = "parser bindings are intentionally refined after validation"
)]
#![expect(
    clippy::struct_field_names,
    reason = "the public model retains established field names"
)]
use crate::error::{Error, Result};
/// Footnote and endnote support for reading from Word documents.
///
/// This module provides types and methods for accessing footnotes and endnotes
/// in Word documents. Footnotes appear at the bottom of pages, while endnotes
/// appear at the end of the document or section.
use crate::namespace::{NamespaceBindings, scan_word_element_ranges_with_context};
use crate::paragraph::{Paragraph, extract_word_text};
use litchi_core::XmlSlice;
use litchi_ooxml_common::xml::attributes::BytesStartExt as _;
use litchi_opc::part::Part;
use quick_xml::events::Event;
use std::ops::ControlFlow;
use std::sync::{Arc, LazyLock};

#[derive(Debug, Clone)]
enum NoteXmlData {
    Owned(Box<[u8]>),
    Shared {
        slice: XmlSlice,
        namespaces: NamespaceBindings,
    },
}

impl NoteXmlData {
    fn as_bytes(&self) -> &[u8] {
        match self {
            Self::Owned(bytes) => bytes,
            Self::Shared { slice, .. } => slice.as_bytes(),
        }
    }

    fn get_or_create_arc(&self) -> (Arc<Vec<u8>>, u32) {
        match self {
            Self::Owned(bytes) => (Arc::new(bytes.to_vec()), 0),
            Self::Shared { slice, .. } => (slice.arc(), slice.start()),
        }
    }

    fn namespace_bindings(&self) -> &NamespaceBindings {
        match self {
            Self::Owned(_) => &EMPTY_NAMESPACE_BINDINGS,
            Self::Shared { namespaces, .. } => namespaces,
        }
    }

    fn self_contained_xml(&self) -> Result<Vec<u8>> {
        match self {
            Self::Owned(bytes) => Ok(bytes.to_vec()),
            Self::Shared { slice, .. } => crate::namespace::self_contained_element_xml(
                slice.arc().as_slice(),
                slice.start(),
                u32::try_from(slice.len()).map_err(|_source_error| {
                    Error::InvalidFormat("Word note range exceeds u32".to_string())
                })?,
            ),
        }
    }
}

static EMPTY_NAMESPACE_BINDINGS: LazyLock<NamespaceBindings> = LazyLock::new(|| Arc::from([]));

/// A footnote or endnote in a Word document.
///
/// Represents a `<w:footnote>` or `<w:endnote>` element. Notes can contain
/// paragraphs and tables, just like the main document body.
///
/// # Examples
///
/// ```rust,no_run
/// use litchi_docx::Package;
///
/// let pkg = Package::open("document.docx")?;
/// let doc = pkg.document()?;
///
/// // Get all footnotes
/// let footnotes = doc.footnotes()?;
/// for note in footnotes {
///     println!("Footnote {}: {}", note.id(), note.text()?);
/// }
///
/// // Get all endnotes
/// let endnotes = doc.endnotes()?;
/// for note in endnotes {
///     println!("Endnote {}: {}", note.id(), note.text()?);
/// }
/// # Ok::<(), Box<dyn std::error::Error>>(())
/// ```
#[derive(Debug, Clone)]
pub struct Note {
    /// The note ID
    id: u32,
    /// The raw XML bytes for this note
    xml_data: NoteXmlData,
    /// The type of note (normal, separator, continuation separator, etc.)
    note_type: NoteType,
}

/// The type of a note.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub enum NoteType {
    /// Normal note with content
    Normal,
    /// Separator note (visual separator)
    Separator,
    /// Continuation separator
    ContinuationSeparator,
    /// Continuation notice
    ContinuationNotice,
}

impl NoteType {
    /// Parse note type from XML attribute value.
    fn from_xml(s: &str) -> Self {
        match s {
            "separator" => Self::Separator,
            "continuationSeparator" => Self::ContinuationSeparator,
            "continuationNotice" => Self::ContinuationNotice,
            _ => Self::Normal,
        }
    }

    /// Check if this is a normal content note (not a separator).
    #[inline]
    #[must_use]
    pub fn is_normal(&self) -> bool {
        matches!(self, Self::Normal)
    }
}

impl Note {
    /// Create a new Note.
    ///
    /// # Arguments
    ///
    /// * `id` - The note ID
    /// * `xml_bytes` - The XML content of the note
    /// * `note_type` - The type of note
    #[must_use]
    pub fn new(id: u32, xml_bytes: Vec<u8>, note_type: NoteType) -> Self {
        Self {
            id,
            xml_data: NoteXmlData::Owned(xml_bytes.into_boxed_slice()),
            note_type,
        }
    }

    fn from_arc_range(
        id: u32,
        source: Arc<Vec<u8>>,
        start: u32,
        length: u32,
        note_type: NoteType,
        namespaces: NamespaceBindings,
    ) -> Self {
        Self {
            id,
            xml_data: NoteXmlData::Shared {
                slice: XmlSlice::new(source, start, length),
                namespaces,
            },
            note_type,
        }
    }

    /// Get the note ID.
    #[inline]
    #[must_use]
    pub fn id(&self) -> u32 {
        self.id
    }

    /// Get the note type.
    #[inline]
    #[must_use]
    pub fn note_type(&self) -> NoteType {
        self.note_type
    }

    /// The note's text, including tabs, line breaks and hyphens, without
    /// the run holding the automatic reference mark.
    ///
    /// # Errors
    ///
    /// Returns an error for XML that is not well-formed.
    pub fn run_text(&self) -> Result<String> {
        crate::part_scan::note_text(self.xml_bytes())
    }

    /// Direct formatting of the first run that contributes note text.
    ///
    /// # Errors
    /// Returns an error for malformed paragraph or run content.
    pub fn first_text_properties(&self) -> Result<Option<crate::properties::Run>> {
        self.text_with_properties().map(|(_, run)| run)
    }

    /// The same characters as [`Self::run_text`] and the direct formatting of
    /// the first contributing addressable run, collected in one traversal.
    ///
    /// # Errors
    /// Returns an error for malformed XML or invalid namespace bindings.
    pub fn text_with_properties(&self) -> Result<(String, Option<crate::properties::Run>)> {
        use crate::namespace::{NamespaceCapture, is_wordprocessing_namespace};
        use litchi_core::xml::ReaderOrigin;
        use quick_xml::name::{Namespace, PrefixDeclaration};
        use quick_xml::reader::NsReader;

        let xml = self.xml_bytes();
        let mut reader = NsReader::from_reader(xml);
        let inherited = self.xml_data.namespace_bindings();
        for (prefix, uri) in inherited.iter() {
            let prefix = prefix
                .as_deref()
                .map_or(PrefixDeclaration::Default, PrefixDeclaration::Named);
            reader
                .resolver_mut()
                .add(prefix, Namespace(uri))
                .map_err(|e| Error::Xml(e.to_string()))?;
        }
        let origin = ReaderOrigin::of(xml);
        let mut text = String::new();
        let mut properties = None;
        let mut runs = crate::part_scan::RunText::default();
        let mut paragraph = None;
        let mut excluded = None;
        let mut candidate = None;
        let mut depth = 0usize;
        let mut count = 0usize;
        loop {
            let start = reader.buffer_position();
            let event = reader.read_event().map_err(|e| Error::Xml(e.to_string()))?;
            let content = runs.push::<true>(&event, crate::part_scan::NOTE_MARKS)?;
            let contributes = content.is_some_and(|s| !s.is_empty());
            if contributes {
                runs.append_to(&mut text);
            }
            match event {
                Event::Start(tag) => {
                    count += 1;
                    depth += 1;
                    if depth > 128 || count > 1_000_000 {
                        return Err(Error::InvalidFormat(
                            "note exceeds the XML scan limit".into(),
                        ));
                    }
                    if let Some((at, _, has_properties)) = &mut candidate {
                        if depth == *at + 1 && tag.local_name().as_ref() == b"rPr" {
                            *has_properties = true;
                        }
                        continue;
                    }
                    if properties.is_some() || excluded.is_some() {
                        continue;
                    }
                    let word = || {
                        is_wordprocessing_namespace(
                            &reader.resolver().resolve_element(tag.name()).0,
                        )
                    };
                    match tag.local_name().as_ref() {
                        b"p" if paragraph.is_none() && word() => paragraph = Some(depth),
                        _ if paragraph.is_none() => {},
                        b"AlternateContent" | b"Choice" | b"Fallback" => excluded = Some(depth),
                        b"sdt" | b"fldSimple" | b"txbxContent" if word() => excluded = Some(depth),
                        b"r" if word() => candidate = Some((depth, start, false)),
                        _ => {},
                    }
                },
                Event::End(_) => {
                    if let Some((at, offset, has_properties)) = candidate
                        && at == depth
                    {
                        candidate = None;
                        if contributes && !has_properties {
                            properties = Some(crate::properties::Run::default());
                        } else if contributes {
                            // The run's bindings are still in scope at its closing tag.
                            let scope = NamespaceCapture::with_inherited(inherited)
                                .capture(reader.resolver())?;
                            let pos = |n| {
                                origin.offset(n).ok_or_else(|| {
                                    Error::InvalidFormat("note offset overflow".into())
                                })
                            };
                            properties = Some(crate::properties::parse_run(
                                &xml[pos(offset)?..pos(reader.buffer_position())?],
                                &scope,
                            )?);
                        }
                    }
                    if excluded == Some(depth) {
                        excluded = None;
                    }
                    if paragraph == Some(depth) {
                        paragraph = None;
                    }
                    depth = depth
                        .checked_sub(1)
                        .ok_or_else(|| Error::InvalidFormat("unmatched note tag".into()))?;
                },
                Event::Empty(tag) => {
                    if let Some((at, _, has_properties)) = &mut candidate
                        && depth == *at
                        && tag.local_name().as_ref() == b"rPr"
                    {
                        *has_properties = true;
                    }
                    count += 1;
                    if count > 1_000_000 {
                        return Err(Error::InvalidFormat(
                            "note exceeds the XML scan limit".into(),
                        ));
                    }
                },
                Event::Eof if depth == 0 => return Ok((text, properties)),
                Event::Eof | Event::DocType(_) => {
                    return Err(Error::InvalidFormat("invalid note XML".into()));
                },
                _ => {},
            }
        }
    }

    /// Get the XML bytes of this note.
    ///
    /// The bytes are an XML fragment whose namespace declarations are those in
    /// scope in `word/footnotes.xml` or `word/endnotes.xml`, which are not
    /// repeated on the fragment's own root element. Use
    /// [`self_contained_xml`](Self::self_contained_xml) to parse it on its own.
    #[inline]
    #[must_use]
    pub fn xml_bytes(&self) -> &[u8] {
        self.xml_data.as_bytes()
    }

    /// This note's XML with every namespace declaration it inherits from its
    /// part re-declared on its own root element, so that it parses standalone.
    ///
    /// # Errors
    ///
    /// Returns an error when the retained range or the part around it cannot be
    /// read, or when a bound on the namespace scan is reached.
    pub fn self_contained_xml(&self) -> Result<Vec<u8>> {
        self.xml_data.self_contained_xml()
    }

    /// The note's direct block children, indexed with the scanner the
    /// document body uses (see [`crate::Blocks`]).
    ///
    /// # Errors
    ///
    /// Returns an error when the note's XML is malformed or a bound on the
    /// index is reached.
    pub fn blocks(&self) -> Result<crate::Blocks> {
        let (source, start) = self.xml_data.get_or_create_arc();
        let length = u32::try_from(self.xml_bytes().len())
            .map_err(|_source_error| Error::InvalidFormat("Word note exceeds u32".to_string()))?;
        crate::Blocks::index(
            source,
            start,
            length,
            self.xml_data.namespace_bindings(),
            crate::document::ContainerRoot::NOTE,
            crate::parts::memo::RawPositions::Unproven,
        )
    }

    /// Extract all text content from this note.
    ///
    /// # Examples
    ///
    /// ```rust,no_run
    /// use litchi_docx::Package;
    ///
    /// let pkg = Package::open("document.docx")?;
    /// let doc = pkg.document()?;
    /// let footnotes = doc.footnotes()?;
    ///
    /// for note in footnotes {
    ///     if note.note_type().is_normal() {
    ///         println!("Note text: {}", note.text()?);
    ///     }
    /// }
    /// # Ok::<(), Box<dyn std::error::Error>>(())
    /// ```
    ///
    /// # Errors
    ///
    /// Returns an error if the operation cannot be completed.
    pub fn text(&self) -> Result<String> {
        extract_word_text(self.xml_bytes())
    }

    /// Get all paragraphs in this note.
    ///
    /// Returns a vector of `Paragraph` objects representing all `<w:p>`
    /// elements in the note.
    ///
    /// # Examples
    ///
    /// ```rust,no_run
    /// use litchi_docx::Package;
    ///
    /// let pkg = Package::open("document.docx")?;
    /// let doc = pkg.document()?;
    /// let footnotes = doc.footnotes()?;
    ///
    /// for note in footnotes {
    ///     for para in note.paragraphs()? {
    ///         println!("Paragraph: {}", para.text()?);
    ///     }
    /// }
    /// # Ok::<(), Box<dyn std::error::Error>>(())
    /// ```
    ///
    /// # Errors
    ///
    /// Returns an error if the operation cannot be completed.
    pub fn paragraphs(&self) -> Result<Vec<Paragraph>> {
        let (source, base_offset) = self.xml_data.get_or_create_arc();
        let mut paragraphs = Vec::new();
        scan_word_element_ranges_with_context(
            self.xml_bytes(),
            self.xml_data.namespace_bindings(),
            &[b"p".as_slice()],
            |_, start, length, namespaces| {
                paragraphs.push(Paragraph::from_arc_range_with_context(
                    Arc::clone(&source),
                    base_offset.checked_add(start).ok_or_else(|| {
                        Error::InvalidFormat("Word note offset exceeds u32".to_string())
                    })?,
                    length,
                    namespaces,
                ));
                Ok(())
            },
        )?;
        Ok(paragraphs)
    }

    /// Extract all footnotes from a footnotes.xml part.
    ///
    /// # Arguments
    ///
    /// * `part` - The footnotes part
    ///
    /// # Returns
    ///
    /// A vector of footnotes (excluding separators)
    pub(crate) fn extract_footnotes_from_part(part: &dyn Part) -> Result<Vec<Note>> {
        Self::extract_notes_from_part(part, b"footnote")
    }

    /// Extract all endnotes from an endnotes.xml part.
    ///
    /// # Arguments
    ///
    /// * `part` - The endnotes part
    ///
    /// # Returns
    ///
    /// A vector of endnotes (excluding separators)
    pub(crate) fn extract_endnotes_from_part(part: &dyn Part) -> Result<Vec<Note>> {
        Self::extract_notes_from_part(part, b"endnote")
    }

    /// The footnotes of a footnotes part payload, in part order, without
    /// separators and continuation notes.
    ///
    /// # Errors
    ///
    /// Returns an error for a malformed payload.
    pub fn footnotes_from_xml(xml: Arc<Vec<u8>>) -> Result<Vec<Note>> {
        Self::extract_notes(xml, b"footnote")
    }

    /// The endnotes of an endnotes part payload, in part order, without
    /// separators and continuation notes.
    ///
    /// # Errors
    ///
    /// Returns an error for a malformed payload.
    pub fn endnotes_from_xml(xml: Arc<Vec<u8>>) -> Result<Vec<Note>> {
        Self::extract_notes(xml, b"endnote")
    }

    /// Extract notes from a part (generic for footnotes and endnotes).
    fn extract_notes_from_part(part: &dyn Part, note_tag: &[u8]) -> Result<Vec<Note>> {
        Self::extract_notes(part.blob_arc(), note_tag)
    }

    fn project(xml: Arc<Vec<u8>>) -> Result<Arc<Vec<u8>>> {
        // `w16du:dateUtc` is a Word 2023 tracked-change attribute and is
        // commonly protected by `mc:Ignorable` in a notes part.  Use the
        // DOCX profile here rather than the format-generic baseline, which
        // would discard the attribute before note ranges are projected.
        let mut capabilities = litchi_ooxml_common::mce::Capabilities::default();
        capabilities.understand_namespace(crate::revision::WORD_2023_DATE_UTC_NAMESPACE);
        // Retained run views understand symEx even when producers mark it ignorable.
        capabilities.understand_namespace(crate::run_symbols::NAMESPACE);
        Ok(
            match litchi_ooxml_common::mce::process_markup_compatibility(
                &xml,
                &capabilities,
                &litchi_ooxml_common::mce::Limits::default(),
            )?
            .xml
            {
                std::borrow::Cow::Borrowed(_) => xml,
                std::borrow::Cow::Owned(value) => Arc::new(value),
            },
        )
    }

    // Positional writes need just the visible identifier. Use the same
    // projected ranges and identity rules without materializing the catalog.
    pub(crate) fn id_at(
        xml: Arc<Vec<u8>>,
        name: &[u8],
        mut position: usize,
    ) -> Result<Option<u32>> {
        let source = Self::project(xml)?;
        let mut found = None;
        crate::namespace::scan_word_elements_with_metadata(
            &source,
            name,
            |tag, _, resolver| note_metadata(tag, resolver),
            |_, _, (id, kind)| {
                if id.is_some() && kind.is_normal() {
                    if position == 0 {
                        found = id;
                        return Ok(ControlFlow::Break(()));
                    }
                    position -= 1;
                }
                Ok(ControlFlow::Continue(()))
            },
        )?;
        Ok(found)
    }

    fn extract_notes(xml: Arc<Vec<u8>>, note_tag: &[u8]) -> Result<Vec<Note>> {
        // Release a superseded source buffer before growing the range table.
        let source = Self::project(xml)?;
        let mut notes = Vec::new();
        crate::namespace::scan_word_elements_with_metadata(
            &source,
            note_tag,
            |tag, scopes, resolver| Ok((scopes.capture(resolver)?, note_metadata(tag, resolver)?)),
            |start, length, (namespaces, (id, note_type))| {
                if let Some(id) = id
                    && note_type.is_normal()
                {
                    notes.push(Note::from_arc_range(
                        id,
                        Arc::clone(&source),
                        start,
                        length,
                        note_type,
                        namespaces,
                    ));
                }
                Ok(ControlFlow::Continue(()))
            },
        )?;
        Ok(notes)
    }
}

/// Both the projected catalog and the physical guard resolve the Word
/// attributes in scope at this exact start tag.
pub(crate) fn note_metadata(
    element: &quick_xml::events::BytesStart<'_>,
    resolver: &quick_xml::name::NamespaceResolver,
) -> Result<(Option<u32>, NoteType)> {
    let mut id = None;
    let mut kind = None;
    for attr in element.checked_attributes() {
        let attr = attr.map_err(|e| Error::Xml(e.to_string()))?;
        let local = attr.key.local_name();
        if !matches!(local.as_ref(), b"id" | b"type")
            || attr.key.as_ref().starts_with(b"xmlns:")
            || !crate::namespace::is_wordprocessing_namespace(
                &resolver.resolve_attribute(attr.key).0,
            )
        {
            continue;
        }
        let duplicate = if local.as_ref() == b"id" {
            // A plain decimal ID needs neither XML decoding nor a String.
            // Keep the same normalization for whitespace, signs and references.
            let number = match atoi_simd::parse::<u32, false, false>(attr.value.as_ref()) {
                Ok(value) => Some(value),
                Err(_) => attr
                    .decoded_and_normalized_value(
                        quick_xml::XmlVersion::Explicit1_0,
                        element.decoder(),
                    )
                    .map_err(|e| Error::Xml(e.to_string()))?
                    .trim()
                    .parse::<u32>()
                    .ok(),
            };
            id.replace(number).is_some()
        } else {
            let value = attr
                .decoded_and_normalized_value(quick_xml::XmlVersion::Explicit1_0, element.decoder())
                .map_err(|e| Error::Xml(e.to_string()))?;
            kind.replace(NoteType::from_xml(value.trim())).is_some()
        };
        if duplicate {
            return Err(Error::InvalidFormat(
                "duplicate Word note identity attribute".into(),
            ));
        }
    }
    Ok((id.flatten(), kind.unwrap_or(NoteType::Normal)))
}

#[cfg(test)]
mod tests {
    use super::*;
    use litchi_opc::packuri::PackURI;
    use litchi_opc::rel::Relationships;
    use std::sync::Arc;

    /// Simple mock Part for testing
    #[derive(Clone)]
    struct MockPart {
        blob: Vec<u8>,
    }

    impl MockPart {
        fn new(blob: Vec<u8>) -> Self {
            Self { blob }
        }
    }

    impl Part for MockPart {
        fn partname(&self) -> &PackURI {
            unimplemented!("MockPart::partname not implemented")
        }

        fn content_type(&self) -> &str {
            "application/xml"
        }

        fn blob(&self) -> &[u8] {
            &self.blob
        }

        fn blob_arc(&self) -> Arc<Vec<u8>> {
            Arc::new(self.blob.clone())
        }

        fn set_blob(&mut self, blob: Vec<u8>) {
            self.blob = blob;
        }

        fn rels(&self) -> &Relationships {
            unimplemented!("MockPart::rels not implemented")
        }

        fn rels_mut(&mut self) -> &mut Relationships {
            unimplemented!("MockPart::rels_mut not implemented")
        }
    }

    #[test]
    fn test_note_type_from_xml() {
        assert_eq!(NoteType::from_xml("separator"), NoteType::Separator);
        assert_eq!(
            NoteType::from_xml("continuationSeparator"),
            NoteType::ContinuationSeparator
        );
        assert_eq!(
            NoteType::from_xml("continuationNotice"),
            NoteType::ContinuationNotice
        );
        assert_eq!(NoteType::from_xml("normal"), NoteType::Normal);
        assert_eq!(NoteType::from_xml(""), NoteType::Normal);
        assert_eq!(NoteType::from_xml("unknown"), NoteType::Normal);
    }

    #[test]
    fn test_note_type_is_normal() {
        assert!(NoteType::Normal.is_normal());
        assert!(!NoteType::Separator.is_normal());
        assert!(!NoteType::ContinuationSeparator.is_normal());
        assert!(!NoteType::ContinuationNotice.is_normal());
    }

    #[test]
    fn test_note_creation() {
        let xml = b"<w:footnote><w:p><w:r><w:t>Test</w:t></w:r></w:p></w:footnote>";
        let note = Note::new(1, xml.to_vec(), NoteType::Normal);

        assert_eq!(note.id(), 1);
        assert_eq!(note.note_type(), NoteType::Normal);
        assert_eq!(note.text().unwrap(), "Test");
    }

    #[test]
    fn test_note_with_endnote() {
        let xml = b"<w:endnote><w:p><w:r><w:t>Endnote Text</w:t></w:r></w:p></w:endnote>";
        let note = Note::new(5, xml.to_vec(), NoteType::Normal);

        assert_eq!(note.id(), 5);
        assert_eq!(note.text().unwrap(), "Endnote Text");
    }

    #[test]
    fn test_note_xml_bytes() {
        let xml = b"<w:footnote><w:p><w:r><w:t>Content</w:t></w:r></w:p></w:footnote>";
        let note = Note::new(2, xml.to_vec(), NoteType::Normal);

        assert_eq!(note.xml_bytes(), xml);
    }

    #[test]
    fn test_note_empty_content() {
        let xml = b"<w:footnote></w:footnote>";
        let note = Note::new(1, xml.to_vec(), NoteType::Normal);

        assert_eq!(note.text().unwrap(), "");
    }

    #[test]
    fn test_note_decodes_text_and_special_characters() {
        let xml =
            b"<w:footnote><w:p><w:r><w:t>A &lt; B</w:t><w:tab/><w:cr/></w:r></w:p></w:footnote>";
        let note = Note::new(1, xml.to_vec(), NoteType::Normal);
        assert_eq!(note.text().unwrap(), "A < B\t\n");
    }

    #[test]
    fn test_note_multiple_paragraphs() {
        let xml = b"<w:footnote>\
            <w:p><w:r><w:t>First paragraph</w:t></w:r></w:p>\
            <w:p><w:r><w:t>Second paragraph</w:t></w:r></w:p>\
        </w:footnote>";
        let note = Note::new(3, xml.to_vec(), NoteType::Normal);

        let text = note.text().unwrap();
        assert!(text.contains("First paragraph"));
        assert!(text.contains("Second paragraph"));
    }

    #[test]
    fn test_note_paragraphs_extraction() {
        let xml = b"<w:footnote>\
            <w:p><w:r><w:t>Para 1</w:t></w:r></w:p>\
            <w:p><w:r><w:t>Para 2</w:t></w:r></w:p>\
        </w:footnote>";
        let note = Note::new(1, xml.to_vec(), NoteType::Normal);

        let paragraphs = note.paragraphs().unwrap();
        assert_eq!(paragraphs.len(), 2);
    }

    #[test]
    fn test_note_with_unicode() {
        let xml = "<w:footnote><w:p><w:r><w:t>Unicode: 你好世界 🎉</w:t></w:r></w:p></w:footnote>"
            .as_bytes();
        let note = Note::new(1, xml.to_vec(), NoteType::Normal);

        let text = note.text().unwrap();
        assert!(text.contains("你好世界"));
        assert!(text.contains("🎉"));
    }

    #[test]
    fn test_note_clone() {
        let xml = b"<w:footnote><w:p><w:r><w:t>Clonable</w:t></w:r></w:p></w:footnote>";
        let note = Note::new(10, xml.to_vec(), NoteType::Normal);
        let cloned = note.clone();

        assert_eq!(cloned.id(), note.id());
        assert_eq!(cloned.note_type(), note.note_type());
        assert_eq!(cloned.text().unwrap(), note.text().unwrap());
    }

    #[test]
    fn test_note_separator_type() {
        let xml = b"<w:footnote><w:p><w:r><w:t>Separator</w:t></w:r></w:p></w:footnote>";
        let note = Note::new(-1i32 as u32, xml.to_vec(), NoteType::Separator);

        assert_eq!(note.note_type(), NoteType::Separator);
        assert!(!note.note_type().is_normal());
    }

    #[test]
    fn test_note_continuation_separator() {
        let xml = b"<w:footnote><w:p><w:r><w:t>Cont Sep</w:t></w:r></w:p></w:footnote>";
        let note = Note::new(999, xml.to_vec(), NoteType::ContinuationSeparator);

        assert_eq!(note.note_type(), NoteType::ContinuationSeparator);
    }

    #[test]
    fn test_note_with_nested_elements() {
        let xml = b"<w:footnote>\
            <w:p>\
                <w:pPr><w:jc w:val=\"left\"/></w:pPr>\
                <w:r>\
                    <w:rPr><w:b/></w:rPr>\
                    <w:t>Bold Text</w:t>\
                </w:r>\
            </w:p>\
        </w:footnote>";
        let note = Note::new(1, xml.to_vec(), NoteType::Normal);

        assert_eq!(note.text().unwrap(), "Bold Text");
    }

    #[test]
    fn test_note_type_debug() {
        let note_type = NoteType::Normal;
        let debug_str = format!("{:?}", note_type);
        assert!(debug_str.contains("Normal"));
    }

    #[test]
    fn test_note_debug() {
        let xml = b"<w:footnote><w:p><w:r><w:t>Debug</w:t></w:r></w:p></w:footnote>";
        let note = Note::new(42, xml.to_vec(), NoteType::Normal);

        let debug_str = format!("{:?}", note);
        assert!(debug_str.contains("Note"));
        assert!(debug_str.contains("42"));
    }

    #[test]
    fn test_note_equality() {
        assert_eq!(NoteType::Normal, NoteType::Normal);
        assert_ne!(NoteType::Normal, NoteType::Separator);
        assert_eq!(NoteType::Separator, NoteType::Separator);
    }

    #[test]
    fn test_note_copy() {
        let note_type = NoteType::Normal;
        let copied = note_type;
        // After copy, original should still be valid
        assert_eq!(note_type, NoteType::Normal);
        assert_eq!(copied, NoteType::Normal);
    }

    #[test]
    fn test_extract_footnotes_from_part_empty() {
        let xml = b"<?xml version=\"1.0\"?><w:footnotes xmlns:w=\"http://schemas.openxmlformats.org/wordprocessingml/2006/main\"></w:footnotes>";
        let part = MockPart::new(xml.to_vec());
        let notes = Note::extract_footnotes_from_part(&part).unwrap();

        assert!(notes.is_empty());
    }

    #[test]
    fn test_extract_footnotes_from_part_single() {
        let xml = b"<?xml version=\"1.0\"?>
        <w:footnotes xmlns:w=\"http://schemas.openxmlformats.org/wordprocessingml/2006/main\">
            <w:footnote w:id=\"1\"><w:p><w:r><w:t>Footnote 1</w:t></w:r></w:p></w:footnote>
        </w:footnotes>";
        let part = MockPart::new(xml.to_vec());
        let notes = Note::extract_footnotes_from_part(&part).unwrap();

        assert_eq!(notes.len(), 1);
        assert_eq!(notes[0].id(), 1);
        assert_eq!(notes[0].text().unwrap(), "Footnote 1");
    }

    #[test]
    fn test_extract_footnotes_from_part_multiple() {
        let xml = b"<?xml version=\"1.0\"?>
        <w:footnotes xmlns:w=\"http://schemas.openxmlformats.org/wordprocessingml/2006/main\">
            <w:footnote w:id=\"1\"><w:p><w:r><w:t>First</w:t></w:r></w:p></w:footnote>
            <w:footnote w:id=\"2\"><w:p><w:r><w:t>Second</w:t></w:r></w:p></w:footnote>
            <w:footnote w:id=\"3\"><w:p><w:r><w:t>Third</w:t></w:r></w:p></w:footnote>
        </w:footnotes>";
        let part = MockPart::new(xml.to_vec());
        let notes = Note::extract_footnotes_from_part(&part).unwrap();

        assert_eq!(notes.len(), 3);
    }

    #[test]
    fn test_extract_footnotes_skips_separator() {
        let xml = b"<?xml version=\"1.0\"?>
        <w:footnotes xmlns:w=\"http://schemas.openxmlformats.org/wordprocessingml/2006/main\">
            <w:footnote w:id=\"1\" w:type=\"separator\"><w:p><w:r><w:t>Separator</w:t></w:r></w:p></w:footnote>
            <w:footnote w:id=\"2\"><w:p><w:r><w:t>Normal Note</w:t></w:r></w:p></w:footnote>
        </w:footnotes>";
        let part = MockPart::new(xml.to_vec());
        let notes = Note::extract_footnotes_from_part(&part).unwrap();

        // Should only include the normal note, not the separator
        assert_eq!(notes.len(), 1);
        assert_eq!(notes[0].id(), 2);
    }

    #[test]
    fn test_extract_endnotes_from_part() {
        let xml = b"<?xml version=\"1.0\"?>
        <w:endnotes xmlns:w=\"http://schemas.openxmlformats.org/wordprocessingml/2006/main\">
            <w:endnote w:id=\"1\"><w:p><w:r><w:t>Endnote 1</w:t></w:r></w:p></w:endnote>
            <w:endnote w:id=\"2\"><w:p><w:r><w:t>Endnote 2</w:t></w:r></w:p></w:endnote>
        </w:endnotes>";
        let part = MockPart::new(xml.to_vec());
        let notes = Note::extract_endnotes_from_part(&part).unwrap();

        assert_eq!(notes.len(), 2);
        assert_eq!(notes[0].id(), 1);
        assert_eq!(notes[1].id(), 2);
    }

    #[test]
    fn extracts_aliased_note_slices_and_ignores_foreign_lookalikes() {
        let xml = br#"<fn:footnotes xmlns:fn="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:false="urn:not-wordprocessingml">
            <false:footnote false:id="9"><false:p><false:r><false:t>ignored</false:t></false:r></false:p></false:footnote>
            <fn:footnote fn:id="1"><fn:p><fn:r><fn:t><![CDATA[A < B]]></fn:t></fn:r></fn:p></fn:footnote>
            <fn:footnote fn:id="2" fn:type="separator"><fn:p><fn:r><fn:t>separator</fn:t></fn:r></fn:p></fn:footnote>
            <fn:footnote fn:id="3"/>
        </fn:footnotes>"#;
        let part = MockPart::new(xml.to_vec());

        let notes = Note::extract_footnotes_from_part(&part).unwrap();
        assert_eq!(notes.len(), 2);
        assert_eq!(notes[0].id(), 1);
        assert_eq!(notes[0].text().unwrap(), "A < B");
        let paragraphs = notes[0].paragraphs().unwrap();
        assert_eq!(paragraphs.len(), 1);
        assert_eq!(paragraphs[0].runs().unwrap()[0].text().unwrap(), "A < B");
        assert_eq!(notes[1].id(), 3);
        assert_eq!(notes[1].text().unwrap(), "");
    }

    #[test]
    fn word_2023_revision_utc_is_retained_in_footnote_mce_projection() {
        let word = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
        let mce = "http://schemas.openxmlformats.org/markup-compatibility/2006";
        let date_utc = crate::revision::WORD_2023_DATE_UTC_NAMESPACE;
        let xml = format!(
            r#"<w:footnotes xmlns:w="{word}" xmlns:mc="{mce}" xmlns:du="{date_utc}" mc:Ignorable="du"><w:footnote w:id="1"><w:p><w:ins w:id="7" w:author="Alice" du:dateUtc="2026-07-17T00:00:00Z"><w:r><w:t>added</w:t></w:r></w:ins></w:p></w:footnote></w:footnotes>"#
        );
        let notes = Note::extract_footnotes_from_part(&MockPart::new(xml.into_bytes())).unwrap();
        assert_eq!(notes.len(), 1);
        assert!(
            notes[0]
                .xml_bytes()
                .windows(b"du:dateUtc".len())
                .any(|window| window == b"du:dateUtc")
        );
        let revisions = notes[0].paragraphs().unwrap()[0].revisions().unwrap();
        assert_eq!(revisions.len(), 1);
        assert_eq!(revisions[0].date_utc(), Some("2026-07-17T00:00:00Z"));
    }

    #[test]
    fn rejects_unterminated_note_slices() {
        let xml = br#"<w:footnotes xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:footnote w:id="1"><w:p/>"#;
        let part = MockPart::new(xml.to_vec());
        assert!(Note::extract_footnotes_from_part(&part).is_err());
    }

    #[test]
    fn test_note_large_id() {
        let xml = b"<w:footnote><w:p><w:r><w:t>Large ID</w:t></w:r></w:p></w:footnote>";
        let note = Note::new(999999, xml.to_vec(), NoteType::Normal);

        assert_eq!(note.id(), 999999);
    }

    #[test]
    fn test_note_with_cdata() {
        // CDATA content is parsed as text by quick-xml, so it should be extracted
        let xml = b"<w:footnote><w:p><w:r><w:t>Regular Content</w:t></w:r></w:p></w:footnote>";
        let note = Note::new(1, xml.to_vec(), NoteType::Normal);

        let text = note.text().unwrap();
        assert!(text.contains("Regular Content"));
    }
}
