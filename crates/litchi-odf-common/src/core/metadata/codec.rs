//! Bounded ODF metadata XML parsing and retained-source patching.

use super::model::{
    AutoReloadMetadata, DocumentStatistics, HyperlinkBehaviourMetadata, Metadata, TemplateMetadata,
    UserDefinedMetadata, UserDefinedValueType,
};
use crate::core::{ResolvedReader, XmlStreamLimits};
use crate::map_resolved_reader_error;
use crate::value::{XLinkActuate, XLinkShow, parse_date_time};
use litchi_core::{Error, Metadata as CoreMetadata, Result, xml::escape_xml};
use quick_xml::XmlVersion;
use quick_xml::events::{BytesEnd, BytesStart, BytesText, Event};
use quick_xml::name::{Namespace, ResolveResult};
use quick_xml::writer::Writer;
use std::io::{self, Write};

const OFFICE_NAMESPACE: &[u8] = b"urn:oasis:names:tc:opendocument:xmlns:office:1.0";
const META_NAMESPACE_STR: &str = "urn:oasis:names:tc:opendocument:xmlns:meta:1.0";
const META_NAMESPACE: &[u8] = META_NAMESPACE_STR.as_bytes();
const DC_NAMESPACE_STR: &str = "http://purl.org/dc/elements/1.1/";
const DC_NAMESPACE: &[u8] = DC_NAMESPACE_STR.as_bytes();
const XLINK_NAMESPACE: &[u8] = b"http://www.w3.org/1999/xlink";
const PATCH_FIELD_COUNT: usize = 7;
/// Insertion order for elements a patch appends to `office:meta`, following
/// the ODF schema sequence for simple metadata.
const PATCH_INSERTION_ORDER: [PatchField; PATCH_FIELD_COUNT] = [
    PatchField::Generator,
    PatchField::Title,
    PatchField::Description,
    PatchField::Subject,
    PatchField::Keywords,
    PatchField::Creator,
    PatchField::ModificationDate,
];
const METADATA_OUTPUT_SCOPE: &str = "ODF metadata output";

#[derive(Debug)]
struct MetadataOutputLimit {
    observed: u64,
    maximum: u64,
}

impl std::fmt::Display for MetadataOutputLimit {
    fn fmt(&self, formatter: &mut std::fmt::Formatter<'_>) -> std::fmt::Result {
        write!(
            formatter,
            "metadata output exceeds {} bytes (observed {})",
            self.maximum, self.observed
        )
    }
}

impl std::error::Error for MetadataOutputLimit {}

/// A fallible, output-admitted buffer for the retained metadata writer.
///
/// The XML reader's input ceiling is also the maximum metadata replacement
/// output accepted by this low-level patcher. Keeping the bound on the writer
/// prevents a changed value from growing an unbounded `Vec` while the source
/// package is retained by its owner.
struct BoundedMetadataWriter {
    bytes: Vec<u8>,
    maximum: usize,
}

impl BoundedMetadataWriter {
    fn new(capacity: usize, maximum: usize) -> Result<Self> {
        let capacity = capacity.min(maximum);
        let mut bytes = Vec::new();
        bytes
            .try_reserve_exact(capacity)
            .map_err(|source| Error::Allocation {
                resource: METADATA_OUTPUT_SCOPE,
                source,
            })?;
        Ok(Self { bytes, maximum })
    }

    fn into_inner(self) -> Vec<u8> {
        self.bytes
    }
}

impl Write for BoundedMetadataWriter {
    fn write(&mut self, bytes: &[u8]) -> io::Result<usize> {
        let observed = self.bytes.len().saturating_add(bytes.len());
        if observed > self.maximum {
            return Err(io::Error::other(MetadataOutputLimit {
                observed: u64::try_from(observed).unwrap_or(u64::MAX),
                maximum: u64::try_from(self.maximum).unwrap_or(u64::MAX),
            }));
        }
        self.bytes.try_reserve(bytes.len()).map_err(|source| {
            io::Error::other(Error::Allocation {
                resource: METADATA_OUTPUT_SCOPE,
                source,
            })
        })?;
        self.bytes.extend_from_slice(bytes);
        Ok(bytes.len())
    }

    fn flush(&mut self) -> io::Result<()> {
        Ok(())
    }
}

fn try_copy_string(value: &str, resource: &'static str) -> Result<String> {
    let mut output = String::new();
    output
        .try_reserve(value.len())
        .map_err(|source| Error::Allocation { resource, source })?;
    output.push_str(value);
    Ok(output)
}

fn retain_user_defined(metadata: &mut Metadata, property: UserDefinedMetadata) -> Result<()> {
    metadata
        .custom_properties
        .try_reserve(1)
        .map_err(|source| Error::Allocation {
            resource: "ODF custom metadata map",
            source,
        })?;
    metadata
        .user_defined
        .try_reserve(1)
        .map_err(|source| Error::Allocation {
            resource: "ODF user-defined metadata projection",
            source,
        })?;
    let name = try_copy_string(&property.name, "ODF custom metadata name")?;
    let value = try_copy_string(&property.value, "ODF custom metadata value")?;
    metadata.custom_properties.insert(name, value);
    metadata.user_defined.push(property);
    Ok(())
}

impl Metadata {
    /// Parse metadata from `meta.xml` content.
    ///
    /// # Errors
    ///
    /// Returns an error when the XML is malformed or contains invalid ODF
    /// metadata values.
    pub fn from_xml(xml_content: &str, limits: XmlStreamLimits) -> Result<Self> {
        let mut reader = ResolvedReader::from_xml(xml_content, limits)
            .map_err(|error| map_resolved_reader_error(error, "XML parsing error in metadata"))?;
        let mut buf = Vec::new();
        let mut metadata = Metadata::default();
        let mut depth = 0usize;
        let mut meta_depth = None;

        loop {
            let (resolved_namespace, event) = reader
                .read_resolved_event_into(&mut buf)
                .map_err(metadata_reader_error)?;
            let namespace = known_namespace(&resolved_namespace);
            match event {
                Event::Start(ref element) => {
                    let local_name = element.local_name();
                    if meta_depth.is_none()
                        && namespace == KnownNamespace::Office
                        && local_name.as_ref() == b"meta"
                    {
                        depth = checked_depth_add(depth)?;
                        meta_depth = Some(depth);
                    } else if meta_depth == Some(depth) {
                        if let Some(field) = text_field(namespace, local_name.as_ref()) {
                            let value = extract_text_content(&mut reader)?;
                            assign_text_field(&mut metadata, field, value)?;
                        } else if namespace == KnownNamespace::Meta
                            && local_name.as_ref() == b"user-defined"
                        {
                            let mut property =
                                parse_user_defined_property(element, &reader, String::new())?;
                            property.value = extract_text_content(&mut reader)?;
                            retain_user_defined(&mut metadata, property)?;
                        } else {
                            parse_metadata_attributes(
                                &mut metadata,
                                namespace,
                                local_name.as_ref(),
                                element,
                                &reader,
                            )?;
                            depth = checked_depth_add(depth)?;
                        }
                    } else {
                        depth = checked_depth_add(depth)?;
                    }
                },
                Event::Empty(ref element) => {
                    let local_name = element.local_name();
                    if meta_depth == Some(depth) {
                        if let Some(field) = text_field(namespace, local_name.as_ref()) {
                            assign_text_field(&mut metadata, field, String::new())?;
                        } else if namespace == KnownNamespace::Meta
                            && local_name.as_ref() == b"user-defined"
                        {
                            let property =
                                parse_user_defined_property(element, &reader, String::new())?;
                            retain_user_defined(&mut metadata, property)?;
                        } else {
                            parse_metadata_attributes(
                                &mut metadata,
                                namespace,
                                local_name.as_ref(),
                                element,
                                &reader,
                            )?;
                        }
                    }
                },
                Event::End(ref element) => {
                    depth = depth.checked_sub(1).ok_or_else(|| {
                        Error::InvalidFormat(
                            "unexpected closing tag in OpenDocument metadata".to_string(),
                        )
                    })?;
                    if meta_depth == Some(depth + 1)
                        && namespace == KnownNamespace::Office
                        && element.local_name().as_ref() == b"meta"
                    {
                        meta_depth = None;
                    }
                },
                Event::Eof => break,
                Event::Text(_)
                | Event::CData(_)
                | Event::Comment(_)
                | Event::Decl(_)
                | Event::PI(_)
                | Event::DocType(_)
                | Event::GeneralRef(_) => {},
            }
            buf.clear();
        }

        Ok(metadata)
    }
}

#[derive(Clone, Copy)]
enum TextField {
    Title,
    Description,
    Subject,
    Keyword,
    Creator,
    Language,
    Contributor,
    Publisher,
    Rights,
    Coverage,
    Format,
    Identifier,
    Relation,
    Source,
    Type,
    Date,
    InitialCreator,
    PrintedBy,
    CreationDate,
    PrintDate,
    Generator,
    EditingCycles,
    EditingDuration,
}

#[derive(Clone, Copy, PartialEq, Eq)]
enum KnownNamespace {
    Office,
    Meta,
    Dc,
    Other,
}

/// Edit applied to a simple text metadata element when saving a mutable
/// document that retains its source meta.xml.
#[derive(Debug, Clone, PartialEq, Eq)]
enum MetaFieldEdit {
    /// Keep the source element, or its absence, untouched.
    Preserve,
    /// Set the element texts (one element per text; `meta:keyword` takes
    /// one per keyword), inserting the elements when they are absent.
    Set(Vec<String>),
    /// Remove the element from the source meta.xml.
    Remove,
}

/// Field-level edits applied to a retained source meta.xml during a mutable
/// save. Every element not named by an edit is preserved unchanged.
#[derive(Debug, Clone)]
pub struct MetaXmlPatch {
    generator: MetaFieldEdit,
    modification_date: MetaFieldEdit,
    title: MetaFieldEdit,
    creator: MetaFieldEdit,
    subject: MetaFieldEdit,
    description: MetaFieldEdit,
    keywords: MetaFieldEdit,
}

/// A simple text element of `office:meta` that a mutable save can patch.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
enum PatchField {
    Generator,
    ModificationDate,
    Title,
    Creator,
    Subject,
    Description,
    Keywords,
}

/// Prefixes the source meta.xml root binds to the Dublin Core and ODF meta
/// namespaces, reused when a patch inserts new elements.
#[derive(Debug, Default)]
struct MetaNamespacePrefixes {
    dc: Option<String>,
    meta: Option<String>,
}

impl MetaFieldEdit {
    /// Derive the edit between the value the source produced and the current
    /// mutable value. An unchanged value keeps the source element untouched.
    fn between(expected: Option<&str>, current: Option<&str>) -> Self {
        if expected == current {
            Self::Preserve
        } else if let Some(value) = current {
            Self::Set(vec![value.to_string()])
        } else {
            Self::Remove
        }
    }

    /// The edit between two keyword lists; an empty list removes every
    /// keyword.
    fn between_lists(expected: &[String], current: &[String]) -> Self {
        if expected == current {
            Self::Preserve
        } else if current.is_empty() {
            Self::Remove
        } else {
            Self::Set(current.to_vec())
        }
    }
}

impl MetaXmlPatch {
    /// Start from a patch that preserves every source element.
    #[must_use]
    pub fn preserve_all() -> Self {
        Self {
            generator: MetaFieldEdit::Preserve,
            modification_date: MetaFieldEdit::Preserve,
            title: MetaFieldEdit::Preserve,
            creator: MetaFieldEdit::Preserve,
            subject: MetaFieldEdit::Preserve,
            description: MetaFieldEdit::Preserve,
            keywords: MetaFieldEdit::Preserve,
        }
    }

    /// Overwrite `meta:generator` and `dc:date`, matching the values a
    /// from-scratch save would emit.
    #[must_use]
    pub fn with_generator_and_modification_date(
        mut self,
        generator: &str,
        modification_date: String,
    ) -> Self {
        self.generator = MetaFieldEdit::Set(vec![generator.to_string()]);
        self.modification_date = MetaFieldEdit::Set(vec![modification_date]);
        self
    }

    /// Derive edits for the simple mutable metadata fields by comparing the
    /// current mutable metadata against the metadata the source produced.
    /// Fields the user did not change keep their source element untouched.
    #[must_use]
    pub fn diff_simple_fields(mut self, source: &Metadata, current: &CoreMetadata) -> Self {
        let expected = CoreMetadata::from(source.clone());
        self.title = MetaFieldEdit::between(expected.title.as_deref(), current.title.as_deref());
        self.creator =
            MetaFieldEdit::between(expected.author.as_deref(), current.author.as_deref());
        self.subject =
            MetaFieldEdit::between(expected.subject.as_deref(), current.subject.as_deref());
        self.description = MetaFieldEdit::between(
            expected.description.as_deref(),
            current.description.as_deref(),
        );
        self.keywords = MetaFieldEdit::between_lists(&expected.keywords, &current.keywords);
        self
    }

    fn edit(&self, field: PatchField) -> &MetaFieldEdit {
        match field {
            PatchField::Generator => &self.generator,
            PatchField::ModificationDate => &self.modification_date,
            PatchField::Title => &self.title,
            PatchField::Creator => &self.creator,
            PatchField::Subject => &self.subject,
            PatchField::Description => &self.description,
            PatchField::Keywords => &self.keywords,
        }
    }

    /// Take the pending edit for a field, leaving [`MetaFieldEdit::Preserve`].
    fn take(&mut self, field: PatchField) -> MetaFieldEdit {
        let edit = match field {
            PatchField::Generator => &mut self.generator,
            PatchField::ModificationDate => &mut self.modification_date,
            PatchField::Title => &mut self.title,
            PatchField::Creator => &mut self.creator,
            PatchField::Subject => &mut self.subject,
            PatchField::Description => &mut self.description,
            PatchField::Keywords => &mut self.keywords,
        };
        std::mem::replace(edit, MetaFieldEdit::Preserve)
    }

    /// Whether any field still waits for its element to be inserted.
    fn has_pending_insertions(&self) -> bool {
        PATCH_INSERTION_ORDER
            .iter()
            .any(|field| matches!(self.edit(*field), MetaFieldEdit::Set(_)))
    }

    /// Drop every pending insertion after it has been written.
    fn clear_pending_insertions(&mut self) {
        for field in PATCH_INSERTION_ORDER {
            if matches!(self.edit(field), MetaFieldEdit::Set(_)) {
                self.take(field);
            }
        }
    }
}

impl PatchField {
    const fn index(self) -> usize {
        self as usize
    }

    /// Namespace and local name of the field's element.
    const fn element(self) -> (KnownNamespace, &'static str) {
        match self {
            Self::Generator => (KnownNamespace::Meta, "generator"),
            Self::ModificationDate => (KnownNamespace::Dc, "date"),
            Self::Title => (KnownNamespace::Dc, "title"),
            Self::Creator => (KnownNamespace::Dc, "creator"),
            Self::Subject => (KnownNamespace::Dc, "subject"),
            Self::Description => (KnownNamespace::Dc, "description"),
            Self::Keywords => (KnownNamespace::Meta, "keyword"),
        }
    }
}

impl MetaNamespacePrefixes {
    /// Record the relevant bindings declared on the root element.
    fn observe(&mut self, element: &BytesStart<'_>, reader: &ResolvedReader<'_>) -> Result<()> {
        for raw_attribute in element.attributes() {
            let attribute = raw_attribute.map_err(metadata_xml_error)?;
            let bound_prefix = if attribute.key.as_ref() == b"xmlns" {
                String::new()
            } else if attribute
                .key
                .prefix()
                .is_some_and(|prefix| prefix.as_ref() == b"xmlns")
            {
                let local_name = attribute.key.local_name();
                match String::from_utf8(local_name.as_ref().to_vec()) {
                    Ok(prefix) => prefix,
                    Err(_) => continue,
                }
            } else {
                continue;
            };
            let uri = attribute
                .decoded_and_normalized_value(XmlVersion::Implicit1_0, reader.decoder())
                .map_err(metadata_xml_error)?;
            if uri == DC_NAMESPACE_STR && self.dc.is_none() {
                self.dc = Some(bound_prefix);
            } else if uri == META_NAMESPACE_STR && self.meta.is_none() {
                self.meta = Some(bound_prefix);
            }
        }
        Ok(())
    }

    /// Qualified name for an inserted element, plus the namespace URI the
    /// element must declare locally when the root bound no prefix.
    fn qualified(
        &self,
        namespace: KnownNamespace,
        local_name: &str,
    ) -> (String, Option<&'static str>) {
        let (binding, fallback_prefix, namespace_uri) = match namespace {
            KnownNamespace::Dc => (&self.dc, "dc", DC_NAMESPACE_STR),
            KnownNamespace::Meta => (&self.meta, "meta", META_NAMESPACE_STR),
            KnownNamespace::Office | KnownNamespace::Other => {
                return (local_name.to_string(), None);
            },
        };
        match binding {
            Some(prefix) if prefix.is_empty() => (local_name.to_string(), None),
            Some(prefix) => (format!("{prefix}:{local_name}"), None),
            None => (
                format!("{fallback_prefix}:{local_name}"),
                Some(namespace_uri),
            ),
        }
    }
}

fn known_namespace(namespace: &ResolveResult<'_>) -> KnownNamespace {
    if namespace_is(namespace, OFFICE_NAMESPACE) {
        KnownNamespace::Office
    } else if namespace_is(namespace, META_NAMESPACE) {
        KnownNamespace::Meta
    } else if namespace_is(namespace, DC_NAMESPACE) {
        KnownNamespace::Dc
    } else {
        KnownNamespace::Other
    }
}

fn namespace_is(namespace: &ResolveResult<'_>, expected: &[u8]) -> bool {
    matches!(namespace, ResolveResult::Bound(Namespace(uri)) if *uri == expected)
}

fn text_field(namespace: KnownNamespace, local_name: &[u8]) -> Option<TextField> {
    if namespace == KnownNamespace::Dc {
        return match local_name {
            b"title" => Some(TextField::Title),
            b"description" => Some(TextField::Description),
            b"subject" => Some(TextField::Subject),
            b"creator" => Some(TextField::Creator),
            b"language" => Some(TextField::Language),
            b"contributor" => Some(TextField::Contributor),
            b"publisher" => Some(TextField::Publisher),
            b"rights" => Some(TextField::Rights),
            b"coverage" => Some(TextField::Coverage),
            b"format" => Some(TextField::Format),
            b"identifier" => Some(TextField::Identifier),
            b"relation" => Some(TextField::Relation),
            b"source" => Some(TextField::Source),
            b"type" => Some(TextField::Type),
            b"date" => Some(TextField::Date),
            _ => None,
        };
    }
    if namespace == KnownNamespace::Meta {
        return match local_name {
            b"keyword" => Some(TextField::Keyword),
            b"initial-creator" => Some(TextField::InitialCreator),
            b"printed-by" => Some(TextField::PrintedBy),
            b"creation-date" => Some(TextField::CreationDate),
            b"print-date" => Some(TextField::PrintDate),
            b"generator" => Some(TextField::Generator),
            b"editing-cycles" => Some(TextField::EditingCycles),
            b"editing-duration" => Some(TextField::EditingDuration),
            _ => None,
        };
    }
    None
}

fn assign_text_field(metadata: &mut Metadata, field: TextField, value: String) -> Result<()> {
    match field {
        TextField::Title => metadata.title = Some(value),
        TextField::Description => metadata.description = Some(value),
        TextField::Subject => metadata.subject = Some(value),
        TextField::Keyword => {
            metadata
                .keywords
                .try_reserve(1)
                .map_err(|source| Error::Allocation {
                    resource: "ODF metadata keyword projection",
                    source,
                })?;
            metadata.keywords.push(value);
        },
        TextField::Creator => metadata.creator = Some(value),
        TextField::Language => metadata.language = Some(value),
        TextField::Contributor => metadata.contributor = Some(value),
        TextField::Publisher => metadata.publisher = Some(value),
        TextField::Rights => metadata.rights = Some(value),
        TextField::Coverage => metadata.coverage = Some(value),
        TextField::Format => metadata.format = Some(value),
        TextField::Identifier => metadata.identifier = Some(value),
        TextField::Relation => metadata.relation = Some(value),
        TextField::Source => metadata.source = Some(value),
        TextField::Type => metadata.r#type = Some(value),
        TextField::Date => metadata.modification_date = parse_date_time(&value).ok(),
        TextField::InitialCreator => metadata.initial_creator = Some(value),
        TextField::PrintedBy => metadata.printed_by = Some(value),
        TextField::CreationDate => metadata.creation_date = parse_date_time(&value).ok(),
        TextField::PrintDate => metadata.print_date = parse_date_time(&value).ok(),
        TextField::Generator => metadata.generator = Some(value),
        TextField::EditingCycles => metadata.editing_cycles = parse_count(&value),
        TextField::EditingDuration => {
            metadata.editing_duration = crate::datatype::Duration::decode_exact(&value).ok();
        },
    }
    Ok(())
}

/// Map a direct `office:meta` child to the field a patch manages.
fn patch_field(namespace: KnownNamespace, local_name: &[u8]) -> Option<PatchField> {
    match namespace {
        KnownNamespace::Dc => match local_name {
            b"title" => Some(PatchField::Title),
            b"creator" => Some(PatchField::Creator),
            b"subject" => Some(PatchField::Subject),
            b"description" => Some(PatchField::Description),
            b"date" => Some(PatchField::ModificationDate),
            _ => None,
        },
        KnownNamespace::Meta => match local_name {
            b"generator" => Some(PatchField::Generator),
            b"keyword" => Some(PatchField::Keywords),
            _ => None,
        },
        KnownNamespace::Office | KnownNamespace::Other => None,
    }
}

fn escaped_metadata_value_len(value: &str) -> Result<usize> {
    value.as_bytes().iter().try_fold(0usize, |length, byte| {
        let replacement = match byte {
            b'&' => 5,
            b'<' | b'>' => 4,
            b'"' | b'\'' => 6,
            _ => 1,
        };
        length
            .checked_add(replacement)
            .ok_or_else(|| Error::InvalidFormat("metadata output length overflow".to_string()))
    })
}

fn metadata_output_limit(observed: usize, maximum: usize) -> Error {
    Error::ResourceLimit(litchi_core::ResourceLimit {
        resource: litchi_core::Resource::OutputBytes,
        observed: u64::try_from(observed).unwrap_or(u64::MAX),
        limit: u64::try_from(maximum).unwrap_or(u64::MAX),
        scope: METADATA_OUTPUT_SCOPE.into(),
    })
}

/// Admit all caller-owned replacement values before cloning the patch or
/// allocating escaped XML. The bounded writer remains the final exact check
/// because source elements can be replaced with a different number of values.
fn admit_patch_values(patch: &MetaXmlPatch, maximum: usize) -> Result<()> {
    let mut escaped = 0usize;
    for field in PATCH_INSERTION_ORDER {
        if let MetaFieldEdit::Set(values) = patch.edit(field) {
            for value in values {
                let length = escaped_metadata_value_len(value)?;
                if length > maximum {
                    return Err(metadata_output_limit(length, maximum));
                }
                escaped = escaped.checked_add(length).ok_or_else(|| {
                    Error::InvalidFormat("metadata output length overflow".to_string())
                })?;
                if escaped > maximum {
                    return Err(metadata_output_limit(escaped, maximum));
                }
            }
        }
    }
    Ok(())
}

/// Apply field-level edits to a retained source meta.xml.
///
/// Elements and attributes not named by an edit are copied through unchanged
/// and in their original order. A `Set` edit replaces the text of an existing
/// element in place, or appends the element to `office:meta` when the source
/// does not contain it. A `Remove` edit drops the element.
///
/// Returns `Ok(None)` when the source has no `office:meta` to patch, so the
/// caller can fall back to generating meta.xml from scratch.
///
/// # Errors
///
/// Returns an error when the source XML cannot be read or the rewritten XML
/// cannot be emitted as UTF-8.
pub fn patch_meta_xml(
    source: &str,
    patch: &MetaXmlPatch,
    limits: XmlStreamLimits,
) -> Result<Option<String>> {
    let maximum = usize::try_from(limits.max_bytes()).unwrap_or(usize::MAX);
    admit_patch_values(patch, maximum)?;
    let mut reader = ResolvedReader::from_xml(source, limits)
        .map_err(|error| map_resolved_reader_error(error, "XML parsing error in metadata"))?;
    let mut buffer = Vec::new();
    let mut writer = Writer::new(BoundedMetadataWriter::new(source.len(), maximum)?);
    let mut edits = patch.clone();
    let mut consumed = [false; PATCH_FIELD_COUNT];
    let mut prefixes = MetaNamespacePrefixes::default();
    let mut depth = 0usize;
    let mut meta_depth = None;
    let mut patched = false;

    loop {
        let (resolved_namespace, event) = reader
            .read_resolved_event_into(&mut buffer)
            .map_err(metadata_reader_error)?;
        let namespace = known_namespace(&resolved_namespace);
        match event {
            Event::Start(ref element) => {
                let local_name = element.local_name();
                if depth == 0 {
                    prefixes.observe(element, &reader)?;
                }
                if meta_depth.is_none()
                    && namespace == KnownNamespace::Office
                    && local_name.as_ref() == b"meta"
                {
                    patched = true;
                    depth = checked_depth_add(depth)?;
                    meta_depth = Some(depth);
                    write_event(&mut writer, event.clone())?;
                } else if meta_depth == Some(depth)
                    && let Some(field) = patch_field(namespace, local_name.as_ref())
                    && (consumed[field.index()]
                        || !matches!(edits.edit(field), MetaFieldEdit::Preserve))
                {
                    if consumed[field.index()] {
                        // Drop duplicate occurrences of a managed element.
                        skip_element_body(&mut reader)?;
                    } else {
                        consumed[field.index()] = true;
                        if let MetaFieldEdit::Set(values) = edits.take(field) {
                            let end = skip_element_body(&mut reader)?;
                            for value in &values {
                                write_event(&mut writer, event.clone())?;
                                write_text(&mut writer, value)?;
                                write_event(&mut writer, Event::End(end.clone()))?;
                            }
                        } else {
                            skip_element_body(&mut reader)?;
                        }
                    }
                } else {
                    depth = checked_depth_add(depth)?;
                    write_event(&mut writer, event.clone())?;
                }
            },
            Event::Empty(ref element) => {
                let local_name = element.local_name();
                if depth == 0 {
                    prefixes.observe(element, &reader)?;
                }
                if meta_depth.is_none()
                    && namespace == KnownNamespace::Office
                    && local_name.as_ref() == b"meta"
                {
                    patched = true;
                    if edits.has_pending_insertions() {
                        write_event(&mut writer, Event::Start(element.clone()))?;
                        write_pending_insertions(&mut writer, &edits, &prefixes)?;
                        edits.clear_pending_insertions();
                        let name = element_name(element)?;
                        write_event(&mut writer, Event::End(BytesEnd::new(name)))?;
                    } else {
                        write_event(&mut writer, event.clone())?;
                    }
                } else if meta_depth == Some(depth)
                    && let Some(field) = patch_field(namespace, local_name.as_ref())
                    && (consumed[field.index()]
                        || !matches!(edits.edit(field), MetaFieldEdit::Preserve))
                {
                    if !consumed[field.index()] {
                        consumed[field.index()] = true;
                        if let MetaFieldEdit::Set(values) = edits.take(field) {
                            let name = element_name(element)?;
                            for value in &values {
                                write_event(&mut writer, Event::Start(element.clone()))?;
                                write_text(&mut writer, value)?;
                                write_event(&mut writer, Event::End(BytesEnd::new(name.clone())))?;
                            }
                        }
                    }
                    // Removed fields and duplicates drop the empty element.
                } else {
                    write_event(&mut writer, event.clone())?;
                }
            },
            Event::End(ref element) => {
                let closes_meta = meta_depth == Some(depth)
                    && namespace == KnownNamespace::Office
                    && element.local_name().as_ref() == b"meta";
                if closes_meta {
                    write_pending_insertions(&mut writer, &edits, &prefixes)?;
                    edits.clear_pending_insertions();
                    meta_depth = None;
                }
                depth = depth.checked_sub(1).ok_or_else(|| {
                    Error::InvalidFormat(
                        "unexpected closing tag in OpenDocument metadata".to_string(),
                    )
                })?;
                write_event(&mut writer, event.clone())?;
            },
            Event::Eof => break,
            other_event @ (Event::Text(_)
            | Event::CData(_)
            | Event::Comment(_)
            | Event::Decl(_)
            | Event::PI(_)
            | Event::DocType(_)
            | Event::GeneralRef(_)) => write_event(&mut writer, other_event)?,
        }
        buffer.clear();
    }

    if !patched {
        return Ok(None);
    }
    String::from_utf8(writer.into_inner().into_inner())
        .map(Some)
        .map_err(|error| Error::InvalidFormat(format!("patched metadata is not UTF-8: {error}")))
}

/// Write elements for every `Set` edit that no source element consumed,
/// following the ODF schema sequence for simple metadata.
fn write_pending_insertions<W: Write>(
    writer: &mut Writer<W>,
    edits: &MetaXmlPatch,
    prefixes: &MetaNamespacePrefixes,
) -> Result<()> {
    for field in PATCH_INSERTION_ORDER {
        if let MetaFieldEdit::Set(values) = edits.edit(field) {
            let (namespace, local_name) = field.element();
            let (name, declaration) = prefixes.qualified(namespace, local_name);
            for value in values {
                write_text_element(writer, &name, declaration, value)?;
            }
        }
    }
    Ok(())
}

/// Write a simple text element, declaring its namespace locally when the
/// source document bound no prefix for it.
fn write_text_element<W: Write>(
    writer: &mut Writer<W>,
    name: &str,
    namespace_declaration: Option<&'static str>,
    value: &str,
) -> Result<()> {
    let mut start = BytesStart::new(name);
    if let Some(namespace_uri) = namespace_declaration {
        let prefix = name.split(':').next().unwrap_or(name);
        let declaration_name = format!("xmlns:{prefix}");
        start.push_attribute((declaration_name.as_str(), namespace_uri));
    }
    write_event(writer, Event::Start(start))?;
    write_text(writer, value)?;
    write_event(writer, Event::End(BytesEnd::new(name)))
}

/// Write an already-escaped text node.
fn write_text<W: Write>(writer: &mut Writer<W>, value: &str) -> Result<()> {
    write_event(
        writer,
        Event::Text(BytesText::from_escaped(escape_xml(value))),
    )
}

/// Write an event unchanged.
fn write_event<W: Write>(writer: &mut Writer<W>, event: Event<'_>) -> Result<()> {
    writer.write_event(event).map_err(metadata_writer_error)
}

/// Skip events through the end tag of the element whose start tag was just
/// consumed, returning that end tag.
fn skip_element_body(reader: &mut ResolvedReader<'_>) -> Result<BytesEnd<'static>> {
    let mut buffer = Vec::new();
    let mut depth = 1usize;
    loop {
        let (_, event) = reader
            .read_resolved_event_into(&mut buffer)
            .map_err(metadata_reader_error)?;
        match event {
            Event::Start(_) => depth = checked_depth_add(depth)?,
            Event::End(end) => {
                depth -= 1;
                if depth == 0 {
                    return Ok(end.into_owned());
                }
            },
            Event::Eof => {
                return Err(Error::InvalidFormat(
                    "unexpected end of OpenDocument metadata element".to_string(),
                ));
            },
            Event::Empty(_)
            | Event::Text(_)
            | Event::CData(_)
            | Event::Comment(_)
            | Event::Decl(_)
            | Event::PI(_)
            | Event::DocType(_)
            | Event::GeneralRef(_) => {},
        }
        buffer.clear();
    }
}

/// Qualified name of an element as UTF-8.
fn element_name(element: &BytesStart<'_>) -> Result<String> {
    let raw_name = element.name();
    let name = std::str::from_utf8(raw_name.as_ref())
        .map_err(|error| Error::InvalidFormat(format!("invalid metadata element name: {error}")))?;
    try_copy_string(name, "ODF metadata element name")
}

fn extract_text_content(reader: &mut ResolvedReader<'_>) -> Result<String> {
    let mut buffer = Vec::new();
    let mut content = String::new();
    loop {
        let (_, event) = reader
            .read_resolved_event_into(&mut buffer)
            .map_err(metadata_reader_error)?;
        match event {
            Event::Text(text) => {
                let value = text
                    .xml_content(XmlVersion::Implicit1_0)
                    .map_err(metadata_xml_error)?;
                content
                    .try_reserve(value.len())
                    .map_err(|source| Error::Allocation {
                        resource: "ODF metadata text projection",
                        source,
                    })?;
                content.push_str(&value);
            },
            Event::CData(text) => {
                let value = text
                    .xml_content(XmlVersion::Implicit1_0)
                    .map_err(metadata_xml_error)?;
                content
                    .try_reserve(value.len())
                    .map_err(|source| Error::Allocation {
                        resource: "ODF metadata text projection",
                        source,
                    })?;
                content.push_str(&value);
            },
            Event::GeneralRef(reference) => {
                if let Some(character) = reference.resolve_char_ref().map_err(metadata_xml_error)? {
                    content
                        .try_reserve(character.len_utf8())
                        .map_err(|source| Error::Allocation {
                            resource: "ODF metadata text projection",
                            source,
                        })?;
                    content.push(character);
                } else {
                    let name = reference.decode().map_err(metadata_xml_error)?;
                    let replacement = quick_xml::escape::resolve_predefined_entity(&name)
                        .ok_or_else(|| {
                            Error::InvalidFormat(format!(
                                "unresolved entity '&{name};' in OpenDocument metadata"
                            ))
                        })?;
                    content
                        .try_reserve(replacement.len())
                        .map_err(|source| Error::Allocation {
                            resource: "ODF metadata text projection",
                            source,
                        })?;
                    content.push_str(replacement);
                }
            },
            Event::End(_) => return Ok(content),
            Event::Comment(_) | Event::PI(_) => {},
            Event::Eof => {
                return Err(Error::InvalidFormat(
                    "unexpected end of OpenDocument metadata text".to_string(),
                ));
            },
            Event::Start(_) | Event::Empty(_) | Event::Decl(_) | Event::DocType(_) => {
                return Err(Error::InvalidFormat(
                    "nested markup is not allowed in OpenDocument metadata values".to_string(),
                ));
            },
        }
        buffer.clear();
    }
}

fn parse_metadata_attributes(
    metadata: &mut Metadata,
    namespace: KnownNamespace,
    local_name: &[u8],
    element: &BytesStart<'_>,
    reader: &ResolvedReader<'_>,
) -> Result<()> {
    if namespace != KnownNamespace::Meta {
        return Ok(());
    }
    match local_name {
        b"document-statistic" => {
            metadata.statistics = parse_document_statistics(element, reader)?;
        },
        b"template" => {
            metadata.template = Some(TemplateMetadata {
                href: attribute_value(element, reader, XLINK_NAMESPACE, b"href")?,
                title: attribute_value(element, reader, XLINK_NAMESPACE, b"title")?,
                date: attribute_value(element, reader, META_NAMESPACE, b"date")?
                    .and_then(|date| parse_date_time(&date).ok()),
                actuate: attribute_value(element, reader, XLINK_NAMESPACE, b"actuate")?
                    .and_then(|actuate| XLinkActuate::parse(&actuate)),
            });
        },
        b"auto-reload" => {
            metadata.auto_reload = Some(AutoReloadMetadata {
                href: attribute_value(element, reader, XLINK_NAMESPACE, b"href")?,
                delay: attribute_value(element, reader, META_NAMESPACE, b"delay")?
                    .and_then(|delay| crate::datatype::Duration::decode_exact(&delay).ok()),
                show: attribute_value(element, reader, XLINK_NAMESPACE, b"show")?
                    .and_then(|show| XLinkShow::parse(&show)),
                actuate: attribute_value(element, reader, XLINK_NAMESPACE, b"actuate")?
                    .and_then(|actuate| XLinkActuate::parse(&actuate)),
            });
        },
        b"hyperlink-behaviour" => {
            metadata.hyperlink_behaviour = Some(HyperlinkBehaviourMetadata {
                target_frame_name: attribute_value(
                    element,
                    reader,
                    OFFICE_NAMESPACE,
                    b"target-frame-name",
                )?,
                show: attribute_value(element, reader, XLINK_NAMESPACE, b"show")?
                    .and_then(|show| XLinkShow::parse(&show)),
            });
        },
        _ => {},
    }
    Ok(())
}

fn parse_document_statistics(
    element: &BytesStart<'_>,
    reader: &ResolvedReader<'_>,
) -> Result<DocumentStatistics> {
    let mut statistics = DocumentStatistics::default();
    for raw_attribute in element.attributes() {
        let attribute = raw_attribute.map_err(metadata_xml_error)?;
        let (namespace, local_name) = reader.resolver().resolve_attribute(attribute.key);
        if !namespace_is(&namespace, META_NAMESPACE) {
            continue;
        }
        let decoded = attribute
            .decoded_and_normalized_value(XmlVersion::Implicit1_0, reader.decoder())
            .map_err(metadata_xml_error)?;
        if decoded.is_empty() || !decoded.bytes().all(|byte| byte.is_ascii_digit()) {
            return Err(Error::InvalidFormat(format!(
                "invalid non-negative ODF statistic '{decoded}'"
            )));
        }
        let value = parse_count(&decoded);
        match local_name.as_ref() {
            b"page-count" => statistics.page_count = value,
            b"paragraph-count" => statistics.paragraph_count = value,
            b"word-count" => statistics.word_count = value,
            b"character-count" => statistics.character_count = value,
            b"table-count" => statistics.table_count = value,
            b"draw-count" => statistics.draw_count = value,
            b"image-count" => statistics.image_count = value,
            b"ole-object-count" => statistics.ole_object_count = value,
            b"object-count" => statistics.object_count = value,
            b"frame-count" => statistics.frame_count = value,
            b"sentence-count" => statistics.sentence_count = value,
            b"syllable-count" => statistics.syllable_count = value,
            b"non-whitespace-character-count" => {
                statistics.non_whitespace_character_count = value;
            },
            b"row-count" => statistics.row_count = value,
            b"cell-count" => statistics.cell_count = value,
            _ => {},
        }
    }
    Ok(statistics)
}

fn parse_user_defined_property(
    element: &BytesStart<'_>,
    reader: &ResolvedReader<'_>,
    value: String,
) -> Result<UserDefinedMetadata> {
    let name = attribute_value(element, reader, META_NAMESPACE, b"name")?.ok_or_else(|| {
        Error::InvalidFormat("meta:user-defined is missing meta:name".to_string())
    })?;
    let value_type = match attribute_value(element, reader, META_NAMESPACE, b"value-type")?
        .as_deref()
        .unwrap_or("string")
    {
        "float" => UserDefinedValueType::Float,
        "date" => UserDefinedValueType::Date,
        "time" => UserDefinedValueType::Time,
        "boolean" => UserDefinedValueType::Boolean,
        "string" => UserDefinedValueType::String,
        value_type => {
            return Err(Error::InvalidFormat(format!(
                "unsupported ODF metadata value type '{value_type}'"
            )));
        },
    };
    Ok(UserDefinedMetadata {
        name,
        value_type,
        value,
    })
}

fn attribute_value(
    element: &BytesStart<'_>,
    reader: &ResolvedReader<'_>,
    expected_namespace: &[u8],
    expected_local_name: &[u8],
) -> Result<Option<String>> {
    for raw_attribute in element.attributes() {
        let attribute = raw_attribute.map_err(metadata_xml_error)?;
        let (namespace, local_name) = reader.resolver().resolve_attribute(attribute.key);
        if namespace_is(&namespace, expected_namespace)
            && local_name.as_ref() == expected_local_name
        {
            let value = attribute
                .decoded_and_normalized_value(XmlVersion::Implicit1_0, reader.decoder())
                .map_err(metadata_xml_error)?;
            return try_copy_string(&value, "ODF metadata attribute value").map(Some);
        }
    }
    Ok(None)
}

fn checked_depth_add(depth: usize) -> Result<usize> {
    depth.checked_add(1).ok_or_else(|| {
        Error::InvalidFormat("OpenDocument metadata nesting depth overflow".to_string())
    })
}

fn metadata_xml_error(error: impl std::fmt::Display) -> Error {
    Error::InvalidFormat(format!("XML parsing error in metadata: {error}"))
}

fn metadata_writer_error(error: io::Error) -> Error {
    if let Some(limit) = error
        .get_ref()
        .and_then(|source| source.downcast_ref::<MetadataOutputLimit>())
    {
        return metadata_output_limit(
            usize::try_from(limit.observed).unwrap_or(usize::MAX),
            usize::try_from(limit.maximum).unwrap_or(usize::MAX),
        );
    }
    metadata_xml_error(error)
}

fn metadata_reader_error(error: crate::Error) -> Error {
    map_resolved_reader_error(error, "XML parsing error in metadata")
}

/// Parse a run of ASCII digits as a count, saturating at `u64::MAX`.
fn parse_count(text: &str) -> Option<u64> {
    if text.is_empty() || !text.bytes().all(|byte| byte.is_ascii_digit()) {
        return None;
    }
    Some(text.parse().unwrap_or(u64::MAX))
}
