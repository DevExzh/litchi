//! Archive access and neutral `manifest.xml` codecs.

use super::model::{
    Archive, ArchiveLimits, ArchiveMetadata, ArchiveNames, ArchiveReaderKind, Entry, Manifest,
    PreparedArchive,
};
use super::path::validate_manifest_path;
use crate::core::{ResolvedReader, XmlStreamLimits};
use crate::map_resolved_reader_error;
use litchi_core::{Error, Resource, ResourceLimit, Result};
use quick_xml::XmlVersion;
use quick_xml::events::{BytesStart, Event};
use quick_xml::name::{Namespace, ResolveResult};
use soapberry_zip::office::ArchiveReader;
use std::borrow::Cow;
use std::collections::{HashMap, HashSet};

const MANIFEST_NAMESPACE: &[u8] = b"urn:oasis:names:tc:opendocument:xmlns:manifest:1.0";
const OPENOFFICE_MANIFEST: &[u8] = b"http://openoffice.org/2001/manifest";
const LOEXT_NAMESPACE: &[u8] =
    b"urn:org:documentfoundation:names:experimental:office:xmlns:loext:1.0";
const MANIFEST_PATHS: [&str; 2] = ["META-INF/manifest.xml", "manifest.xml"];
/// Hard parser ceiling shared with the default validation policy.
///
/// Configured validation limits may tighten this value, but the typed and
/// neutral manifest parsers remain bounded by this hard ceiling.
pub(crate) const MAX_MANIFEST_ENTRIES: usize = 100_000;

#[derive(Clone, Copy)]
pub(crate) enum ManifestScanElement {
    FileEntry,
    EncryptionData,
    Algorithm,
    StartKeyGeneration,
    KeyDerivation,
    Other,
}

#[derive(Clone, Copy)]
pub(crate) enum ManifestScanEvent {
    Start(ManifestScanElement),
    Empty(ManifestScanElement),
    End(ManifestScanElement),
    Eof,
    Other,
}

pub(crate) enum ManifestScanAttributes {
    Manifest(Result<HashMap<Vec<u8>, String>>),
    ManifestAndLoext(Result<(HashMap<Vec<u8>, String>, HashMap<Vec<u8>, String>)>),
}

/// Preserve ZIP resource-limit and allocation failures at the ODF boundary.
///
/// The neutral package layer is the owner of borrowed archive access, so all
/// callers (including the core package owner and the detector) use this one
/// mapping instead of flattening archive limits into format strings.
pub(crate) fn map_archive_error(error: soapberry_zip::Error) -> Error {
    map_archive_error_kind(error.into_kind())
}

pub(crate) fn map_archive_error_kind(kind: soapberry_zip::ErrorKind) -> Error {
    match kind {
        soapberry_zip::ErrorKind::Allocation { resource, source } => {
            Error::Allocation { resource, source }
        },
        soapberry_zip::ErrorKind::LimitExceeded {
            resource,
            actual,
            maximum,
        } => archive_limit_error(resource, actual, maximum),
        soapberry_zip::ErrorKind::IO(io_error) => Error::Io(io_error),
        kind => Error::InvalidFormat(soapberry_zip::Error::from(kind).to_string()),
    }
}

fn archive_limit_error(resource: soapberry_zip::LimitResource, actual: u64, maximum: u64) -> Error {
    let (dimension, scope) = match resource {
        soapberry_zip::LimitResource::FileCount => (Resource::Objects, "ODF ZIP file count"),
        soapberry_zip::LimitResource::MemberNameBytes => {
            (Resource::InputBytes, "ODF ZIP member name bytes")
        },
        soapberry_zip::LimitResource::MetadataBytes => {
            (Resource::InputBytes, "ODF ZIP metadata bytes")
        },
        soapberry_zip::LimitResource::CompressedSize => {
            (Resource::InputBytes, "ODF ZIP compressed bytes")
        },
        soapberry_zip::LimitResource::EntrySize => (Resource::InputBytes, "ODF ZIP entry bytes"),
        soapberry_zip::LimitResource::TotalSize => (Resource::InputBytes, "ODF ZIP total bytes"),
    };
    Error::ResourceLimit(ResourceLimit {
        resource: dimension,
        observed: actual,
        limit: maximum,
        scope: scope.into(),
    })
}

fn try_copy_bytes(value: &[u8], resource: &'static str) -> Result<Vec<u8>> {
    let mut output = Vec::new();
    output
        .try_reserve_exact(value.len())
        .map_err(|source| Error::Allocation { resource, source })?;
    output.extend_from_slice(value);
    Ok(output)
}

fn try_copy_string(value: &str, resource: &'static str) -> Result<String> {
    let mut output = String::new();
    output
        .try_reserve_exact(value.len())
        .map_err(|source| Error::Allocation { resource, source })?;
    output.push_str(value);
    Ok(output)
}

impl<'data> Archive<'data> {
    /// Open an ODF ZIP archive from a borrowed byte slice under the caller's
    /// selected archive policy.
    ///
    /// # Errors
    ///
    /// Returns an error when `data` is not a readable ZIP archive.
    pub fn new(data: &'data [u8], limits: ArchiveLimits) -> Result<Self> {
        #[cfg(test)]
        super::model::note_index_build();
        let reader =
            ArchiveReader::new(data, limits.into_zip_limits()).map_err(map_archive_error)?;
        Ok(Self {
            reader: ArchiveReaderKind::Borrowed(reader),
        })
    }

    /// Adopt an already indexed owned archive without rescanning its central
    /// directory.
    pub(crate) fn from_prepared(index: PreparedArchive) -> Self {
        Self {
            reader: ArchiveReaderKind::Prepared(index),
        }
    }

    /// Read and decode one archive member.
    ///
    /// # Errors
    ///
    /// Returns an error when `path` is absent or its content cannot be read.
    pub fn read(&self, path: &str) -> Result<Vec<u8>> {
        let result = match &self.reader {
            ArchiveReaderKind::Borrowed(reader) => reader.read(path),
            ArchiveReaderKind::Prepared(reader) => reader.read(path),
        };
        result.map_err(map_archive_error)
    }

    /// Read one archive member after checking its declared uncompressed size
    /// against a caller-selected finite limit.
    pub fn read_with_limit(
        &self,
        path: &str,
        maximum: u64,
        scope: &'static str,
    ) -> Result<Vec<u8>> {
        let metadata = self.metadata(path)?;
        if metadata.uncompressed_size() > maximum {
            return Err(Error::ResourceLimit(ResourceLimit {
                resource: Resource::InputBytes,
                observed: metadata.uncompressed_size(),
                limit: maximum,
                scope: scope.into(),
            }));
        }
        self.read(path)
    }

    /// Read one UTF-8 archive member.
    ///
    /// # Errors
    ///
    /// Returns an error when `path` cannot be read or does not contain UTF-8.
    pub fn read_string(&self, path: &str) -> Result<String> {
        let bytes = self.read(path)?;
        String::from_utf8(bytes)
            .map_err(|error| Error::InvalidFormat(format!("Invalid UTF-8 in '{path}': {error}")))
    }

    /// Read one UTF-8 archive member under a declared-size limit.
    pub fn read_string_with_limit(
        &self,
        path: &str,
        maximum: u64,
        scope: &'static str,
    ) -> Result<String> {
        let bytes = self.read_with_limit(path, maximum, scope)?;
        String::from_utf8(bytes)
            .map_err(|error| Error::InvalidFormat(format!("Invalid UTF-8 in '{path}': {error}")))
    }

    /// Return declared ZIP metadata for one archive member without reading
    /// or decompressing its payload.
    pub fn metadata(&self, path: &str) -> Result<ArchiveMetadata> {
        let result = match &self.reader {
            ArchiveReaderKind::Borrowed(reader) => reader.metadata(path),
            ArchiveReaderKind::Prepared(reader) => reader.metadata(path),
        };
        result
            .map(|metadata| ArchiveMetadata {
                compressed_size: metadata.compressed_size(),
                uncompressed_size: metadata.uncompressed_size(),
                directory: metadata.is_directory(),
            })
            .map_err(map_archive_error)
    }

    /// Read the package manifest XML under the caller's selected raw XML
    /// policy, accepting both common ODF locations.
    ///
    /// # Errors
    ///
    /// Returns an error when neither conventional manifest location can be
    /// read as UTF-8.
    pub fn read_manifest_xml(&self, limits: XmlStreamLimits) -> Result<String> {
        self.read_manifest_xml_bounded(limits.max_bytes(), "ODF manifest bytes")
    }

    /// Read the package manifest while checking its declared size before
    /// materialization. This package-owner seam is crate-private because
    /// public raw callers must use [`Self::read_manifest_xml`] with an
    /// explicit XML policy.
    pub(crate) fn read_manifest_xml_bounded(
        &self,
        maximum: u64,
        scope: &'static str,
    ) -> Result<String> {
        if self.contains(MANIFEST_PATHS[0]) {
            return self.read_string_with_limit(MANIFEST_PATHS[0], maximum, scope);
        }
        if self.contains(MANIFEST_PATHS[1]) {
            return self.read_string_with_limit(MANIFEST_PATHS[1], maximum, scope);
        }
        Err(Error::InvalidFormat(
            "No manifest.xml found in ODF package".to_string(),
        ))
    }

    /// Check whether an archive member exists.
    #[must_use]
    pub fn contains(&self, path: &str) -> bool {
        match &self.reader {
            ArchiveReaderKind::Borrowed(reader) => reader.contains(path),
            ArchiveReaderKind::Prepared(reader) => reader.contains(path),
        }
    }

    /// Iterate over archive members in physical order.
    pub fn file_names(&self) -> ArchiveNames<'_> {
        match &self.reader {
            ArchiveReaderKind::Borrowed(reader) => ArchiveNames::Borrowed(reader.file_names()),
            ArchiveReaderKind::Prepared(reader) => ArchiveNames::Prepared(reader.file_names()),
        }
    }

    /// Check whether an archive member uses ZIP Store.
    ///
    /// # Errors
    ///
    /// Returns an error when `path` cannot be inspected in the ZIP archive.
    pub fn is_stored(&self, path: &str) -> Result<bool> {
        let result = match &self.reader {
            ArchiveReaderKind::Borrowed(reader) => reader.is_stored(path),
            ArchiveReaderKind::Prepared(reader) => reader.is_stored(path),
        };
        result.map_err(map_archive_error)
    }
}

/// Read and parse the family-neutral package manifest under the caller's
/// selected raw XML policy.
///
/// # Errors
///
/// Returns an error when the manifest member cannot be read or parsed.
pub fn read_manifest(archive: &Archive<'_>, limits: XmlStreamLimits) -> Result<Manifest> {
    parse_manifest(&archive.read_manifest_xml(limits)?, limits)
}

/// Observe a manifest while the neutral parser validates and indexes it.
///
/// The callback is deliberately crate-private: it is the sharing seam between
/// the neutral package owner and the typed encryption owner.  Keeping the
/// event loop here means callers that need both views do not have to parse the
/// manifest XML twice.  Callback failures are retained until the neutral scan
/// completes so a neutral validation error keeps its historical precedence.
pub(crate) trait ManifestScanObserver {
    fn wants_attributes(&self) -> bool {
        false
    }

    fn event(
        &mut self,
        event: ManifestScanEvent,
        attributes: Option<ManifestScanAttributes>,
        file_entry_path: Option<&str>,
        file_entry_size: Option<u64>,
    ) -> Result<()>;
}

pub(crate) fn parse_manifest_with_observer<O: ManifestScanObserver>(
    xml: &str,
    observer: &mut O,
    limits: XmlStreamLimits,
) -> Result<(Manifest, Option<Error>)> {
    let mut reader = ResolvedReader::from_xml(xml, limits)
        .map_err(|error| map_resolved_reader_error(error, "Invalid manifest XML"))?;
    let mut entries = HashMap::new();
    let mut current_path: Option<String> = None;
    let mut observer_error = None;
    let mut manifest_namespace = None;

    loop {
        let (namespace, event) = reader
            .read_resolved_event()
            .map_err(|error| map_resolved_reader_error(error, "Invalid manifest XML"))?;
        // Early OpenOffice packages use the older namespace throughout the
        // manifest. Select it only at the root, so an extension in a modern
        // manifest cannot supply entries or override their attributes.
        if manifest_namespace.is_none()
            && let Event::Start(root) | Event::Empty(root) = &event
        {
            manifest_namespace = Some(
                if root.local_name().as_ref() == b"manifest"
                    && matches!(
                        namespace,
                        ResolveResult::Bound(Namespace(OPENOFFICE_MANIFEST))
                    )
                {
                    OPENOFFICE_MANIFEST
                } else {
                    MANIFEST_NAMESPACE
                },
            );
        }
        let ns = manifest_namespace.unwrap_or(MANIFEST_NAMESPACE);
        let scan_event = classify_manifest_event(&namespace, &event, ns);
        let mut attributes = if observer_error.is_none() && observer.wants_attributes() {
            scan_attributes(&reader, &event, scan_event, ns)
        } else {
            None
        };
        let mut callback_called = false;
        match &event {
            Event::Start(element)
                if matches!(
                    scan_event,
                    ManifestScanEvent::Start(ManifestScanElement::FileEntry)
                ) =>
            {
                if current_path.is_some() {
                    return Err(Error::InvalidFormat(
                        "Nested manifest file entries are invalid".to_string(),
                    ));
                }
                let (path, entry) = parse_entry(&reader, element, ns)?.ok_or_else(|| {
                    Error::InvalidFormat("Manifest file entry has no full path".to_string())
                })?;
                validate_manifest_path(&path)?;
                if entries.contains_key(&path) {
                    return Err(Error::InvalidFormat(format!(
                        "Duplicate manifest file entry '{path}'"
                    )));
                }
                if entries.len() >= MAX_MANIFEST_ENTRIES {
                    return Err(Error::InvalidFormat(
                        "manifest file entries exceed the configured ODF ceiling".to_string(),
                    ));
                }
                entries.try_reserve(1).map_err(|source| Error::Allocation {
                    resource: "ODF manifest entry index",
                    source,
                })?;
                current_path = Some(try_copy_string(&path, "ODF manifest current path")?);
                if observer_error.is_none()
                    && let Err(error) = observer.event(
                        scan_event,
                        attributes.take(),
                        Some(path.as_str()),
                        entry.size,
                    )
                {
                    observer_error = Some(error);
                }
                callback_called = true;
                entries.insert(path, entry);
            },
            Event::Empty(element)
                if matches!(
                    scan_event,
                    ManifestScanEvent::Empty(ManifestScanElement::FileEntry)
                ) =>
            {
                let (path, entry) = parse_entry(&reader, element, ns)?.ok_or_else(|| {
                    Error::InvalidFormat("Manifest file entry has no full path".to_string())
                })?;
                validate_manifest_path(&path)?;
                if entries.contains_key(&path) {
                    return Err(Error::InvalidFormat(format!(
                        "Duplicate manifest file entry '{path}'"
                    )));
                }
                if entries.len() >= MAX_MANIFEST_ENTRIES {
                    return Err(Error::InvalidFormat(
                        "manifest file entries exceed the configured ODF ceiling".to_string(),
                    ));
                }
                entries.try_reserve(1).map_err(|source| Error::Allocation {
                    resource: "ODF manifest entry index",
                    source,
                })?;
                entries.insert(path, entry);
            },
            _ => {},
        };

        if observer_error.is_none() && !callback_called {
            if let Err(error) = observer.event(scan_event, attributes.take(), None, None) {
                observer_error = Some(error);
            }
        }

        if matches!(
            &event,
            Event::End(_element)
                if matches!(scan_event, ManifestScanEvent::End(ManifestScanElement::FileEntry))
        ) {
            current_path = None;
        }
        if matches!(&event, Event::Eof) {
            break;
        }
    }

    if current_path.is_some() {
        return Err(Error::InvalidFormat(
            "Incomplete manifest file entry".to_string(),
        ));
    }
    let mimetype = entries
        .get("/")
        .map(|entry| try_copy_string(&entry.media_type, "ODF manifest mimetype"))
        .transpose()?
        .unwrap_or_default();
    Ok((Manifest { mimetype, entries }, observer_error))
}

fn classify_manifest_event(
    namespace: &ResolveResult<'_>,
    event: &Event<'_>,
    ns: &[u8],
) -> ManifestScanEvent {
    let classify = |local: &[u8]| {
        if !matches!(namespace, ResolveResult::Bound(Namespace(uri)) if *uri == ns) {
            return ManifestScanElement::Other;
        }
        match local {
            b"file-entry" => ManifestScanElement::FileEntry,
            b"encryption-data" => ManifestScanElement::EncryptionData,
            b"algorithm" => ManifestScanElement::Algorithm,
            b"start-key-generation" => ManifestScanElement::StartKeyGeneration,
            b"key-derivation" => ManifestScanElement::KeyDerivation,
            _ => ManifestScanElement::Other,
        }
    };
    match event {
        Event::Start(element) => ManifestScanEvent::Start(classify(element.local_name().as_ref())),
        Event::Empty(element) => ManifestScanEvent::Empty(classify(element.local_name().as_ref())),
        Event::End(element) => ManifestScanEvent::End(classify(element.local_name().as_ref())),
        Event::Eof => ManifestScanEvent::Eof,
        Event::Text(_)
        | Event::CData(_)
        | Event::Comment(_)
        | Event::Decl(_)
        | Event::PI(_)
        | Event::DocType(_)
        | Event::GeneralRef(_) => ManifestScanEvent::Other,
    }
}

fn scan_attributes(
    reader: &ResolvedReader<'_>,
    event: &Event<'_>,
    scan_event: ManifestScanEvent,
    ns: &[u8],
) -> Option<ManifestScanAttributes> {
    let element = match event {
        Event::Start(element) | Event::Empty(element) => element,
        Event::End(_)
        | Event::Text(_)
        | Event::CData(_)
        | Event::Comment(_)
        | Event::Decl(_)
        | Event::PI(_)
        | Event::DocType(_)
        | Event::GeneralRef(_)
        | Event::Eof => return None,
    };
    match scan_event {
        ManifestScanEvent::Start(ManifestScanElement::KeyDerivation)
        | ManifestScanEvent::Empty(ManifestScanElement::KeyDerivation) => {
            Some(ManifestScanAttributes::ManifestAndLoext(
                scan_manifest_and_loext_attributes(reader, element, ns),
            ))
        },
        ManifestScanEvent::Start(ManifestScanElement::EncryptionData)
        | ManifestScanEvent::Empty(ManifestScanElement::EncryptionData)
        | ManifestScanEvent::Start(ManifestScanElement::Algorithm)
        | ManifestScanEvent::Empty(ManifestScanElement::Algorithm)
        | ManifestScanEvent::Start(ManifestScanElement::StartKeyGeneration)
        | ManifestScanEvent::Empty(ManifestScanElement::StartKeyGeneration) => Some(
            ManifestScanAttributes::Manifest(scan_manifest_attributes(reader, element, ns)),
        ),
        ManifestScanEvent::Start(ManifestScanElement::FileEntry)
        | ManifestScanEvent::Empty(ManifestScanElement::FileEntry)
        | ManifestScanEvent::Start(ManifestScanElement::Other)
        | ManifestScanEvent::Empty(ManifestScanElement::Other)
        | ManifestScanEvent::End(_)
        | ManifestScanEvent::Eof
        | ManifestScanEvent::Other => None,
    }
}

fn scan_manifest_attributes(
    reader: &ResolvedReader<'_>,
    element: &BytesStart<'_>,
    ns: &[u8],
) -> Result<HashMap<Vec<u8>, String>> {
    let mut values = HashMap::new();
    for raw_attribute in element.attributes() {
        let attribute = raw_attribute.map_err(|error| {
            Error::InvalidFormat(format!("Invalid manifest attribute: {error}"))
        })?;
        let (namespace, local) = reader.resolver().resolve_attribute(attribute.key);
        if !matches!(namespace, ResolveResult::Bound(Namespace(uri)) if uri == ns) {
            continue;
        }
        let value = attribute
            .decoded_and_normalized_value(XmlVersion::Implicit1_0, reader.decoder())
            .map_err(|error| {
                Error::InvalidFormat(format!("Invalid manifest attribute value: {error}"))
            })?;
        if values.contains_key(local.as_ref()) {
            return Err(Error::InvalidFormat(
                "Duplicate manifest attribute".to_string(),
            ));
        }
        values.try_reserve(1).map_err(|source| Error::Allocation {
            resource: "ODF typed manifest attributes",
            source,
        })?;
        let key = try_copy_bytes(local.as_ref(), "ODF typed manifest attribute name")?;
        let value = match value {
            Cow::Owned(value) => value,
            Cow::Borrowed(value) => try_copy_string(value, "ODF typed manifest attribute value")?,
        };
        values.insert(key, value);
    }
    Ok(values)
}

fn scan_manifest_and_loext_attributes(
    reader: &ResolvedReader<'_>,
    element: &BytesStart<'_>,
    ns: &[u8],
) -> Result<(HashMap<Vec<u8>, String>, HashMap<Vec<u8>, String>)> {
    let mut manifest = HashMap::new();
    let mut loext = HashMap::new();
    for raw_attribute in element.attributes() {
        let attribute = raw_attribute.map_err(|error| {
            Error::InvalidFormat(format!("Invalid manifest attribute: {error}"))
        })?;
        let (namespace, local) = reader.resolver().resolve_attribute(attribute.key);
        let target = match namespace {
            ResolveResult::Bound(Namespace(uri)) if uri == ns => &mut manifest,
            ResolveResult::Bound(Namespace(uri)) if uri == LOEXT_NAMESPACE => &mut loext,
            _ => continue,
        };
        let value = attribute
            .decoded_and_normalized_value(XmlVersion::Implicit1_0, reader.decoder())
            .map_err(|error| {
                Error::InvalidFormat(format!("Invalid manifest attribute value: {error}"))
            })?;
        if target.contains_key(local.as_ref()) {
            return Err(Error::InvalidFormat(
                "Duplicate manifest key-derivation attribute".to_string(),
            ));
        }
        target.try_reserve(1).map_err(|source| Error::Allocation {
            resource: "ODF key-derivation attributes",
            source,
        })?;
        let key = try_copy_bytes(local.as_ref(), "ODF key-derivation attribute name")?;
        let value = match value {
            Cow::Owned(value) => value,
            Cow::Borrowed(value) => try_copy_string(value, "ODF key-derivation attribute value")?,
        };
        target.insert(key, value);
    }
    Ok((manifest, loext))
}

/// Read the neutral file-entry model under the caller's selected raw XML
/// policy.
///
/// # Errors
///
/// Returns an error when the XML is malformed or contains invalid manifest
/// entries.
pub fn parse_manifest(xml: &str, limits: XmlStreamLimits) -> Result<Manifest> {
    struct NoopObserver;
    impl ManifestScanObserver for NoopObserver {
        fn event(
            &mut self,
            _event: ManifestScanEvent,
            _attributes: Option<ManifestScanAttributes>,
            _file_entry_path: Option<&str>,
            _file_entry_size: Option<u64>,
        ) -> Result<()> {
            Ok(())
        }
    }

    let (manifest, _) = parse_manifest_with_observer(xml, &mut NoopObserver, limits)?;
    Ok(manifest)
}

/// Return whether a package path is a likely embedded media resource.
#[must_use]
pub fn is_media_path(path: &str) -> bool {
    path.starts_with("Pictures/")
        || path.starts_with("media/")
        || path.starts_with("Object/")
        || has_ascii_extension(path, b".png")
        || has_ascii_extension(path, b".jpg")
        || has_ascii_extension(path, b".jpeg")
        || has_ascii_extension(path, b".gif")
        || has_ascii_extension(path, b".svg")
}

fn parse_entry(
    reader: &ResolvedReader<'_>,
    element: &BytesStart<'_>,
    ns: &[u8],
) -> Result<Option<(String, Entry)>> {
    let mut path = None;
    let mut media_type = None;
    let mut size = None;
    // File entries normally have only the three fields below. Keep names
    // of extensions only when necessary to detect duplicate expanded names.
    let mut other_names = HashSet::new();
    let duplicate = || Error::InvalidFormat("Duplicate manifest attribute".to_string());
    for raw_attribute in element.attributes() {
        let attribute = raw_attribute.map_err(|error| {
            Error::InvalidFormat(format!("Invalid manifest attribute: {error}"))
        })?;
        let (namespace, local) = reader.resolver().resolve_attribute(attribute.key);
        if !matches!(namespace, ResolveResult::Bound(Namespace(uri)) if uri == ns) {
            continue;
        }
        let value = attribute
            .decoded_and_normalized_value(XmlVersion::Implicit1_0, reader.decoder())
            .map_err(|error| {
                Error::InvalidFormat(format!("Invalid manifest attribute value: {error}"))
            })?;
        let slot = match local.as_ref() {
            b"full-path" => &mut path,
            b"media-type" => &mut media_type,
            b"size" => &mut size,
            name => {
                if other_names.contains(name) {
                    return Err(duplicate());
                }
                other_names
                    .try_reserve(1)
                    .map_err(|source| Error::Allocation {
                        resource: "ODF manifest attributes",
                        source,
                    })?;
                other_names.insert(try_copy_bytes(name, "ODF manifest attribute name")?);
                continue;
            },
        };
        if slot.is_some() {
            return Err(duplicate());
        }
        *slot = Some(match value {
            Cow::Owned(value) => value,
            Cow::Borrowed(value) => try_copy_string(value, "ODF manifest attribute value")?,
        });
    }
    let Some(full_path) = path.filter(|p| !p.is_empty()) else {
        return Ok(None);
    };
    let size = size
        .map(|value| {
            value.parse::<u64>().map_err(|error| {
                Error::InvalidFormat(format!("Invalid manifest size for '{full_path}': {error}"))
            })
        })
        .transpose()?;
    Ok(Some((
        full_path,
        Entry {
            media_type: media_type.unwrap_or_default(),
            size,
        },
    )))
}

fn has_ascii_extension(path: &str, extension: &[u8]) -> bool {
    let bytes = path.as_bytes();
    bytes
        .get(bytes.len().saturating_sub(extension.len())..)
        .is_some_and(|suffix| suffix.eq_ignore_ascii_case(extension))
}
