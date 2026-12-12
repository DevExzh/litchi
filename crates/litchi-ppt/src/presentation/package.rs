use super::model::{LazyPictures, Presentation, PresentationData};
use crate::current_user::CurrentUser;
#[cfg(feature = "encryption")]
use crate::encryption::{decrypt_pictures, decrypt_powerpoint_document};
use crate::package::{Error, OpenOptions, Result};
use crate::parsers::RecordParser;
#[cfg(feature = "encryption")]
use crate::persist::PersistMapping;
use crate::records::DocumentStream;
use crate::slide::SlideDirectory;
use litchi_cfb::{OleFile, SharedOleFile};
use litchi_ole_common::property_set::{PropertySetReader as _, SharedPropertySetReader};
use std::io::{Read, Seek};
use std::sync::Arc;

// A PowerPoint 95 file saved with a PowerPoint 97 copy keeps the copy's
// streams in `PP97_DUALSTORAGE`; its root streams hold PowerPoint 95 data.
// LibreOffice (`SdPPTFilter::Import`) and POI read the dual storage whenever
// it holds a document, and take its Current User and Pictures streams from
// the same storage.
const DOCUMENT_PATHS: [&[&str]; 2] = [
    &["PP97_DUALSTORAGE", "PowerPoint Document"],
    &["PowerPoint Document"],
];
/// The presentation stream of a file without a dual storage.
const ROOT_DOCUMENT: &[&str] = &["PowerPoint Document"];
/// The streams `PowerPoint` 95 writes beside its document stream.
const POWERPOINT_95_STREAMS: [&[&str]; 2] = [&["Header"], &["PersistentStorage Directory"]];
/// The stream `PowerPoint` 4.0 keeps its presentation in.
const POWERPOINT_40_STREAM: &[&str] = &["PP40"];

/// The typed error of a `PowerPoint` 95 presentation: a root document stream
/// beside the `PowerPoint` 95 streams (`layout`) whose live `UserEditAtom`
/// cannot be found because its Current User stream is not a
/// `CurrentUserAtom` and it has none.
fn powerpoint_95(error: Error, layout: bool) -> Error {
    match error {
        Error::InvalidFormat(_) if layout => Error::UnsupportedVersion {
            name: "PowerPoint 95",
        },
        error => error,
    }
}

/// Per `DOCUMENT_PATHS` entry, the Current User candidates.
const CURRENT_USER_PATHS: [&[&[&str]]; 2] = [
    &[&["PP97_DUALSTORAGE", "Current User"]],
    &[&["Current User"], &["PP97_DUALSTORAGE", "Current User"]],
];
/// Per `DOCUMENT_PATHS` entry, the Pictures candidates.
const PICTURES_PATHS: [&[&[&str]]; 2] = [&[&["PP97_DUALSTORAGE", "Pictures"]], &[&["Pictures"]]];

/// Projection parsed before its owned CFB is sealed. The retained image
/// descriptor can use that same CFB index once ownership has transferred.
pub(crate) struct ParsedOlePresentation {
    /// The validated summary read while accounting for property-set defects.
    metadata: Option<Box<litchi_core::Metadata>>,
    data: PresentationData,
    deferred_pictures: Option<(&'static [&'static str], usize)>,
}

impl ParsedOlePresentation {
    pub(crate) fn seal(
        mut self,
        shared: &Arc<SharedOleFile>,
    ) -> (Presentation, Option<Box<litchi_core::Metadata>>) {
        if let Some((path, length)) = self.deferred_pictures {
            self.data.pictures_source = Some(LazyPictures::new(
                Arc::clone(shared),
                path,
                length,
                self.data.source_limits,
                #[cfg(feature = "encryption")]
                None,
            ));
        }
        (Presentation::from_data(self.data), self.metadata)
    }
}

/// A record can outlive both the presentation and package. Share their full
/// CFB allocation only if this keeps at most twice the logical document size
/// alive. Image-dominated files retain their smaller document allocation.
fn share_document(stream_len: u64, buffer_capacity: usize) -> bool {
    stream_len >= buffer_capacity.div_ceil(2) as u64
}

impl Presentation {
    /// Create a new Presentation from an OLE file with password-to-open options.
    pub(crate) fn from_ole_with_options<R: Read + Seek>(
        ole: &mut OleFile<R>,
        options: OpenOptions<'_>,
        source_limits: crate::SourceLimits,
    ) -> Result<Self> {
        let parsed = Self::read_ole(ole, options, source_limits, false)?;
        Ok(Self::from_data(parsed.data))
    }

    /// A clear CurrentUser and a 28-byte live UserEditAtom have no encryption
    /// session ([MS-PPT] 2.3.2 and 2.3.3). Recognize that common case before
    /// sealing the owned reader. Other layouts use the ordinary parser so
    /// it can hand the original reader back when a password is required.
    pub(crate) fn has_plain_root_edit(
        ole: &mut OleFile<std::io::Cursor<Vec<u8>>>,
        limits: crate::SourceLimits,
    ) -> bool {
        if ole.exists(DOCUMENT_PATHS[0])
            || !ole
                .stream_len(ROOT_DOCUMENT)
                .is_ok_and(|len| share_document(len, ole.get_ref().get_ref().capacity()))
        {
            return false;
        }
        let mut current = [0; 28];
        if ole
            .read_stream_range(&["Current User"], 0, &mut current)
            .is_err()
        {
            return false;
        }
        let Ok(user) = CurrentUser::parse(&current, &limits) else {
            return false;
        };
        let mut header = [0; 8];
        !user.is_encrypted()
            && ole
                .read_stream_range(
                    ROOT_DOCUMENT,
                    u64::from(user.current_edit_offset()),
                    &mut header,
                )
                .is_ok()
            && header == [0, 0, 0xf5, 0x0f, 28, 0, 0, 0]
    }

    pub(crate) fn read_owned_ole(
        ole: &mut OleFile<std::io::Cursor<Vec<u8>>>,
        options: OpenOptions<'_>,
    ) -> Result<ParsedOlePresentation> {
        Self::read_ole(
            ole,
            options,
            options.source_limits_value(),
            options.defer_pictures,
        )
    }

    fn read_ole<R: Read + Seek>(
        ole: &mut OleFile<R>,
        options: OpenOptions<'_>,
        source_limits: crate::SourceLimits,
        defer_pictures: bool,
    ) -> Result<ParsedOlePresentation> {
        // Resolve and charge every declared stream before materializing any
        // payload. This covers metadata and opaque streams that are reachable
        // through the package's raw-property APIs as well as native streams.
        crate::package::preflight_ole_file(ole, source_limits)?;
        // Resolve the native streams used by the presentation projection.
        let document = locate_stream(
            ole,
            &DOCUMENT_PATHS,
            source_limits.max_input_bytes,
            "PowerPoint Document",
        )?
        .ok_or_else(|| {
            if ole.exists(POWERPOINT_40_STREAM) && !ole.directory_exists(POWERPOINT_40_STREAM) {
                Error::UnsupportedVersion {
                    name: "PowerPoint 4.0",
                }
            } else {
                Error::InvalidFormat("PowerPoint Document stream not found".to_string())
            }
        })?;
        let current_user = locate_stream(
            ole,
            CURRENT_USER_PATHS[document.0],
            source_limits.max_input_bytes,
            "Current User",
        )?;
        let pictures = locate_stream(
            ole,
            PICTURES_PATHS[document.0],
            source_limits.max_input_bytes,
            "Pictures",
        )?;
        let aggregate_bytes = document
            .1
            .checked_add(current_user.map_or(0, |value| value.1))
            .and_then(|value| value.checked_add(pictures.map_or(0, |entry| entry.1)))
            .ok_or(Error::Limit {
                kind: crate::SourceLimitKind::AggregateBytes,
                observed: usize::MAX,
                maximum: source_limits.max_aggregate_input_bytes,
            })?;
        if aggregate_bytes > source_limits.max_aggregate_input_bytes {
            return Err(Error::Limit {
                kind: crate::SourceLimitKind::AggregateBytes,
                observed: aggregate_bytes,
                maximum: source_limits.max_aggregate_input_bytes,
            });
        }

        #[cfg(feature = "encryption")]
        let mut powerpoint_document =
            DocumentStream::Owned(ole.open_stream(DOCUMENT_PATHS[document.0])?);
        #[cfg(not(feature = "encryption"))]
        let powerpoint_document =
            DocumentStream::Owned(ole.open_stream(DOCUMENT_PATHS[document.0])?);
        let current_user_data = current_user
            .map(|(index, _)| ole.open_stream(CURRENT_USER_PATHS[document.0][index]))
            .transpose()?;
        #[cfg(feature = "encryption")]
        let encrypted = decrypt_powerpoint_document(
            &mut powerpoint_document,
            current_user_data.as_deref(),
            options.password,
            source_limits,
        )?;
        #[cfg(not(feature = "encryption"))]
        {
            let _ = options;
            if let Some(parsed_current_user) = current_user_data
                .as_deref()
                .map(|data| CurrentUser::parse(data, &source_limits))
                .and_then(Result::ok)
                && parsed_current_user.is_encrypted()
            {
                return Err(Error::UnsupportedEncryption(
                    crate::package::EncryptionKind::CryptoApi,
                ));
            }
        }

        // Parse document structure. The stream is retained by the presentation
        // anyway, so the record tree borrows its payloads from it.
        //
        // `tolerance` is the open-time aggregation point for repaired
        // non-structural defects (see `crate::leniency`).
        let mut tolerance = crate::leniency::ToleranceReport::default();
        // Container repairs come first: the compound-file reader applied them
        // while the OLE file was opened, before any record was read.
        tolerance.append_container(ole.tolerance_report());
        let powerpoint_document = Arc::new(powerpoint_document);
        // The live UserEditAtom, recovered by a stream scan when the Current
        // User stream is missing or unreadable or its edit offset is unusable.
        // It is located before the records are parsed: a PowerPoint 95
        // document stream has no UserEditAtom and is reported as such rather
        // than through its first record that does not frame as a 97-2003
        // record.
        let head_user_edit = crate::slide::directory::locate_head_user_edit(
            &powerpoint_document,
            current_user_data.as_deref(),
            source_limits,
            &mut tolerance,
        )
        .map_err(|error| {
            let layout = DOCUMENT_PATHS[document.0] == ROOT_DOCUMENT
                && POWERPOINT_95_STREAMS
                    .iter()
                    .all(|path| ole.exists(path) && !ole.directory_exists(path));
            powerpoint_95(error, layout)
        })?;
        let mut parser = RecordParser::new();
        #[cfg(feature = "encryption")]
        if let Some(encryption) = &encrypted {
            parser.parse_shared_document_at_offsets_with_limits(
                &powerpoint_document,
                &encryption.live_offsets,
                source_limits,
            )?;
        } else {
            parser.parse_shared_document_with_limits(
                &powerpoint_document,
                source_limits,
                &mut tolerance,
            )?;
        }
        #[cfg(not(feature = "encryption"))]
        parser.parse_shared_document_with_limits(
            &powerpoint_document,
            source_limits,
            &mut tolerance,
        )?;

        #[cfg(feature = "encryption")]
        let persist_mapping = if let Some(encryption) = &encrypted {
            let mut mapping = PersistMapping::new();
            for &(persist_id, offset) in &encryption.mappings {
                mapping.add_mapping(persist_id, offset);
            }
            mapping
        } else {
            crate::embedded::object::Editor::inspect_live_mapping_at(
                &powerpoint_document,
                head_user_edit,
                options.leniency,
                &mut tolerance,
            )?
        };
        #[cfg(not(feature = "encryption"))]
        let persist_mapping = crate::embedded::object::Editor::inspect_live_mapping_at(
            &powerpoint_document,
            head_user_edit,
            options.leniency,
            &mut tolerance,
        )?;
        let slide_directory = SlideDirectory::build_from_head(
            &powerpoint_document,
            &parser,
            head_user_edit,
            &persist_mapping,
            source_limits,
            &mut tolerance,
        )?;

        #[cfg(feature = "encryption")]
        let defer_pictures = defer_pictures && encrypted.is_none();
        let mut deferred_pictures = None;
        let pictures_data = if let Some((index, length)) = pictures {
            let path = PICTURES_PATHS[document.0][index];
            if defer_pictures {
                // The CFB owner checked the allocation chains during open.
                // Preserve the eager refusal for a damaged Pictures chain.
                ole.check_stream_readable(path)?;
                deferred_pictures = Some((path, length));
                None
            } else {
                let stream = ole.open_stream(path)?;
                #[cfg(feature = "encryption")]
                let stream = if let Some(encryption) = &encrypted {
                    let mut stream = stream;
                    decrypt_pictures(&mut stream, &encryption.crypto, source_limits)?;
                    stream
                } else {
                    stream
                };
                Some(stream)
            }
        } else {
            None
        };

        // The metadata streams' repairs follow every record-level repair.
        // A retained byte owner can reuse the projection made by the
        // property-set reader here. Keep the separate stream walk on an
        // error or report overflow so unrelated repairs are still recorded
        // and the metadata accessor can report the original typed failure.
        let metadata = if defer_pictures
            && let Ok((summary, report)) = ole.metadata_with_report()
            && report.unrecorded() == 0
        {
            for entry in report.defects() {
                tolerance.record(
                    crate::leniency::Defect::PropertySet(entry.defect),
                    entry.context,
                );
            }
            Some(Box::new(litchi_core::Metadata::from(summary)))
        } else {
            tolerance.append_property_sets(|path| ole.property_set_stream(path));
            None
        };

        #[cfg(feature = "encryption")]
        let encryption_profile = encrypted.as_ref().map(|value| value.profile);
        Ok(ParsedOlePresentation {
            metadata,
            deferred_pictures,
            data: PresentationData {
                powerpoint_document,
                parser,
                persist_mapping,
                slide_directory,
                pictures_data,
                pictures_source: None,
                source_limits,
                #[cfg(feature = "vba-inspection")]
                vba_project_limits: options.vba_project_limits_value(),
                tolerance,
                source: None,
                #[cfg(feature = "encryption")]
                encryption: encryption_profile,
                shape_memo: crate::slide::ShapeMemo::default(),
                equation_memo: crate::equation::Memo::default(),
            },
        })
    }

    /// Build a presentation from one validated positional CFB index.
    ///
    /// The required document and Current User streams follow the established
    /// eager semantic path.  A present `Pictures` stream is retained only as
    /// a descriptor; its payload is loaded by the image query methods.
    pub(crate) fn from_shared_with_options(
        shared: Arc<SharedOleFile>,
        options: OpenOptions<'_>,
        source_limits: crate::SourceLimits,
    ) -> Result<Self> {
        // Fence the positional source before any metadata or limit decision;
        // a stale source must never be reported as a fresh limit failure.
        shared.source_version()?;
        crate::package::preflight_shared_ole_file(&shared, source_limits)?;
        let package_bytes = usize::try_from(shared.file_size()).map_err(|_error| Error::Limit {
            kind: crate::SourceLimitKind::InputBytes,
            observed: usize::MAX,
            maximum: source_limits.max_package_bytes,
        })?;
        if package_bytes > source_limits.max_package_bytes {
            return Err(Error::Limit {
                kind: crate::SourceLimitKind::InputBytes,
                observed: package_bytes,
                maximum: source_limits.max_package_bytes,
            });
        }

        let document = locate_shared_stream(
            &shared,
            &DOCUMENT_PATHS,
            source_limits.max_input_bytes,
            "PowerPoint Document",
        )?
        .ok_or_else(|| {
            if shared.stream_len(POWERPOINT_40_STREAM).is_ok() {
                Error::UnsupportedVersion {
                    name: "PowerPoint 4.0",
                }
            } else {
                Error::InvalidFormat("PowerPoint Document stream not found".to_string())
            }
        })?;
        let storage = DOCUMENT_PATHS
            .iter()
            .position(|path| *path == document.0)
            .ok_or_else(|| Error::InvalidFormat("PowerPoint Document stream not found".into()))?;
        let current_user = locate_shared_stream(
            &shared,
            CURRENT_USER_PATHS[storage],
            source_limits.max_input_bytes,
            "Current User",
        )?;
        let pictures = locate_shared_stream(
            &shared,
            PICTURES_PATHS[storage],
            source_limits.max_input_bytes,
            "Pictures",
        )?;
        let aggregate_bytes = document
            .1
            .checked_add(current_user.map_or(0, |value| value.1))
            .and_then(|value| value.checked_add(pictures.map_or(0, |entry| entry.1)))
            .ok_or(Error::Limit {
                kind: crate::SourceLimitKind::AggregateBytes,
                observed: usize::MAX,
                maximum: source_limits.max_aggregate_input_bytes,
            })?;
        if aggregate_bytes > source_limits.max_aggregate_input_bytes {
            return Err(Error::Limit {
                kind: crate::SourceLimitKind::AggregateBytes,
                observed: aggregate_bytes,
                maximum: source_limits.max_aggregate_input_bytes,
            });
        }

        let span = if shared
            .owned_buffer_capacity()
            .is_some_and(|capacity| share_document(document.1 as u64, capacity))
        {
            shared.contiguous_stream(document.0)?
        } else {
            None
        };
        let powerpoint_document = match span {
            Some(span) => DocumentStream::Contiguous(span),
            None => DocumentStream::Owned(shared.open_stream(document.0)?),
        };
        #[cfg(feature = "encryption")]
        let mut powerpoint_document = powerpoint_document;
        let current_user_data = current_user
            .map(|(path, _)| shared.open_stream(path))
            .transpose()?;
        #[cfg(feature = "encryption")]
        let encrypted = decrypt_powerpoint_document(
            &mut powerpoint_document,
            current_user_data.as_deref(),
            options.password,
            source_limits,
        )?;
        #[cfg(not(feature = "encryption"))]
        {
            let _ = options;
            if let Some(parsed_current_user) = current_user_data
                .as_deref()
                .map(|data| CurrentUser::parse(data, &source_limits))
                .and_then(Result::ok)
                && parsed_current_user.is_encrypted()
            {
                return Err(Error::UnsupportedEncryption(
                    crate::package::EncryptionKind::CryptoApi,
                ));
            }
        }

        // `tolerance` is the open-time aggregation point for repaired
        // non-structural defects (see `crate::leniency`).
        let mut tolerance = crate::leniency::ToleranceReport::default();
        // Container repairs come first: the compound-file reader applied them
        // while the OLE file was opened, before any record was read.
        tolerance.append_container(shared.tolerance_report());
        let powerpoint_document = Arc::new(powerpoint_document);
        // The live UserEditAtom, recovered by a stream scan when the Current
        // User stream is missing or unreadable or its edit offset is unusable.
        // It is located before the records are parsed: a PowerPoint 95
        // document stream has no UserEditAtom and is reported as such rather
        // than through its first record that does not frame as a 97-2003
        // record.
        let head_user_edit = crate::slide::directory::locate_head_user_edit(
            &powerpoint_document,
            current_user_data.as_deref(),
            source_limits,
            &mut tolerance,
        )
        .map_err(|error| {
            let layout = document.0 == ROOT_DOCUMENT
                && POWERPOINT_95_STREAMS
                    .iter()
                    .all(|path| shared.stream_len(path).is_ok());
            powerpoint_95(error, layout)
        })?;
        let mut parser = RecordParser::new();
        #[cfg(feature = "encryption")]
        if let Some(encryption) = &encrypted {
            parser.parse_shared_document_at_offsets_with_limits(
                &powerpoint_document,
                &encryption.live_offsets,
                source_limits,
            )?;
        } else {
            parser.parse_shared_document_with_limits(
                &powerpoint_document,
                source_limits,
                &mut tolerance,
            )?;
        }
        #[cfg(not(feature = "encryption"))]
        parser.parse_shared_document_with_limits(
            &powerpoint_document,
            source_limits,
            &mut tolerance,
        )?;

        #[cfg(feature = "encryption")]
        let persist_mapping = if let Some(encryption) = &encrypted {
            let mut mapping = PersistMapping::new();
            for &(persist_id, offset) in &encryption.mappings {
                mapping.add_mapping(persist_id, offset);
            }
            mapping
        } else {
            crate::embedded::object::Editor::inspect_live_mapping_at(
                &powerpoint_document,
                head_user_edit,
                options.leniency,
                &mut tolerance,
            )?
        };
        #[cfg(not(feature = "encryption"))]
        let persist_mapping = crate::embedded::object::Editor::inspect_live_mapping_at(
            &powerpoint_document,
            head_user_edit,
            options.leniency,
            &mut tolerance,
        )?;
        let slide_directory = SlideDirectory::build_from_head(
            &powerpoint_document,
            &parser,
            head_user_edit,
            &persist_mapping,
            source_limits,
            &mut tolerance,
        )?;

        #[cfg(feature = "encryption")]
        let encryption_profile = encrypted.as_ref().map(|value| value.profile);
        #[cfg(feature = "encryption")]
        let pictures_crypto = encrypted.map(|value| value.crypto);
        if shared.is_owned_immutable()
            && let Some((path, _)) = pictures
        {
            shared.check_stream_readable(path)?;
        }
        let pictures_source = pictures.map(|(path, length)| {
            LazyPictures::new(
                Arc::clone(&shared),
                path,
                length,
                source_limits,
                #[cfg(feature = "encryption")]
                pictures_crypto,
            )
        });
        // The metadata streams' repairs follow every record-level repair.
        tolerance.append_property_sets(|path| {
            <SharedOleFile as SharedPropertySetReader>::property_set_stream(&shared, path)
        });
        shared.source_version()?;

        Ok(Self::from_data(PresentationData {
            powerpoint_document,
            parser,
            persist_mapping,
            slide_directory,
            pictures_data: None,
            pictures_source,
            source_limits,
            #[cfg(feature = "vba-inspection")]
            vba_project_limits: options.vba_project_limits_value(),
            tolerance,
            source: Some(shared),
            #[cfg(feature = "encryption")]
            encryption: encryption_profile,
            shape_memo: crate::slide::ShapeMemo::default(),
            equation_memo: crate::equation::Memo::default(),
        }))
    }
}

fn locate_shared_stream(
    shared: &SharedOleFile,
    paths: &[&'static [&'static str]],
    max_bytes: usize,
    _label: &'static str,
) -> Result<Option<(&'static [&'static str], usize)>> {
    for path in paths {
        match shared.stream_len(path) {
            Ok(size) => {
                let size_bytes = usize::try_from(size).map_err(|_err| Error::Limit {
                    kind: crate::SourceLimitKind::EntryBytes,
                    observed: usize::MAX,
                    maximum: max_bytes,
                })?;
                if size_bytes > max_bytes {
                    return Err(Error::Limit {
                        kind: crate::SourceLimitKind::EntryBytes,
                        observed: size_bytes,
                        maximum: max_bytes,
                    });
                }
                return Ok(Some((*path, size_bytes)));
            },
            Err(litchi_cfb::OleError::StreamNotFound) => {},
            Err(error) => return Err(error.into()),
        }
    }
    Ok(None)
}

fn locate_stream<R: Read + Seek>(
    ole: &OleFile<R>,
    paths: &[&[&str]],
    max_bytes: usize,
    _label: &'static str,
) -> Result<Option<(usize, usize)>> {
    for (index, path) in paths.iter().enumerate() {
        match ole.stream_len(path) {
            Ok(size) => {
                let size_bytes = usize::try_from(size).map_err(|_err| Error::Limit {
                    kind: crate::SourceLimitKind::EntryBytes,
                    observed: usize::MAX,
                    maximum: max_bytes,
                })?;
                if size_bytes > max_bytes {
                    return Err(Error::Limit {
                        kind: crate::SourceLimitKind::EntryBytes,
                        observed: size_bytes,
                        maximum: max_bytes,
                    });
                }
                return Ok(Some((index, size_bytes)));
            },
            Err(litchi_cfb::OleError::StreamNotFound) => {},
            Err(error) => return Err(error.into()),
        }
    }
    Ok(None)
}
