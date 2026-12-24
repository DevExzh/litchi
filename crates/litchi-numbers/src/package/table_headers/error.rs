use litchi_iwa_codecs::table::header_settings as numbers_table_header_settings_codec;
use litchi_iwa_codecs::table::info as table_info_codec;

use super::super::{Error as ReadError, SemanticLimitKind};
use super::{Error, LimitKind, Path};

pub(super) fn usize_as_u64(value: usize) -> u64 {
    u64::try_from(value).unwrap_or(u64::MAX)
}

pub(super) fn map_header_codec_error(
    error: numbers_table_header_settings_codec::DecodeError,
) -> Error {
    if let Some((observed, maximum)) = error.field_limit_values() {
        return Error::Limit {
            kind: LimitKind::WireFields,
            observed: usize_as_u64(observed),
            maximum: usize_as_u64(maximum),
            path: Path::Package,
        };
    }
    if let Some((observed, maximum)) = error.work_limit_values() {
        return Error::Limit {
            kind: LimitKind::WireWork,
            observed: usize_as_u64(observed),
            maximum: usize_as_u64(maximum),
            path: Path::Package,
        };
    }
    match error.wire_resource_limit() {
        Some(numbers_table_header_settings_codec::WireResourceLimit::Bytes {
            observed,
            maximum,
        }) => Error::Limit {
            kind: LimitKind::WireBytes,
            observed: usize_as_u64(observed),
            maximum: usize_as_u64(maximum),
            path: Path::Package,
        },
        Some(numbers_table_header_settings_codec::WireResourceLimit::Nesting {
            observed,
            maximum,
        }) => Error::Limit {
            kind: LimitKind::WireNesting,
            observed: u64::from(observed),
            maximum: u64::from(maximum),
            path: Path::Package,
        },
        _ => Error::InvalidSource {
            path: Path::Package,
        },
    }
}

pub(super) fn map_table_info_codec_error(error: table_info_codec::DecodeError) -> Error {
    if let Some((observed, maximum)) = error.field_limit_values() {
        return Error::Limit {
            kind: LimitKind::WireFields,
            observed: usize_as_u64(observed),
            maximum: usize_as_u64(maximum),
            path: Path::Package,
        };
    }
    if let Some(limit) = error.wire_resource_limit() {
        return match limit {
            table_info_codec::WireResourceLimit::Bytes { observed, maximum } => Error::Limit {
                kind: LimitKind::WireBytes,
                observed: observed.map(usize_as_u64).unwrap_or(u64::MAX),
                maximum: maximum.map(usize_as_u64).unwrap_or(u64::MAX),
                path: Path::Package,
            },
            table_info_codec::WireResourceLimit::Nesting { observed, maximum } => Error::Limit {
                kind: LimitKind::WireNesting,
                observed: observed.map(u64::from).unwrap_or(u64::MAX),
                maximum: maximum.map(u64::from).unwrap_or(u64::MAX),
                path: Path::Package,
            },
            _ => Error::InvalidSource {
                path: Path::Package,
            },
        };
    }
    if let Some((observed, maximum)) = error.work_limit_values() {
        return Error::Limit {
            kind: LimitKind::WireWork,
            observed: usize_as_u64(observed),
            maximum: usize_as_u64(maximum),
            path: Path::Package,
        };
    }
    if let Some((observed, maximum)) = error.output_limit_values() {
        return Error::Limit {
            kind: LimitKind::OutputBytes,
            observed: usize_as_u64(observed),
            maximum: usize_as_u64(maximum),
            path: Path::Package,
        };
    }
    if let Some((observed, maximum)) = error.allocation_limit_values() {
        return Error::Limit {
            kind: LimitKind::WireAllocations,
            observed: usize_as_u64(observed),
            maximum: usize_as_u64(maximum),
            path: Path::Package,
        };
    }
    if let Some((observed, maximum)) = error.retained_limit_values() {
        return Error::Limit {
            kind: LimitKind::WireRetainedBytes,
            observed: usize_as_u64(observed),
            maximum: usize_as_u64(maximum),
            path: Path::Package,
        };
    }
    if let Some((observed, maximum)) = error.scratch_limit_values() {
        return Error::Limit {
            kind: LimitKind::WireScratchBytes,
            observed: usize_as_u64(observed),
            maximum: usize_as_u64(maximum),
            path: Path::Package,
        };
    }
    Error::InvalidSource {
        path: Path::Package,
    }
}

pub(super) fn map_candidate_read_error(error: ReadError) -> Error {
    match error {
        ReadError::InputTooLarge { observed, maximum }
        | ReadError::Archive(litchi_iwa_archive::Error::Limit {
            kind: litchi_iwa_archive::LimitKind::InputBytes,
            observed,
            maximum,
        }) => Error::Limit {
            kind: LimitKind::OutputBytes,
            observed,
            maximum,
            path: Path::Package,
        },
        other => map_read_error(other),
    }
}

pub(super) fn map_read_error(error: ReadError) -> Error {
    match error {
        ReadError::Archive(archive_error) => map_archive_error(archive_error),
        ReadError::Common(common_error) => map_wire_error(common_error),
        ReadError::SemanticLimit {
            kind,
            observed,
            maximum,
            ..
        } => Error::Limit {
            kind: match kind {
                SemanticLimitKind::Objects => LimitKind::PayloadObjects,
                SemanticLimitKind::References => LimitKind::PayloadReferences,
                SemanticLimitKind::FormulaRenderDepth | SemanticLimitKind::FormulaDepth => {
                    LimitKind::WireNesting
                },
                SemanticLimitKind::FormulaRenderWork | SemanticLimitKind::FormulaWork => {
                    LimitKind::WireWork
                },
                SemanticLimitKind::OutputTextBytes
                | SemanticLimitKind::FormulaCategoryBytes
                | SemanticLimitKind::TextBytes => LimitKind::PayloadBytes,
                _ => LimitKind::PayloadItems,
            },
            observed: usize_as_u64(observed),
            maximum: usize_as_u64(maximum),
            path: Path::Package,
        },
        ReadError::InputTooLarge { observed, maximum } => Error::Limit {
            kind: LimitKind::InputBytes,
            observed,
            maximum,
            path: Path::Package,
        },
        _ => Error::InvalidSource {
            path: Path::Package,
        },
    }
}

pub(super) fn map_archive_error(error: litchi_iwa_archive::Error) -> Error {
    match error {
        litchi_iwa_archive::Error::Limit {
            kind,
            observed,
            maximum,
        } => Error::Limit {
            kind: match kind {
                litchi_iwa_archive::LimitKind::InputBytes => LimitKind::InputBytes,
                litchi_iwa_archive::LimitKind::OutputBytes => LimitKind::OutputBytes,
                litchi_iwa_archive::LimitKind::Entries => LimitKind::Entries,
                litchi_iwa_archive::LimitKind::MemberNameBytes
                | litchi_iwa_archive::LimitKind::MetadataBytes => LimitKind::PackageBytes,
                litchi_iwa_archive::LimitKind::CompressedEntryBytes
                | litchi_iwa_archive::LimitKind::EntryBytes => LimitKind::EntryBytes,
                litchi_iwa_archive::LimitKind::TotalBytes => LimitKind::TotalEntryBytes,
                litchi_iwa_archive::LimitKind::IwaStreamBytes => LimitKind::PayloadBytes,
                litchi_iwa_archive::LimitKind::IwaTotalBytes => LimitKind::TotalPayloadBytes,
            },
            observed,
            maximum,
            path: Path::Package,
        },
        litchi_iwa_archive::Error::Allocation { amount, .. } => Error::Allocation {
            amount,
            path: Path::Package,
        },
        litchi_iwa_archive::Error::Reassembly(_) => {
            Error::Refused(crate::package::table_headers::Refusal::UnsupportedSource)
        },
        litchi_iwa_archive::Error::Iwa(core_error) => map_core_error(core_error),
        _ => Error::InvalidSource {
            path: Path::Package,
        },
    }
}

pub(super) fn map_core_error(error: litchi_iwa_core::Error) -> Error {
    match error {
        litchi_iwa_core::Error::Limit {
            kind,
            observed,
            maximum,
        } => Error::Limit {
            kind: match kind {
                litchi_iwa_core::LimitKind::Objects => LimitKind::PayloadObjects,
                litchi_iwa_core::LimitKind::Messages
                | litchi_iwa_core::LimitKind::MessagesPerObject => LimitKind::PayloadMessages,
                litchi_iwa_core::LimitKind::HeaderNesting => LimitKind::WireNesting,
                litchi_iwa_core::LimitKind::HeaderFields
                | litchi_iwa_core::LimitKind::MetadataItems
                | litchi_iwa_core::LimitKind::SnappyFrames => LimitKind::PayloadItems,
                _ => LimitKind::PayloadBytes,
            },
            observed: usize_as_u64(observed),
            maximum: usize_as_u64(maximum),
            path: Path::Package,
        },
        litchi_iwa_core::Error::Allocation { requested, .. } => Error::Allocation {
            amount: requested,
            path: Path::Package,
        },
        _ => Error::InvalidSource {
            path: Path::Package,
        },
    }
}

pub(super) fn map_wire_error(error: litchi_iwa_common::Error) -> Error {
    match error {
        litchi_iwa_common::Error::LimitExceeded {
            kind,
            observed,
            limit,
        } => Error::Limit {
            kind: match kind {
                litchi_iwa_common::LimitKind::InputBytes => LimitKind::WireBytes,
                litchi_iwa_common::LimitKind::OutputBytes => LimitKind::WireOutputBytes,
                litchi_iwa_common::LimitKind::Fields => LimitKind::WireFields,
                litchi_iwa_common::LimitKind::Nesting => LimitKind::WireNesting,
                litchi_iwa_common::LimitKind::RewriteWork => LimitKind::WireWork,
                _ => LimitKind::PayloadItems,
            },
            observed: usize_as_u64(observed),
            maximum: usize_as_u64(limit),
            path: Path::Package,
        },
        litchi_iwa_common::Error::Allocation { amount, .. } => Error::Allocation {
            amount,
            path: Path::Package,
        },
        _ => Error::InvalidSource {
            path: Path::Package,
        },
    }
}
