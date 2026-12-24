//! Strict lazy PackageMetadata media-lifecycle records.
//!
//! This module owns only the small metadata closure needed by a format owner
//! while it edits an existing media item.  It deliberately does not own
//! package data members, object archives, or media bytes.  `PackageMetadata`
//! remains a caller-owned byte slice: repeated `DataInfo`, `ComponentInfo`,
//! and `ObjectReference` records are streamed by the handwritten scanner and
//! are never materialized through a generated repeated view.
//!
//! The writer is a two-pass, raw-preserving transaction.  The first pass
//! validates the complete source and calculates an exact output size; the
//! second pass writes one fallibly-reserved candidate and validates it again
//! before returning it.  Unknown fields in untouched records retain their
//! source bytes.  A record selected for mutation is rejected when its unknown
//! fields make ownership ambiguous.

mod limits;
pub use limits::{DecodeError, DecodeLimit, DecodeOptions, InvalidReason};

mod snapshots;
pub use snapshots::{
    ComponentDataReferenceSnapshot, ComponentSelector, ComponentSnapshot, DataInfoSnapshot,
    DecodeReport, OwnerSnapshot, PackageMetadataMediaVisitor,
};

mod metadata_map;
pub use metadata_map::{DataMetadataMapEntry, DataMetadataMapSource, DataMetadataMapVisitor};

mod scan;
use scan::{NoopVisitor, ScanState};
pub use scan::{inspect_package_metadata_media, visit_package_metadata_media};

mod identities;
#[cfg(test)]
use identities::{ComponentIdentity, finish_component_identities};
use identities::{finish_u64_identities, sort_work, validate_unique_records};

mod records;
use records::{
    parse_component, parse_data_info, parse_reference_facts, validate_optional_name,
    validate_packed_varints, validate_required_name,
};

mod validation;
use validation::{map_decode, validate_batch, validate_nonzero};

mod lookup;
use lookup::{
    component_facts, data_info_facts, data_info_matches, data_reference_facts,
    data_references_removed_after_owner_batch, operation_component_matches, owner_facts,
    owner_matches, selected_data_info,
};

mod encoding;
use encoding::{
    CountSink, Sink, VecSink, data_replacement_for, emit_data_info, emit_field_header, emit_owner,
    emit_rewritten_data_info, emit_varint_field,
};

mod rewrite;
use rewrite::{field_bytes, rewrite_source};

mod execution;
pub use execution::{
    MediaRewriteOutput, PreparedPackageMetadataMediaRewrite, RewriteError, RewriteExecutionLimits,
    RewriteExecutionRequirements, RewriteReport,
    prepare_package_metadata_media_content_replacements, prepare_package_metadata_media_rewrite,
    rewrite_package_metadata_media, rewrite_package_metadata_media_content_replacement,
    rewrite_package_metadata_media_content_replacements,
};

mod batch;
pub use batch::{
    DataInfoAddition, DataInfoContentReplacement, DataInfoRemoval, DataInfoReplacement,
    DataReferenceOwnerAddition, DataReferenceOwnerCountUpdate, DataReferenceOwnerRemoval,
    MediaRewriteBatch,
};

mod wire;
use wire::{WireField, bytes, decode_varint, encoded_len, fields, next_field, utf8, varint};

const MAX_RECURSION: u32 = 64;
const MAX_FIELD_NUMBER: u32 = 0x1fff_ffff;
const SHA1_DIGEST_BYTES: usize = 20;
const ROOT_LAST_IDENTIFIER_FIELD: u32 = 1;
const ROOT_COMPONENT_FIELD: u32 = 3;
const ROOT_DATA_INFO_FIELD: u32 = 4;
const ROOT_SAVE_TOKEN_FIELD: u32 = 8;
const ROOT_DATA_METADATA_MAP_FIELD: u32 = 10;
const ROOT_VERSIONED_COMPONENT_FIELD: u32 = 11;
const DATA_METADATA_MAP_ENTRY_FIELD: u32 = 1;
const DATA_METADATA_MAP_ENTRY_DATA_FIELD: u32 = 1;
const DATA_METADATA_MAP_ENTRY_METADATA_FIELD: u32 = 2;
const COMPONENT_IDENTIFIER_FIELD: u32 = 1;
const COMPONENT_PREFERRED_LOCATOR_FIELD: u32 = 2;
const COMPONENT_LOCATOR_FIELD: u32 = 3;
const COMPONENT_DATA_REFERENCE_FIELD: u32 = 7;
const DATA_IDENTIFIER_FIELD: u32 = 1;
const DATA_DIGEST_FIELD: u32 = 2;
const DATA_PREFERRED_NAME_FIELD: u32 = 3;
const DATA_FILE_NAME_FIELD: u32 = 4;
const DATA_MATERIALIZED_LENGTH_FIELD: u32 = 18;
const OWNER_OBJECT_IDENTIFIER_FIELD: u32 = 1;
const OWNER_COUNT_FIELD: u32 = 2;

#[cfg(test)]
mod content_replacement_tests;
#[cfg(test)]
mod tests;
