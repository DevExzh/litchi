pub use litchi_xldm::{
    BackupLog, Compression, FileEntry, FileGroup, FileGroupClass, FileKind, GeneratedNameKind,
    GeneratedPath, Header, Limits, LoggedFile, Offset, OlapProofLimits, PartitionMarker, Size,
    Storage, StorageProfile, WriteAccess, XLDM_PAGE_SIZE, XLDM_STREAM_SIGNATURE, Xldm140Closure,
    Xldm140ClosureMember, Xldm140ColumnBinding, Xldm140ColumnIdentity, Xldm140FileReplacement,
    Xldm140IdentityProjection, Xldm140InversePatch, Xldm140MemberSection, Xldm140Patch,
    Xldm140PatchBytes, Xldm140RelationshipIdentity, Xldm140TableIdentity,
    Xldm140TimeGroupingBinding, Xldm140TimeGroupingContentType, XmlEncoding, compression, crypt,
    generated, identity, metadata, native, olap, olapproof, project_xldm140_identity,
    project_xldm140_identity_with_closure, prove_xldm140_closure,
    validate_xldm140_identity_closure,
};

/// Classify a generated path while preserving the XLSX facade error type.
pub fn classify_generated_path(path: &str) -> crate::error::Result<GeneratedPath> {
    litchi_xldm::classify_generated_path(path).map_err(super::map_xldm_error)
}

/// Inspect an XLDM stream while preserving the XLSX facade error type.
pub fn inspect<'a>(bytes: &'a [u8], limits: &Limits) -> crate::error::Result<Storage<'a>> {
    litchi_xldm::inspect(bytes, limits).map_err(super::map_xldm_error)
}

/// Inspect a borrowed XLDM stream through the source-sharing API.
pub fn inspect_shared<'a>(bytes: &'a [u8], limits: &Limits) -> crate::error::Result<Storage<'a>> {
    litchi_xldm::inspect_shared(bytes, limits).map_err(super::map_xldm_error)
}

/// Write an unchanged or explicitly edited XLDM storage snapshot.
pub fn write(storage: &Storage<'_>, limits: &Limits) -> crate::error::Result<Vec<u8>> {
    litchi_xldm::write(storage, limits).map_err(super::map_xldm_error)
}
