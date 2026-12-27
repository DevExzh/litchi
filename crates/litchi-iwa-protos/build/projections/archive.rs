use std::{
    env,
    error::Error,
    fs,
    path::{Path, PathBuf},
};

use super::super::generated_cache::Unless as _;
use super::budget::{enforce_exact_buffa_projection_budget, enforce_table_cell_exact_budget};

pub(super) fn headers(
    buffa_projection_directory: &Path,
    restored: bool,
) -> Result<(), Box<dyn Error>> {
    // Keep the bounded archive-header views independent of the native schema.
    let buffa_archive_header_out_directory =
        PathBuf::from(env::var("OUT_DIR")?).join("buffa-archive-header");
    buffa_build::Config::new()
        .files(&[buffa_projection_directory.join("TSPArchiveHeaderProjection.proto")])
        .includes(&[buffa_projection_directory])
        .out_dir(&buffa_archive_header_out_directory)
        .include_file("iwa_archive_header_buffa_protos.rs")
        .generate_views(true)
        .lazy_views(true)
        .preserve_unknown_fields(true)
        .generate_json(false)
        .generate_text(false)
        .reflect_mode(buffa_build::ReflectMode::Off)
        .idiomatic_field_names(true)
        .unless(restored)
        .compile()?;
    enforce_archive_header_projection_budget(&buffa_archive_header_out_directory)?;

    // Keynote movie media needs only the scalar TSP.DataReference envelope.
    // Keep this sidecar independent from both the full TSP schema and the
    // archive-header projection so neither route can widen the other.
    let buffa_data_reference_out_directory =
        PathBuf::from(env::var("OUT_DIR")?).join("buffa-data-reference");
    buffa_build::Config::new()
        .files(&[buffa_projection_directory.join("TSPDataReferenceProjection.proto")])
        .includes(&[buffa_projection_directory])
        .out_dir(&buffa_data_reference_out_directory)
        .include_file("iwa_data_reference_buffa_protos.rs")
        .generate_views(true)
        .lazy_views(true)
        .preserve_unknown_fields(false)
        .generate_json(false)
        .generate_text(false)
        .reflect_mode(buffa_build::ReflectMode::Off)
        .idiomatic_field_names(true)
        .unless(restored)
        .compile()?;
    enforce_data_reference_projection_budget(&buffa_data_reference_out_directory)?;
    Ok(())
}

pub(super) fn metadata(
    buffa_projection_directory: &Path,
    restored: bool,
) -> Result<(), Box<dyn Error>> {
    // PackageMetadata publication edits only one scalar plus selected nested
    // registry records. Repeated components and records stay on the strict
    // handwritten streaming path to keep the generated closure width-free.
    let buffa_package_metadata_out_directory =
        PathBuf::from(env::var("OUT_DIR")?).join("buffa-package-metadata");
    buffa_build::Config::new()
        .files(&[buffa_projection_directory.join("TSPPackageMetadataArchive.proto")])
        .includes(&[buffa_projection_directory])
        .out_dir(&buffa_package_metadata_out_directory)
        .include_file("iwa_package_metadata_buffa_protos.rs")
        .generate_views(true)
        .lazy_views(true)
        .preserve_unknown_fields(false)
        .generate_json(false)
        .generate_text(false)
        .reflect_mode(buffa_build::ReflectMode::Off)
        .idiomatic_field_names(true)
        .unless(restored)
        .compile()?;
    enforce_package_metadata_projection_budget(&buffa_package_metadata_out_directory)?;

    // PackageMetadata media lifecycle records are projected separately from
    // the registry publication sidecar.  DataInfo and ComponentDataReference
    // owner lists remain on the handwritten streaming path; this projection
    // contains only the scalar fields needed for a Buffa parity check.
    let buffa_package_metadata_media_out_directory =
        PathBuf::from(env::var("OUT_DIR")?).join("buffa-package-metadata-media");
    buffa_build::Config::new()
        .files(&[buffa_projection_directory.join("TSPPackageMetadataMediaArchive.proto")])
        .includes(&[buffa_projection_directory])
        .out_dir(&buffa_package_metadata_media_out_directory)
        .include_file("iwa_package_metadata_media_buffa_protos.rs")
        .generate_views(true)
        .lazy_views(true)
        .preserve_unknown_fields(false)
        .generate_json(false)
        .generate_text(false)
        .reflect_mode(buffa_build::ReflectMode::Off)
        .idiomatic_field_names(true)
        .unless(restored)
        .compile()?;
    enforce_package_metadata_media_projection_budget(&buffa_package_metadata_media_out_directory)?;
    Ok(())
}

fn enforce_archive_header_projection_budget(directory: &Path) -> Result<(), Box<dyn Error>> {
    const EXPECTED_FILES: &[&str] = &[
        "LitchiIwaArchiveHeaderProjection.mod.rs",
        "TSPArchiveHeaderProjection.__lazy_view.rs",
        "TSPArchiveHeaderProjection.__view.rs",
        "TSPArchiveHeaderProjection.rs",
        "iwa_archive_header_buffa_protos.rs",
    ];

    enforce_exact_buffa_projection_budget(
        directory,
        "archive-header Buffa projection",
        EXPECTED_FILES,
        215977,
        36,
        3,
        "f23b43c0202c4f82f172c8c303cbb4be5b410f7b2f4791c007e9d7bb0fce9564",
    )
}

fn enforce_data_reference_projection_budget(directory: &Path) -> Result<(), Box<dyn Error>> {
    const EXPECTED_FILES: &[&str] = &[
        "LitchiIwaDataReferenceProjection.mod.rs",
        "TSPDataReferenceProjection.__lazy_view.rs",
        "TSPDataReferenceProjection.__view.rs",
        "TSPDataReferenceProjection.rs",
        "iwa_data_reference_buffa_protos.rs",
    ];

    enforce_exact_buffa_projection_budget(
        directory,
        "DataReference Buffa projection",
        EXPECTED_FILES,
        26247,
        0,
        0,
        "a0c0253d2bee533881b008ca25a985f5d1891b1e8022afe93127f536f2a171a5",
    )
}

fn enforce_package_metadata_projection_budget(directory: &Path) -> Result<(), Box<dyn Error>> {
    const EXPECTED_FILES: &[&str] = &[
        "LitchiIwaPackageMetadataProjection.mod.rs",
        "TSPPackageMetadataArchive.__lazy_view.rs",
        "TSPPackageMetadataArchive.__view.rs",
        "TSPPackageMetadataArchive.rs",
        "iwa_package_metadata_buffa_protos.rs",
    ];
    enforce_table_cell_exact_budget(
        directory,
        "PackageMetadata",
        EXPECTED_FILES,
        152_025,
        "63818f61efe57503a685d4f3dfc24be27a254fdaf2bf0fa0dde2ba19c021cbb5",
    )
}

fn enforce_package_metadata_media_projection_budget(
    directory: &Path,
) -> Result<(), Box<dyn Error>> {
    // Keep this sidecar intentionally small and width-free.  The generated
    // files are build artifacts, so enforce their shape rather than exposing
    // a generated repeated collection to the public crate.
    const EXPECTED_FILES: usize = 5;
    const MAX_GENERATED_BYTES: u64 = 180 * 1024;
    let mut files = 0usize;
    let mut bytes = 0u64;
    let mut repeated_views = 0usize;
    let mut lazy_repeated_views = 0usize;
    for entry_result in fs::read_dir(directory)? {
        let entry = entry_result?;
        if !entry.file_type()?.is_file() {
            continue;
        }
        files = files
            .checked_add(1)
            .ok_or("PackageMetadata media generated file count overflow")?;
        bytes = bytes
            .checked_add(entry.metadata()?.len())
            .ok_or("PackageMetadata media generated byte count overflow")?;
        let generated = fs::read_to_string(entry.path())?;
        repeated_views = repeated_views
            .checked_add(generated.matches("RepeatedView").count())
            .ok_or("PackageMetadata media repeated-view count overflow")?;
        lazy_repeated_views = lazy_repeated_views
            .checked_add(generated.matches("LazyRepeatedView").count())
            .ok_or("PackageMetadata media lazy repeated-view count overflow")?;
    }
    if files != EXPECTED_FILES
        || bytes > MAX_GENERATED_BYTES
        || repeated_views != 0
        || lazy_repeated_views != 0
    {
        return Err(format!(
            "PackageMetadata media projection generated {files} files/{bytes} bytes/{repeated_views} RepeatedView mentions/{lazy_repeated_views} LazyRepeatedView mentions; expected {EXPECTED_FILES} files, at most {MAX_GENERATED_BYTES} bytes, and no repeated views"
        )
        .into());
    }
    Ok(())
}
