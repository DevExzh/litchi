use std::{
    env,
    error::Error,
    fs,
    path::{Path, PathBuf},
};

use super::super::generated_cache::Unless as _;

pub(super) fn generate(
    buffa_projection_directory: &Path,
    restored: bool,
) -> Result<(), Box<dyn Error>> {
    // Lifecycle reference lists are streamed by the strict codec. The
    // generated sidecar contains only bounded scalar reference/UUID views.
    let buffa_keynote_media_lifecycle_out_directory =
        PathBuf::from(env::var("OUT_DIR")?).join("buffa-keynote-media-lifecycle");
    buffa_build::Config::new()
        .files(&[buffa_projection_directory.join("KNMediaLifecycleArchive.proto")])
        .includes(&[buffa_projection_directory])
        .out_dir(&buffa_keynote_media_lifecycle_out_directory)
        .include_file("iwa_keynote_media_lifecycle_buffa_protos.rs")
        .generate_views(true)
        .lazy_views(true)
        .preserve_unknown_fields(false)
        .generate_json(false)
        .generate_text(false)
        .reflect_mode(buffa_build::ReflectMode::Off)
        .idiomatic_field_names(true)
        .unless(restored)
        .compile()?;
    enforce_keynote_media_lifecycle_projection_budget(
        &buffa_keynote_media_lifecycle_out_directory,
    )?;

    // Fresh Keynote audio/movie authoring uses a small borrowed Buffa view
    // closure.  The native MovieArchive graph remains the compatibility
    // schema; this projection is write-only and cannot widen that ingress.
    let buffa_keynote_media_creation_out_directory =
        PathBuf::from(env::var("OUT_DIR")?).join("buffa-keynote-media-creation");
    buffa_build::Config::new()
        .files(&[buffa_projection_directory.join("TSDKeynoteMediaCreationArchive.proto")])
        .includes(&[buffa_projection_directory])
        .out_dir(&buffa_keynote_media_creation_out_directory)
        .include_file("iwa_keynote_media_creation_buffa_protos.rs")
        .generate_views(true)
        .lazy_views(true)
        .preserve_unknown_fields(false)
        .generate_json(false)
        .generate_text(false)
        .reflect_mode(buffa_build::ReflectMode::Off)
        .idiomatic_field_names(true)
        .unless(restored)
        .compile()?;
    enforce_keynote_media_creation_projection_budget(&buffa_keynote_media_creation_out_directory)?;

    // Fresh Keynote rectangle text-box authoring uses a narrow borrowed
    // Buffa view closure.  The complete ShapeInfo/Storage graphs remain the
    // compatibility schema and source-owned bytes remain authoritative for
    // clone/edit operations.
    let buffa_keynote_shape_creation_out_directory =
        PathBuf::from(env::var("OUT_DIR")?).join("buffa-keynote-shape-creation");
    buffa_build::Config::new()
        .files(&[buffa_projection_directory.join("TSDKeynoteShapeCreationArchive.proto")])
        .includes(&[buffa_projection_directory])
        .out_dir(&buffa_keynote_shape_creation_out_directory)
        .include_file("iwa_keynote_shape_creation_buffa_protos.rs")
        .generate_views(true)
        .lazy_views(false)
        .preserve_unknown_fields(false)
        .generate_json(false)
        .generate_text(false)
        .reflect_mode(buffa_build::ReflectMode::Off)
        .idiomatic_field_names(true)
        .unless(restored)
        .compile()?;
    enforce_keynote_shape_creation_projection_budget(&buffa_keynote_shape_creation_out_directory)?;

    // Fresh Keynote build records use an equally narrow borrowed Buffa view
    // closure.  Existing build graphs remain source-authoritative.
    let buffa_keynote_build_creation_out_directory =
        PathBuf::from(env::var("OUT_DIR")?).join("buffa-keynote-build-creation");
    buffa_build::Config::new()
        .files(&[buffa_projection_directory.join("KNKeynoteBuildCreationArchive.proto")])
        .includes(&[buffa_projection_directory])
        .out_dir(&buffa_keynote_build_creation_out_directory)
        .include_file("iwa_keynote_build_creation_buffa_protos.rs")
        .generate_views(true)
        .lazy_views(true)
        .preserve_unknown_fields(false)
        .generate_json(false)
        .generate_text(false)
        .reflect_mode(buffa_build::ReflectMode::Off)
        .idiomatic_field_names(true)
        .unless(restored)
        .compile()?;
    enforce_keynote_build_creation_projection_budget(&buffa_keynote_build_creation_out_directory)?;
    Ok(())
}

fn enforce_keynote_media_lifecycle_projection_budget(
    directory: &Path,
) -> Result<(), Box<dyn Error>> {
    // Keep this sidecar intentionally small and width-free.  The generated
    // files are build artifacts, so enforce their shape rather than exposing
    // a generated repeated collection to the public crate.
    const EXPECTED_FILES: usize = 5;
    const MAX_GENERATED_BYTES: u64 = 192 * 1024;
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
            .ok_or("Keynote media lifecycle generated file count overflow")?;
        bytes = bytes
            .checked_add(entry.metadata()?.len())
            .ok_or("Keynote media lifecycle generated byte count overflow")?;
        let generated = fs::read_to_string(entry.path())?;
        repeated_views = repeated_views
            .checked_add(generated.matches("RepeatedView").count())
            .ok_or("Keynote media lifecycle repeated-view count overflow")?;
        lazy_repeated_views = lazy_repeated_views
            .checked_add(generated.matches("LazyRepeatedView").count())
            .ok_or("Keynote media lifecycle lazy repeated-view count overflow")?;
    }
    if files != EXPECTED_FILES
        || bytes > MAX_GENERATED_BYTES
        || repeated_views != 0
        || lazy_repeated_views != 0
    {
        return Err(format!(
            "Keynote media lifecycle projection generated {files} files/{bytes} bytes/{repeated_views} RepeatedView mentions/{lazy_repeated_views} LazyRepeatedView mentions; expected {EXPECTED_FILES} files, at most {MAX_GENERATED_BYTES} bytes, and no repeated views"
        )
        .into());
    }
    Ok(())
}

fn enforce_keynote_media_creation_projection_budget(
    directory: &Path,
) -> Result<(), Box<dyn Error>> {
    const EXPECTED_FILES: usize = 5;
    // The write-only closure contains no repeated fields. Keep a finite
    // generated-size ceiling so a future schema edit cannot pull in the full
    // MovieArchive graph.
    const MAX_GENERATED_BYTES: u64 = 384 * 1024;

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
            .ok_or("Keynote media creation generated file count overflow")?;
        bytes = bytes
            .checked_add(entry.metadata()?.len())
            .ok_or("Keynote media creation generated byte count overflow")?;
        let generated = fs::read_to_string(entry.path())?;
        repeated_views = repeated_views
            .checked_add(generated.matches("RepeatedView").count())
            .ok_or("Keynote media creation repeated-view count overflow")?;
        lazy_repeated_views = lazy_repeated_views
            .checked_add(generated.matches("LazyRepeatedView").count())
            .ok_or("Keynote media creation lazy-repeated-view count overflow")?;
    }

    if files != EXPECTED_FILES
        || bytes > MAX_GENERATED_BYTES
        || repeated_views != 0
        || lazy_repeated_views != 0
    {
        return Err(format!(
            "Keynote media creation projection generated {files} files/{bytes} bytes/{repeated_views} RepeatedView mentions/{lazy_repeated_views} LazyRepeatedView mentions; expected {EXPECTED_FILES} files, at most {MAX_GENERATED_BYTES} bytes, and no repeated views"
        )
        .into());
    }
    Ok(())
}

fn enforce_keynote_shape_creation_projection_budget(
    directory: &Path,
) -> Result<(), Box<dyn Error>> {
    const EXPECTED_FILES: usize = 4;
    // The rectangle text-box closure contains one bounded repeated point and
    // one bounded repeated text field. Keep the generated source finite so a
    // future projection edit cannot pull in the complete native graph.
    const MAX_GENERATED_BYTES: u64 = 768 * 1024;

    let mut files = 0usize;
    let mut bytes = 0u64;
    for entry_result in fs::read_dir(directory)? {
        let entry = entry_result?;
        if !entry.file_type()?.is_file() {
            continue;
        }
        files = files
            .checked_add(1)
            .ok_or("Keynote shape creation generated file count overflow")?;
        bytes = bytes
            .checked_add(entry.metadata()?.len())
            .ok_or("Keynote shape creation generated byte count overflow")?;
    }

    if files != EXPECTED_FILES || bytes > MAX_GENERATED_BYTES {
        return Err(format!(
            "Keynote shape creation projection generated {files} files/{bytes} bytes; expected {EXPECTED_FILES} files and at most {MAX_GENERATED_BYTES} bytes"
        )
        .into());
    }
    Ok(())
}

fn enforce_keynote_build_creation_projection_budget(
    directory: &Path,
) -> Result<(), Box<dyn Error>> {
    const EXPECTED_FILES: usize = 5;
    const MAX_GENERATED_BYTES: u64 = 384 * 1024;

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
            .ok_or("Keynote build creation generated file count overflow")?;
        bytes = bytes
            .checked_add(entry.metadata()?.len())
            .ok_or("Keynote build creation generated byte count overflow")?;
        let generated = fs::read_to_string(entry.path())?;
        repeated_views = repeated_views
            .checked_add(generated.matches("RepeatedView").count())
            .ok_or("Keynote build creation repeated-view count overflow")?;
        lazy_repeated_views = lazy_repeated_views
            .checked_add(generated.matches("LazyRepeatedView").count())
            .ok_or("Keynote build creation lazy-repeated-view count overflow")?;
    }

    if files != EXPECTED_FILES
        || bytes > MAX_GENERATED_BYTES
        || repeated_views != 0
        || lazy_repeated_views != 0
    {
        return Err(format!(
            "Keynote build creation projection generated {files} files/{bytes} bytes/{repeated_views} RepeatedView mentions/{lazy_repeated_views} LazyRepeatedView mentions; expected {EXPECTED_FILES} files, at most {MAX_GENERATED_BYTES} bytes, and no repeated views"
        )
        .into());
    }
    Ok(())
}
