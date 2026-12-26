use std::{
    env,
    error::Error,
    fs,
    path::{Path, PathBuf},
};

use sha2::{Digest, Sha256};

use super::super::generated_cache::Unless as _;

pub(super) fn generate(
    buffa_projection_directory: &Path,
    restored: bool,
) -> Result<(), Box<dyn Error>> {
    // Keynote movie title/caption reads need only the required drawable
    // envelope and its two optional references. Keep the MovieArchive
    // extension closure out of generated code; strict raw traversal owns all
    // unrelated fields and source preservation.
    let buffa_keynote_movie_caption_out_directory =
        PathBuf::from(env::var("OUT_DIR")?).join("buffa-keynote-movie-caption");
    buffa_build::Config::new()
        .files(&[buffa_projection_directory.join("KNMovieCaptionArchive.proto")])
        .includes(&[buffa_projection_directory])
        .out_dir(&buffa_keynote_movie_caption_out_directory)
        .include_file("iwa_keynote_movie_caption_buffa_protos.rs")
        .generate_views(true)
        .lazy_views(true)
        .preserve_unknown_fields(false)
        .generate_json(false)
        .generate_text(false)
        .reflect_mode(buffa_build::ReflectMode::Off)
        .idiomatic_field_names(true)
        .unless(restored)
        .compile()?;
    enforce_keynote_movie_caption_projection_budget(&buffa_keynote_movie_caption_out_directory)?;

    // Keynote movie playback uses only the required drawable envelope and the
    // six scalar playback fields. Keep the complete MovieArchive graph out of
    // generated code; the strict raw codec owns validation and preservation.
    let buffa_movie_playback_out_directory =
        PathBuf::from(env::var("OUT_DIR")?).join("buffa-movie-playback");
    buffa_build::Config::new()
        .files(&[buffa_projection_directory.join("TSDMoviePlaybackArchive.proto")])
        .includes(&[buffa_projection_directory])
        .out_dir(&buffa_movie_playback_out_directory)
        .include_file("iwa_movie_playback_buffa_protos.rs")
        .generate_views(true)
        .lazy_views(true)
        .preserve_unknown_fields(false)
        .generate_json(false)
        .generate_text(false)
        .reflect_mode(buffa_build::ReflectMode::Off)
        .idiomatic_field_names(true)
        .unless(restored)
        .compile()?;
    enforce_movie_playback_projection_budget(&buffa_movie_playback_out_directory)?;

    // Image adjustments need only the complete ImageArchive envelope and its
    // optional field-14 scalar controls. Advanced native adjustment fields
    // stay on the strict source-preserving path.
    let buffa_image_adjustments_out_directory =
        PathBuf::from(env::var("OUT_DIR")?).join("buffa-image-adjustments");
    buffa_build::Config::new()
        .files(&[buffa_projection_directory.join("TSDImageAdjustmentsArchive.proto")])
        .includes(&[buffa_projection_directory])
        .out_dir(&buffa_image_adjustments_out_directory)
        .include_file("iwa_image_adjustments_buffa_protos.rs")
        .generate_views(true)
        .lazy_views(true)
        .preserve_unknown_fields(false)
        .generate_json(false)
        .generate_text(false)
        .reflect_mode(buffa_build::ReflectMode::Off)
        .idiomatic_field_names(true)
        .unless(restored)
        .compile()?;
    enforce_image_adjustments_projection_budget(&buffa_image_adjustments_out_directory)?;

    // Keynote movie geometry keeps only the drawable/geometry envelope in the
    // generated lazy view. Point and Size remain opaque bytes so the strict
    // codec can preserve framing, unknown fields, and future extensions.
    let buffa_keynote_movie_geometry_out_directory =
        PathBuf::from(env::var("OUT_DIR")?).join("buffa-keynote-movie-geometry");
    buffa_build::Config::new()
        .files(&[buffa_projection_directory.join("KNMovieGeometryArchive.proto")])
        .includes(&[buffa_projection_directory])
        .out_dir(&buffa_keynote_movie_geometry_out_directory)
        .include_file("iwa_keynote_movie_geometry_buffa_protos.rs")
        .generate_views(true)
        .lazy_views(true)
        .preserve_unknown_fields(false)
        .generate_json(false)
        .generate_text(false)
        .reflect_mode(buffa_build::ReflectMode::Off)
        .idiomatic_field_names(true)
        .unless(restored)
        .compile()?;
    enforce_keynote_movie_geometry_projection_budget(&buffa_keynote_movie_geometry_out_directory)?;

    // Media properties borrow only their four owned scalar fields. Geometry,
    // references, and future fields remain in the strict codec's source spans.
    let buffa_keynote_media_properties_out_directory =
        PathBuf::from(env::var("OUT_DIR")?).join("buffa-keynote-media-properties");
    buffa_build::Config::new()
        .files(&[buffa_projection_directory.join("KNMoviePropertiesArchive.proto")])
        .includes(&[buffa_projection_directory])
        .out_dir(&buffa_keynote_media_properties_out_directory)
        .include_file("iwa_keynote_media_properties_buffa_protos.rs")
        .generate_views(true)
        .lazy_views(true)
        .preserve_unknown_fields(false)
        .generate_json(false)
        .generate_text(false)
        .reflect_mode(buffa_build::ReflectMode::Off)
        .idiomatic_field_names(true)
        .unless(restored)
        .compile()?;
    enforce_keynote_media_properties_projection_budget(
        &buffa_keynote_media_properties_out_directory,
    )?;
    Ok(())
}

fn enforce_keynote_movie_caption_projection_budget(directory: &Path) -> Result<(), Box<dyn Error>> {
    const EXPECTED_FILES: usize = 5;
    const MAX_GENERATED_BYTES: u64 = 96 * 1024;
    let mut files = 0usize;
    let mut bytes = 0u64;
    let mut repeated = 0usize;
    let mut lazy_repeated = 0usize;
    for entry_result in fs::read_dir(directory)? {
        let entry = entry_result?;
        if !entry.file_type()?.is_file() {
            continue;
        }
        files = files
            .checked_add(1)
            .ok_or("generated file count overflow")?;
        bytes = bytes
            .checked_add(entry.metadata()?.len())
            .ok_or("generated byte count overflow")?;
        let generated = fs::read_to_string(entry.path())?;
        repeated = repeated
            .checked_add(generated.matches("RepeatedView").count())
            .ok_or("generated repeated-view count overflow")?;
        lazy_repeated = lazy_repeated
            .checked_add(generated.matches("LazyRepeatedView").count())
            .ok_or("generated lazy-repeated-view count overflow")?;
    }
    if files != EXPECTED_FILES || bytes > MAX_GENERATED_BYTES || repeated != 0 || lazy_repeated != 0
    {
        return Err(format!(
            "Keynote movie-caption projection generated {files} files/{bytes} bytes/{repeated} RepeatedView mentions/{lazy_repeated} LazyRepeatedView mentions; expected {EXPECTED_FILES} files, at most {MAX_GENERATED_BYTES} bytes, and no repeated views"
        )
        .into());
    }
    Ok(())
}

fn enforce_movie_playback_projection_budget(directory: &Path) -> Result<(), Box<dyn Error>> {
    const EXPECTED_FILES: [&str; 5] = [
        "LitchiIwaProjection.mod.rs",
        "TSDMoviePlaybackArchive.__lazy_view.rs",
        "TSDMoviePlaybackArchive.__view.rs",
        "TSDMoviePlaybackArchive.rs",
        "iwa_movie_playback_buffa_protos.rs",
    ];
    const EXPECTED_GENERATED_BYTES: u64 = 41_734;
    const EXPECTED_DIGEST: &str =
        "89c272197f79f352b5400e3e915fb93e666a5da5baffea89761e6cdf4959a4d2";

    let mut entries = fs::read_dir(directory)?
        .map(|result| result.map(|entry| (entry.file_name(), entry.path(), entry.file_type())))
        .collect::<Result<Vec<_>, _>>()?;
    entries.sort_by(|left, right| left.0.cmp(&right.0));
    let mut files = Vec::new();
    let mut bytes = 0u64;
    let mut repeated_views = 0usize;
    let mut lazy_repeated_views = 0usize;
    let mut digest = Sha256::new();
    for (file_name, path, file_type_result) in entries {
        if !file_type_result?.is_file() {
            continue;
        }
        let name = file_name
            .into_string()
            .map_err(|_name| "movie playback projection generated a non-UTF-8 filename")?;
        let generated = fs::read(path)?;
        let text = std::str::from_utf8(&generated)?;
        bytes = bytes
            .checked_add(u64::try_from(generated.len())?)
            .ok_or("movie playback generated-byte count overflow")?;
        repeated_views = repeated_views
            .checked_add(text.matches("RepeatedView").count())
            .ok_or("movie playback repeated-view count overflow")?;
        lazy_repeated_views = lazy_repeated_views
            .checked_add(text.matches("LazyRepeatedView").count())
            .ok_or("movie playback lazy-repeated-view count overflow")?;
        digest.update(generated);
        files.push(name);
    }
    let aggregate_digest = digest
        .finalize()
        .iter()
        .map(|byte| format!("{byte:02x}"))
        .collect::<String>();
    if files.as_slice() != EXPECTED_FILES
        || bytes != EXPECTED_GENERATED_BYTES
        || repeated_views != 0
        || lazy_repeated_views != 0
        || aggregate_digest != EXPECTED_DIGEST
    {
        return Err(format!(
            "movie playback projection generated {files:?}/{bytes} bytes/{repeated_views} RepeatedView mentions/{lazy_repeated_views} LazyRepeatedView mentions/digest {aggregate_digest}; expected exactly {EXPECTED_FILES:?}/{EXPECTED_GENERATED_BYTES} bytes/zero repeated views/digest {EXPECTED_DIGEST}"
        )
        .into());
    }
    Ok(())
}

fn enforce_image_adjustments_projection_budget(directory: &Path) -> Result<(), Box<dyn Error>> {
    // This closure contains two singular messages (the ImageArchive shell and
    // its field-14 adjustment shell). Keep the bound broad enough for Buffa's
    // generated source split while rejecting repeated storage and accidental
    // generated ownership of the advanced controls.
    const MIN_GENERATED_FILES: usize = 5;
    const MAX_GENERATED_FILES: usize = 9;
    const MAX_GENERATED_BYTES: u64 = 128 * 1024;

    let mut files = 0usize;
    let mut bytes = 0u64;
    for entry_result in fs::read_dir(directory)? {
        let entry = entry_result?;
        if !entry.file_type()?.is_file() {
            continue;
        }
        files = files
            .checked_add(1)
            .ok_or("image-adjustments generated file count overflow")?;
        bytes = bytes
            .checked_add(entry.metadata()?.len())
            .ok_or("image-adjustments generated byte count overflow")?;
        let generated = fs::read_to_string(entry.path())?;
        if generated.contains("RepeatedView") || generated.contains("LazyRepeatedView") {
            return Err("image-adjustments projection generated repeated lazy storage".into());
        }
    }
    if !(MIN_GENERATED_FILES..=MAX_GENERATED_FILES).contains(&files) || bytes > MAX_GENERATED_BYTES
    {
        return Err(format!(
            "image-adjustments projection generated {files} files/{bytes} bytes; expected {MIN_GENERATED_FILES}..={MAX_GENERATED_FILES} files and at most {MAX_GENERATED_BYTES} bytes"
        )
        .into());
    }
    Ok(())
}

fn enforce_keynote_movie_geometry_projection_budget(
    directory: &Path,
) -> Result<(), Box<dyn Error>> {
    const EXPECTED_FILES: usize = 5;
    const MAX_GENERATED_BYTES: u64 = 96 * 1024;
    let mut files = 0usize;
    let mut bytes = 0u64;
    let mut repeated = 0usize;
    let mut lazy_repeated = 0usize;
    for entry_result in fs::read_dir(directory)? {
        let entry = entry_result?;
        if !entry.file_type()?.is_file() {
            continue;
        }
        files = files
            .checked_add(1)
            .ok_or("generated file count overflow")?;
        bytes = bytes
            .checked_add(entry.metadata()?.len())
            .ok_or("generated byte count overflow")?;
        let generated = fs::read_to_string(entry.path())?;
        repeated = repeated
            .checked_add(generated.matches("RepeatedView").count())
            .ok_or("generated repeated-view count overflow")?;
        lazy_repeated = lazy_repeated
            .checked_add(generated.matches("LazyRepeatedView").count())
            .ok_or("generated lazy-repeated-view count overflow")?;
    }
    if files != EXPECTED_FILES || bytes > MAX_GENERATED_BYTES || repeated != 0 || lazy_repeated != 0
    {
        return Err(format!(
            "Keynote movie-geometry projection generated {files} files/{bytes} bytes/{repeated} RepeatedView mentions/{lazy_repeated} LazyRepeatedView mentions; expected {EXPECTED_FILES} files, at most {MAX_GENERATED_BYTES} bytes, and no repeated views"
        )
        .into());
    }
    Ok(())
}

fn enforce_keynote_media_properties_projection_budget(
    directory: &Path,
) -> Result<(), Box<dyn Error>> {
    const EXPECTED_FILES: usize = 5;
    const MAX_GENERATED_BYTES: u64 = 80 * 1024;
    let mut files = 0usize;
    let mut bytes = 0u64;
    let mut repeated = 0usize;
    let mut lazy_repeated = 0usize;
    for entry_result in fs::read_dir(directory)? {
        let entry = entry_result?;
        if !entry.file_type()?.is_file() {
            continue;
        }
        files = files
            .checked_add(1)
            .ok_or("generated file count overflow")?;
        bytes = bytes
            .checked_add(entry.metadata()?.len())
            .ok_or("generated byte count overflow")?;
        let generated = fs::read_to_string(entry.path())?;
        repeated = repeated
            .checked_add(generated.matches("RepeatedView").count())
            .ok_or("generated repeated-view count overflow")?;
        lazy_repeated = lazy_repeated
            .checked_add(generated.matches("LazyRepeatedView").count())
            .ok_or("generated lazy-repeated-view count overflow")?;
    }
    if files != EXPECTED_FILES || bytes > MAX_GENERATED_BYTES || repeated != 0 || lazy_repeated != 0
    {
        return Err(format!(
            "Keynote media-properties projection generated {files} files/{bytes} bytes/{repeated} RepeatedView mentions/{lazy_repeated} LazyRepeatedView mentions; expected {EXPECTED_FILES} files, at most {MAX_GENERATED_BYTES} bytes, and no repeated views"
        )
        .into());
    }
    Ok(())
}
