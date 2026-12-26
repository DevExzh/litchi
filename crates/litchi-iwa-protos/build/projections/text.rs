use std::{
    env,
    error::Error,
    fs,
    path::{Path, PathBuf},
};

use super::super::generated_cache::Unless as _;

pub(super) fn storage(
    buffa_projection_directory: &Path,
    restored: bool,
) -> Result<(), Box<dyn Error>> {
    // The text decoder never encodes or preserves from its view: caller-owned
    // source bytes remain authoritative. Generate the tiny derived projection
    // separately with unknown retention disabled so unrelated native fields
    // consume neither generated closure nor unknown-span storage.
    let buffa_text_out_directory = PathBuf::from(env::var("OUT_DIR")?).join("buffa-text-storage");
    buffa_build::Config::new()
        .files(&[buffa_projection_directory.join("TSWPStorageArchive.proto")])
        .includes(&[buffa_projection_directory])
        .out_dir(&buffa_text_out_directory)
        .include_file("iwa_text_storage_buffa_protos.rs")
        .generate_views(true)
        .lazy_views(true)
        .preserve_unknown_fields(false)
        .generate_json(false)
        .generate_text(false)
        .reflect_mode(buffa_build::ReflectMode::Off)
        .idiomatic_field_names(true)
        .unless(restored)
        .compile()?;

    enforce_text_projection_budget(&buffa_text_out_directory)?;

    // Numbers comment storage needs only the optional text/date/author/UUID
    // facts.  The repeated replies field remains on the strict handwritten
    // source router so no generated input-width vector can be materialized.
    let buffa_comment_storage_out_directory =
        PathBuf::from(env::var("OUT_DIR")?).join("buffa-numbers-comment-storage");
    buffa_build::Config::new()
        .files(&[buffa_projection_directory.join("TSDCommentStorageArchive.proto")])
        .includes(&[buffa_projection_directory])
        .out_dir(&buffa_comment_storage_out_directory)
        .include_file("iwa_comment_storage_buffa_protos.rs")
        .generate_views(true)
        .lazy_views(true)
        .preserve_unknown_fields(false)
        .generate_json(false)
        .generate_text(false)
        .reflect_mode(buffa_build::ReflectMode::Off)
        .idiomatic_field_names(true)
        .unless(restored)
        .compile()?;
    enforce_comment_storage_projection_budget(&buffa_comment_storage_out_directory)?;

    // Annotation authors and the package-owned author storage list share a
    // deliberately small lazy projection. Repeated source fields remain
    // bounded by the handwritten codec; Buffa supplies borrowed nested views
    // and the canonical writer's private ViewEncode surface.
    let buffa_annotation_author_out_directory =
        PathBuf::from(env::var("OUT_DIR")?).join("buffa-annotation-author");
    buffa_build::Config::new()
        .files(&[buffa_projection_directory.join("TSKAnnotationAuthorProjection.proto")])
        .includes(&[buffa_projection_directory])
        .out_dir(&buffa_annotation_author_out_directory)
        .include_file("iwa_annotation_author_buffa_protos.rs")
        .generate_views(true)
        .lazy_views(true)
        .preserve_unknown_fields(false)
        .generate_json(false)
        .generate_text(false)
        .reflect_mode(buffa_build::ReflectMode::Off)
        .idiomatic_field_names(true)
        .unless(restored)
        .compile()?;
    enforce_annotation_author_projection_budget(&buffa_annotation_author_out_directory)?;
    Ok(())
}

pub(super) fn attachments(
    buffa_projection_directory: &Path,
    restored: bool,
) -> Result<(), Box<dyn Error>> {
    // Number attachments share one neutral TSWP payload across Pages,
    // Numbers, and Keynote. Keep the textual envelope and selected scalar
    // values lazy; repeated/unknown source fields remain caller-owned.
    let buffa_number_attachment_out_directory =
        PathBuf::from(env::var("OUT_DIR")?).join("buffa-number-attachment");
    buffa_build::Config::new()
        .files(&[buffa_projection_directory.join("TSWPNumberAttachmentArchive.proto")])
        .includes(&[buffa_projection_directory])
        .out_dir(&buffa_number_attachment_out_directory)
        .include_file("iwa_number_attachment_buffa_protos.rs")
        .generate_views(true)
        .lazy_views(true)
        .preserve_unknown_fields(false)
        .generate_json(false)
        .generate_text(false)
        .reflect_mode(buffa_build::ReflectMode::Off)
        .idiomatic_field_names(true)
        .unless(restored)
        .compile()?;
    enforce_number_attachment_projection_budget(&buffa_number_attachment_out_directory)?;
    Ok(())
}

fn enforce_text_projection_budget(directory: &Path) -> Result<(), Box<dyn Error>> {
    const EXPECTED_FILES: usize = 5;
    const MAX_GENERATED_BYTES: u64 = 32 * 1024;

    let mut files = 0usize;
    let mut bytes = 0u64;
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
    }

    if files != EXPECTED_FILES || bytes > MAX_GENERATED_BYTES {
        return Err(format!(
            "TSWP text projection generated {files} files/{bytes} bytes; expected {EXPECTED_FILES} files and at most {MAX_GENERATED_BYTES} bytes"
        )
        .into());
    }
    Ok(())
}

fn enforce_comment_storage_projection_budget(directory: &Path) -> Result<(), Box<dyn Error>> {
    const EXPECTED_FILES: [&str; 5] = [
        "LitchiIwaCommentStorageProjection.mod.rs",
        "TSDCommentStorageArchive.__lazy_view.rs",
        "TSDCommentStorageArchive.__view.rs",
        "TSDCommentStorageArchive.rs",
        "iwa_comment_storage_buffa_protos.rs",
    ];
    const MAX_GENERATED_BYTES: u64 = 123_300;

    let mut files = Vec::new();
    let mut bytes = 0u64;
    for entry_result in fs::read_dir(directory)? {
        let entry = entry_result?;
        if !entry.file_type()?.is_file() {
            continue;
        }
        files.push(
            entry
                .file_name()
                .to_str()
                .ok_or("generated filename is not UTF-8")?
                .to_owned(),
        );
        bytes = bytes
            .checked_add(entry.metadata()?.len())
            .ok_or("generated byte count overflow")?;
        let generated = fs::read_to_string(entry.path())?;
        if generated.contains("RepeatedView") || generated.contains("LazyRepeatedView") {
            return Err(
                "Numbers comment-storage projection generated repeated lazy storage".into(),
            );
        }
    }
    files.sort_unstable();
    let mut expected = EXPECTED_FILES
        .iter()
        .map(|name| (*name).to_owned())
        .collect::<Vec<_>>();
    expected.sort_unstable();

    if files != expected || bytes > MAX_GENERATED_BYTES {
        return Err(format!(
            "Numbers comment-storage projection generated {} files/{bytes} bytes; expected {} files and at most {MAX_GENERATED_BYTES} bytes",
            files.len(),
            EXPECTED_FILES.len(),
        )
        .into());
    }
    Ok(())
}

fn enforce_annotation_author_projection_budget(directory: &Path) -> Result<(), Box<dyn Error>> {
    const EXPECTED_FILES: [&str; 5] = [
        "LitchiIwaAnnotationAuthorProjection.mod.rs",
        "TSKAnnotationAuthorProjection.__lazy_view.rs",
        "TSKAnnotationAuthorProjection.__view.rs",
        "TSKAnnotationAuthorProjection.rs",
        "iwa_annotation_author_buffa_protos.rs",
    ];
    const MAX_GENERATED_BYTES: u64 = 220_000;

    let mut files = Vec::new();
    let mut bytes = 0u64;
    for entry_result in fs::read_dir(directory)? {
        let entry = entry_result?;
        if !entry.file_type()?.is_file() {
            continue;
        }
        files.push(
            entry
                .file_name()
                .to_str()
                .ok_or("generated filename is not UTF-8")?
                .to_owned(),
        );
        bytes = bytes
            .checked_add(entry.metadata()?.len())
            .ok_or("generated byte count overflow")?;
    }
    files.sort_unstable();
    let mut expected = EXPECTED_FILES
        .iter()
        .map(|name| (*name).to_owned())
        .collect::<Vec<_>>();
    expected.sort_unstable();
    if files != expected || bytes > MAX_GENERATED_BYTES {
        return Err(format!(
            "annotation-author projection generated {files:?}/{bytes} bytes; expected {expected:?} and at most {MAX_GENERATED_BYTES} bytes"
        )
        .into());
    }
    Ok(())
}

fn enforce_number_attachment_projection_budget(directory: &Path) -> Result<(), Box<dyn Error>> {
    const EXPECTED_FILES: usize = 5;
    const MAX_GENERATED_BYTES: u64 = 64 * 1024;
    let mut files = 0usize;
    let mut bytes = 0u64;
    let mut repeated_views = 0usize;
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
        repeated_views = repeated_views
            .checked_add(
                fs::read_to_string(entry.path())?
                    .matches("RepeatedView")
                    .count(),
            )
            .ok_or("generated repeated-view count overflow")?;
    }
    if files != EXPECTED_FILES || bytes > MAX_GENERATED_BYTES || repeated_views != 0 {
        return Err(format!(
            "number-attachment projection generated {files} files/{bytes} bytes/{repeated_views} repeated-view mentions; expected {EXPECTED_FILES} files, at most {MAX_GENERATED_BYTES} bytes, and no repeated views"
        )
        .into());
    }
    Ok(())
}
