use std::{
    env,
    error::Error,
    fs,
    path::{Path, PathBuf},
};

use sha2::{Digest, Sha256};

use super::super::generated_cache::Unless as _;
use super::budget::enforce_exact_buffa_projection_budget;

pub(super) fn generate(
    buffa_projection_directory: &Path,
    restored: bool,
) -> Result<(), Box<dyn Error>> {
    // Pages section pagination is three optional scalar values. Keep all
    // template, name, and fill data outside generated code and decode the
    // selected values through a borrowed lazy view.
    let buffa_pages_section_out_directory =
        PathBuf::from(env::var("OUT_DIR")?).join("buffa-pages-section");
    buffa_build::Config::new()
        .files(&[buffa_projection_directory.join("TPSectionArchive.proto")])
        .includes(&[buffa_projection_directory])
        .out_dir(&buffa_pages_section_out_directory)
        .include_file("iwa_pages_section_buffa_protos.rs")
        .generate_views(true)
        .lazy_views(true)
        .preserve_unknown_fields(false)
        .generate_json(false)
        .generate_text(false)
        .reflect_mode(buffa_build::ReflectMode::Off)
        .idiomatic_field_names(true)
        .unless(restored)
        .compile()?;
    enforce_pages_section_projection_budget(&buffa_pages_section_out_directory)?;

    // Pages section backgrounds need only field 30 and the nested solid-color
    // discriminants/components. Strict handwritten routing remains the raw
    // preservation and publication authority.
    let buffa_pages_section_background_out_directory =
        PathBuf::from(env::var("OUT_DIR")?).join("buffa-pages-section-background");
    buffa_build::Config::new()
        .files(&[buffa_projection_directory.join("TPSectionBackgroundArchive.proto")])
        .includes(&[buffa_projection_directory])
        .out_dir(&buffa_pages_section_background_out_directory)
        .include_file("iwa_pages_section_background_buffa_protos.rs")
        .generate_views(true)
        .lazy_views(true)
        .preserve_unknown_fields(false)
        .generate_json(false)
        .generate_text(false)
        .reflect_mode(buffa_build::ReflectMode::Off)
        .idiomatic_field_names(true)
        .unless(restored)
        .compile()?;
    enforce_pages_section_background_projection_budget(
        &buffa_pages_section_background_out_directory,
    )?;

    // Pages root/body traversal needs only three root references, scalar page
    // layout/document settings, and one streamed section-boundary entry. The
    // enclosing section table stays out of generated code, and strict
    // preflight owns every ingress limit.
    let buffa_pages_body_out_directory =
        PathBuf::from(env::var("OUT_DIR")?).join("buffa-pages-body");
    buffa_build::Config::new()
        .files(&[buffa_projection_directory.join("TPDocumentBodyArchive.proto")])
        .includes(&[buffa_projection_directory])
        .out_dir(&buffa_pages_body_out_directory)
        .include_file("iwa_pages_body_buffa_protos.rs")
        .generate_views(true)
        .lazy_views(true)
        .preserve_unknown_fields(false)
        .generate_json(false)
        .generate_text(false)
        .reflect_mode(buffa_build::ReflectMode::Off)
        .idiomatic_field_names(true)
        .unless(restored)
        .compile()?;
    enforce_pages_body_projection_budget(&buffa_pages_body_out_directory)?;

    // Pages body-table hidden-state discovery needs only the singular scalar
    // envelopes. Repeated hidden-state/extents/state records remain on the
    // handwritten bounded router so an archive cannot turn a lazy view into
    // an input-width allocation. Source bytes stay authoritative for every
    // rewrite.
    let buffa_pages_hidden_state_out_directory =
        PathBuf::from(env::var("OUT_DIR")?).join("buffa-pages-hidden-state");
    buffa_build::Config::new()
        .files(&[buffa_projection_directory.join("TSTPagesHiddenStateProjection.proto")])
        .includes(&[buffa_projection_directory])
        .out_dir(&buffa_pages_hidden_state_out_directory)
        .include_file("iwa_pages_hidden_state_buffa_protos.rs")
        .generate_views(true)
        .lazy_views(true)
        .preserve_unknown_fields(false)
        .generate_json(false)
        .generate_text(false)
        .reflect_mode(buffa_build::ReflectMode::Off)
        .idiomatic_field_names(true)
        .unless(restored)
        .compile()?;
    enforce_pages_hidden_state_projection_budget(&buffa_pages_hidden_state_out_directory)?;

    // Pages media discovery needs only the audio-only discriminator from the
    // shared MovieArchive. Keep the complete media graph and every unrelated
    // field on the caller-owned raw compatibility path.
    let buffa_pages_media_out_directory =
        PathBuf::from(env::var("OUT_DIR")?).join("buffa-pages-media");
    buffa_build::Config::new()
        .files(&[buffa_projection_directory.join("TSDMovieAudioFlagArchive.proto")])
        .includes(&[buffa_projection_directory])
        .out_dir(&buffa_pages_media_out_directory)
        .include_file("iwa_pages_media_buffa_protos.rs")
        .generate_views(true)
        .lazy_views(true)
        .preserve_unknown_fields(false)
        .generate_json(false)
        .generate_text(false)
        .reflect_mode(buffa_build::ReflectMode::Off)
        .idiomatic_field_names(true)
        .unless(restored)
        .compile()?;
    enforce_pages_media_projection_budget(&buffa_pages_media_out_directory)?;

    // Pages movie captions need only the bounded caption-info inheritance
    // chain, its private graph references, and the native kind/text-box
    // scalars. Strict raw routing remains the source-preservation authority.
    let buffa_pages_movie_caption_out_directory =
        PathBuf::from(env::var("OUT_DIR")?).join("buffa-pages-movie-caption");
    buffa_build::Config::new()
        .files(&[buffa_projection_directory.join("TPMovieCaptionArchive.proto")])
        .includes(&[buffa_projection_directory])
        .out_dir(&buffa_pages_movie_caption_out_directory)
        .include_file("iwa_pages_movie_caption_buffa_protos.rs")
        .generate_views(true)
        .lazy_views(true)
        .preserve_unknown_fields(false)
        .generate_json(false)
        .generate_text(false)
        .reflect_mode(buffa_build::ReflectMode::Off)
        .idiomatic_field_names(true)
        .unless(restored)
        .compile()?;
    enforce_pages_movie_caption_projection_budget(&buffa_pages_movie_caption_out_directory)?;

    // Pages footnote references need only the textual-attachment envelope,
    // contained-storage reference, and custom marker. The strict handwritten
    // codec validates these selected fields before forcing this private lazy
    // view; unknown source bytes remain outside generated code.
    let buffa_pages_footnote_out_directory =
        PathBuf::from(env::var("OUT_DIR")?).join("buffa-pages-footnote");
    buffa_build::Config::new()
        .files(&[buffa_projection_directory.join("TSWPFootnoteReferenceAttachmentArchive.proto")])
        .includes(&[buffa_projection_directory])
        .out_dir(&buffa_pages_footnote_out_directory)
        .include_file("iwa_pages_footnote_buffa_protos.rs")
        .generate_views(true)
        .lazy_views(true)
        .preserve_unknown_fields(false)
        .generate_json(false)
        .generate_text(false)
        .reflect_mode(buffa_build::ReflectMode::Off)
        .idiomatic_field_names(true)
        .unless(restored)
        .compile()?;
    enforce_pages_footnote_projection_budget(&buffa_pages_footnote_out_directory)?;

    // Pages footnote markers need only the two scalar fields from one
    // TextualAttachmentArchive. Keep this projection separate from the
    // footnote-reference closure so marker validation cannot materialize
    // references or any unrelated TSWP archive fields.
    let buffa_pages_footnote_marker_out_directory =
        PathBuf::from(env::var("OUT_DIR")?).join("buffa-pages-footnote-marker");
    buffa_build::Config::new()
        .files(&[buffa_projection_directory.join("TSWPTextualAttachmentArchive.proto")])
        .includes(&[buffa_projection_directory])
        .out_dir(&buffa_pages_footnote_marker_out_directory)
        .include_file("iwa_pages_footnote_marker_buffa_protos.rs")
        .generate_views(true)
        .lazy_views(true)
        .preserve_unknown_fields(false)
        .generate_json(false)
        .generate_text(false)
        .reflect_mode(buffa_build::ReflectMode::Off)
        .idiomatic_field_names(true)
        .unless(restored)
        .compile()?;
    enforce_pages_footnote_marker_projection_budget(&buffa_pages_footnote_marker_out_directory)?;
    Ok(())
}

fn enforce_pages_hidden_state_projection_budget(directory: &Path) -> Result<(), Box<dyn Error>> {
    const EXPECTED_FILES: &[&str] = &[
        "LitchiIwaPagesHiddenStateProjection.mod.rs",
        "TSTPagesHiddenStateProjection.__lazy_view.rs",
        "TSTPagesHiddenStateProjection.__view.rs",
        "TSTPagesHiddenStateProjection.rs",
        "iwa_pages_hidden_state_buffa_protos.rs",
    ];

    // Buffa 0.9.2 emits this exact five-file scalar/envelope closure. The
    // repeated hidden-state records remain handwritten, so an exact aggregate
    // digest catches both schema widening and generator drift.
    enforce_exact_buffa_projection_budget(
        directory,
        "Pages hidden-state projection",
        EXPECTED_FILES,
        430_432,
        0,
        0,
        "0b37b70f730c6d4eae37fdbea1ba34831849eea2dca8bcb84ce2fbdbffe1dcf7",
    )
}

fn enforce_pages_section_projection_budget(directory: &Path) -> Result<(), Box<dyn Error>> {
    const EXPECTED_FILES: [&str; 5] = [
        "LitchiIwaProjection.mod.rs",
        "TPSectionArchive.__lazy_view.rs",
        "TPSectionArchive.__view.rs",
        "TPSectionArchive.rs",
        "iwa_pages_section_buffa_protos.rs",
    ];
    // Buffa 0.9.2 emits 133,448 bytes for the retained pagination projection
    // and the reference-aware aggregate projection. Keep a narrow allowance
    // for generator/formatter drift; the digest catches any within-cap drift.
    const MAX_GENERATED_BYTES: u64 = 136 * 1024;
    const EXPECTED_DIGEST: &str =
        "90989c145ff969ef89aa6bb67ec3df54cf144d29d175315960332d01451db315";

    let mut entries = fs::read_dir(directory)?
        .map(|result| result.map(|entry| (entry.file_name(), entry.path(), entry.file_type())))
        .collect::<Result<Vec<_>, _>>()?;
    entries.sort_by(|left, right| left.0.cmp(&right.0));
    let mut names = Vec::new();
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
            .map_err(|_name| "Pages section projection generated a non-UTF-8 filename")?;
        let generated = fs::read(&path)?;
        let text = std::str::from_utf8(&generated)?;
        bytes = bytes
            .checked_add(u64::try_from(generated.len())?)
            .ok_or("Pages section generated-byte count overflow")?;
        repeated_views = repeated_views
            .checked_add(text.matches("RepeatedView").count())
            .ok_or("Pages section repeated-view count overflow")?;
        lazy_repeated_views = lazy_repeated_views
            .checked_add(text.matches("LazyRepeatedView").count())
            .ok_or("Pages section lazy-repeated-view count overflow")?;
        digest.update(generated);
        names.push(name);
    }
    let aggregate_digest = digest
        .finalize()
        .iter()
        .map(|byte| format!("{byte:02x}"))
        .collect::<String>();
    if names.as_slice() != EXPECTED_FILES
        || bytes > MAX_GENERATED_BYTES
        || repeated_views != 0
        || lazy_repeated_views != 0
        || aggregate_digest != EXPECTED_DIGEST
    {
        return Err(format!(
            "Pages section projections generated {names:?}/{bytes} bytes/{repeated_views} RepeatedView mentions/{lazy_repeated_views} LazyRepeatedView mentions/digest {aggregate_digest}; expected {EXPECTED_FILES:?}, at most {MAX_GENERATED_BYTES} bytes, zero repeated views, and digest {EXPECTED_DIGEST}"
        )
        .into());
    }
    Ok(())
}

fn enforce_pages_section_background_projection_budget(
    directory: &Path,
) -> Result<(), Box<dyn Error>> {
    const EXPECTED_FILES: [&str; 5] = [
        "LitchiIwaPagesBackgroundProjection.mod.rs",
        "TPSectionBackgroundArchive.__lazy_view.rs",
        "TPSectionBackgroundArchive.__view.rs",
        "TPSectionBackgroundArchive.rs",
        "iwa_pages_section_background_buffa_protos.rs",
    ];
    const EXPECTED_GENERATED_BYTES: u64 = 100_551;
    const EXPECTED_DIGEST: &str =
        "f93be3968a669cbe75f1637fa32a9b98f334f60891ec658cc27f8596288b2c01";
    let mut entries = fs::read_dir(directory)?
        .map(|result| result.map(|entry| (entry.file_name(), entry.path(), entry.file_type())))
        .collect::<Result<Vec<_>, _>>()?;
    entries.sort_by(|left, right| left.0.cmp(&right.0));
    let mut names = Vec::new();
    let mut bytes = 0u64;
    let mut repeated = 0usize;
    let mut lazy_repeated = 0usize;
    let mut digest = Sha256::new();
    for (file_name, path, file_type_result) in entries {
        if !file_type_result?.is_file() {
            continue;
        }
        let name = file_name
            .into_string()
            .map_err(|_name| "Pages background projection generated a non-UTF-8 filename")?;
        let generated = fs::read(&path)?;
        let text = std::str::from_utf8(&generated)?;
        bytes = bytes
            .checked_add(u64::try_from(generated.len())?)
            .ok_or("Pages background generated-byte overflow")?;
        repeated = repeated
            .checked_add(text.matches("RepeatedView").count())
            .ok_or("Pages background repeated-view count overflow")?;
        lazy_repeated = lazy_repeated
            .checked_add(text.matches("LazyRepeatedView").count())
            .ok_or("Pages background lazy-repeated-view count overflow")?;
        digest.update(generated);
        names.push(name);
    }
    let aggregate_digest = digest
        .finalize()
        .iter()
        .map(|byte| format!("{byte:02x}"))
        .collect::<String>();
    if names.as_slice() != EXPECTED_FILES
        || bytes != EXPECTED_GENERATED_BYTES
        || repeated != 0
        || lazy_repeated != 0
        || aggregate_digest != EXPECTED_DIGEST
    {
        return Err(format!(
            "Pages section-background projection generated {names:?}/{bytes} bytes/{repeated} RepeatedView mentions/{lazy_repeated} LazyRepeatedView mentions/digest {aggregate_digest}; expected {EXPECTED_FILES:?}, exactly {EXPECTED_GENERATED_BYTES} bytes, zero repeated views, and digest {EXPECTED_DIGEST}"
        )
        .into());
    }
    Ok(())
}

fn enforce_pages_body_projection_budget(directory: &Path) -> Result<(), Box<dyn Error>> {
    const EXPECTED_FILES: usize = 5;
    // Buffa 0.9.2 emits 176,074 bytes for body/settings references, the
    // streamed section-boundary entry, and selected scalar settings/layout.
    // Leave only a small generator/formatter allowance so another schema
    // closure cannot enter this focused projection unnoticed.
    const MAX_GENERATED_BYTES: u64 = 176 * 1024;

    let mut files = 0usize;
    let mut bytes = 0u64;
    let mut generated_repeated_view_mentions = 0usize;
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
        generated_repeated_view_mentions = generated_repeated_view_mentions
            .checked_add(
                fs::read_to_string(entry.path())?
                    .matches("RepeatedView")
                    .count(),
            )
            .ok_or("generated repeated-view mention count overflow")?;
    }

    if files != EXPECTED_FILES
        || bytes > MAX_GENERATED_BYTES
        || generated_repeated_view_mentions != 0
    {
        return Err(format!(
            "Pages body/layout/settings projection generated {files} files/{bytes} bytes/{generated_repeated_view_mentions} RepeatedView mentions; expected {EXPECTED_FILES} files, at most {MAX_GENERATED_BYTES} bytes, and no repeated views"
        )
        .into());
    }
    Ok(())
}

fn enforce_pages_media_projection_budget(directory: &Path) -> Result<(), Box<dyn Error>> {
    const EXPECTED_FILES: usize = 5;
    // The selected media discriminator is one scalar with no generated
    // repeated closure. Keep a finite ceiling on generated output width.
    const MAX_GENERATED_BYTES: u64 = 64 * 1024;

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
            .ok_or("Pages media generated file count overflow")?;
        bytes = bytes
            .checked_add(entry.metadata()?.len())
            .ok_or("Pages media generated byte count overflow")?;
        let generated = fs::read_to_string(entry.path())?;
        repeated_views = repeated_views
            .checked_add(generated.matches("RepeatedView").count())
            .ok_or("Pages media repeated-view count overflow")?;
        lazy_repeated_views = lazy_repeated_views
            .checked_add(generated.matches("LazyRepeatedView").count())
            .ok_or("Pages media lazy-repeated-view count overflow")?;
    }

    if files != EXPECTED_FILES
        || bytes > MAX_GENERATED_BYTES
        || repeated_views != 0
        || lazy_repeated_views != 0
    {
        return Err(format!(
            "Pages media projection generated {files} files/{bytes} bytes/{repeated_views} RepeatedView mentions/{lazy_repeated_views} LazyRepeatedView mentions; expected {EXPECTED_FILES} files, at most {MAX_GENERATED_BYTES} bytes, and no repeated views"
        )
        .into());
    }
    Ok(())
}

fn enforce_pages_movie_caption_projection_budget(directory: &Path) -> Result<(), Box<dyn Error>> {
    const EXPECTED_FILES: usize = 5;
    // The caption-info inheritance chain is intentionally narrow and has no
    // repeated native fields. Keep a finite ceiling on generated closure
    // width so a future schema edit cannot silently widen this seam.
    const MAX_GENERATED_BYTES: u64 = 176 * 1024;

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
            .ok_or("Pages movie-caption generated file count overflow")?;
        bytes = bytes
            .checked_add(entry.metadata()?.len())
            .ok_or("Pages movie-caption generated byte count overflow")?;
        let generated = fs::read_to_string(entry.path())?;
        repeated_views = repeated_views
            .checked_add(generated.matches("RepeatedView").count())
            .ok_or("Pages movie-caption repeated-view count overflow")?;
        lazy_repeated_views = lazy_repeated_views
            .checked_add(generated.matches("LazyRepeatedView").count())
            .ok_or("Pages movie-caption lazy-repeated-view count overflow")?;
    }

    if files != EXPECTED_FILES
        || bytes > MAX_GENERATED_BYTES
        || repeated_views != 0
        || lazy_repeated_views != 0
    {
        return Err(format!(
            "Pages movie-caption projection generated {files} files/{bytes} bytes/{repeated_views} RepeatedView mentions/{lazy_repeated_views} LazyRepeatedView mentions; expected {EXPECTED_FILES} files, at most {MAX_GENERATED_BYTES} bytes, and no repeated views"
        )
        .into());
    }
    Ok(())
}

fn enforce_pages_footnote_projection_budget(directory: &Path) -> Result<(), Box<dyn Error>> {
    const EXPECTED_FILES: usize = 5;
    // The attachment envelope plus one Reference closure is intentionally
    // kept below this ceiling; a repeated native table must not enter this
    // private projection by accident.
    const MAX_GENERATED_BYTES: u64 = 128 * 1024;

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
            .ok_or("Pages footnote generated file count overflow")?;
        bytes = bytes
            .checked_add(entry.metadata()?.len())
            .ok_or("Pages footnote generated byte count overflow")?;
        let generated = fs::read_to_string(entry.path())?;
        repeated_views = repeated_views
            .checked_add(generated.matches("RepeatedView").count())
            .ok_or("Pages footnote repeated-view count overflow")?;
        lazy_repeated_views = lazy_repeated_views
            .checked_add(generated.matches("LazyRepeatedView").count())
            .ok_or("Pages footnote lazy-repeated-view count overflow")?;
    }

    if files != EXPECTED_FILES
        || bytes > MAX_GENERATED_BYTES
        || repeated_views != 0
        || lazy_repeated_views != 0
    {
        return Err(format!(
            "Pages footnote projection generated {files} files/{bytes} bytes/{repeated_views} RepeatedView mentions/{lazy_repeated_views} LazyRepeatedView mentions; expected {EXPECTED_FILES} files, at most {MAX_GENERATED_BYTES} bytes, and no repeated views"
        )
        .into());
    }
    Ok(())
}

fn enforce_pages_footnote_marker_projection_budget(directory: &Path) -> Result<(), Box<dyn Error>> {
    const EXPECTED_FILES: usize = 5;
    // A marker has only two scalar fields. Keep a finite ceiling on the
    // generated closure so a future projection edit cannot silently import
    // the wider footnote-reference graph.
    const MAX_GENERATED_BYTES: u64 = 64 * 1024;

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
            .ok_or("Pages footnote-marker generated file count overflow")?;
        bytes = bytes
            .checked_add(entry.metadata()?.len())
            .ok_or("Pages footnote-marker generated byte count overflow")?;
        let generated = fs::read_to_string(entry.path())?;
        repeated_views = repeated_views
            .checked_add(generated.matches("RepeatedView").count())
            .ok_or("Pages footnote-marker repeated-view count overflow")?;
        lazy_repeated_views = lazy_repeated_views
            .checked_add(generated.matches("LazyRepeatedView").count())
            .ok_or("Pages footnote-marker lazy-repeated-view count overflow")?;
    }

    if files != EXPECTED_FILES
        || bytes > MAX_GENERATED_BYTES
        || repeated_views != 0
        || lazy_repeated_views != 0
    {
        return Err(format!(
            "Pages footnote-marker projection generated {files} files/{bytes} bytes/{repeated_views} RepeatedView mentions/{lazy_repeated_views} LazyRepeatedView mentions; expected {EXPECTED_FILES} files, at most {MAX_GENERATED_BYTES} bytes, and no repeated views"
        )
        .into());
    }
    Ok(())
}
