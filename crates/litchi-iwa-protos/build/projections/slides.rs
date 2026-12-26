use std::{
    env,
    error::Error,
    fs,
    path::{Path, PathBuf},
};

use sha2::{Digest, Sha256};

use super::super::generated_cache::Unless as _;
use super::budget::enforce_table_cell_exact_budget;

pub(super) fn document(
    buffa_projection_directory: &Path,
    restored: bool,
) -> Result<(), Box<dyn Error>> {
    // Keynote consumes only the show reference from its root document. Keep
    // the TSA/TSK base archive opaque so opening a presentation cannot
    // materialize unrelated generated metadata through this projection.
    let buffa_keynote_document_out_directory =
        PathBuf::from(env::var("OUT_DIR")?).join("buffa-keynote-document");
    buffa_build::Config::new()
        .files(&[buffa_projection_directory.join("KNDocumentArchive.proto")])
        .includes(&[buffa_projection_directory])
        .out_dir(&buffa_keynote_document_out_directory)
        .include_file("iwa_keynote_document_buffa_protos.rs")
        .generate_views(true)
        .lazy_views(true)
        .preserve_unknown_fields(false)
        .generate_json(false)
        .generate_text(false)
        .reflect_mode(buffa_build::ReflectMode::Off)
        .idiomatic_field_names(true)
        .unless(restored)
        .compile()?;
    enforce_keynote_document_projection_budget(&buffa_keynote_document_out_directory)?;
    Ok(())
}

pub(super) fn presentation(
    buffa_projection_directory: &Path,
    restored: bool,
) -> Result<(), Box<dyn Error>> {
    // The shared theme owner keeps all repeated preset and extension bytes on
    // its strict source-preserving path.  Buffa only supplies borrowed views
    // for the wrapper/base envelope and the optional theme identifier.
    let buffa_theme_archive_out_directory =
        PathBuf::from(env::var("OUT_DIR")?).join("buffa-theme-archive");
    buffa_build::Config::new()
        .files(&[buffa_projection_directory.join("TSSThemeArchiveProjection.proto")])
        .includes(&[buffa_projection_directory])
        .out_dir(&buffa_theme_archive_out_directory)
        .include_file("iwa_theme_archive_buffa_protos.rs")
        .generate_views(true)
        .lazy_views(true)
        .preserve_unknown_fields(false)
        .generate_json(false)
        .generate_text(false)
        .reflect_mode(buffa_build::ReflectMode::Off)
        .idiomatic_field_names(true)
        .unless(restored)
        .compile()?;
    enforce_theme_archive_projection_budget(&buffa_theme_archive_out_directory)?;

    // Keynote's show reader projects only scalar settings, required direct
    // references, and presentation size. The repeated slide tree is routed by
    // a bounded handwritten iterator so generated code never owns an
    // input-width reference vector.
    let buffa_keynote_show_out_directory =
        PathBuf::from(env::var("OUT_DIR")?).join("buffa-keynote-show");
    buffa_build::Config::new()
        .files(&[buffa_projection_directory.join("KNShowArchive.proto")])
        .includes(&[buffa_projection_directory])
        .out_dir(&buffa_keynote_show_out_directory)
        .include_file("iwa_keynote_show_buffa_protos.rs")
        .generate_views(true)
        .lazy_views(true)
        .preserve_unknown_fields(false)
        .generate_json(false)
        .generate_text(false)
        .reflect_mode(buffa_build::ReflectMode::Off)
        .idiomatic_field_names(true)
        .unless(restored)
        .compile()?;
    enforce_keynote_show_projection_budget(&buffa_keynote_show_out_directory)?;

    // The outer Keynote theme keeps the required shared TSS payload opaque
    // and streams template references by hand. Buffa projects only singular
    // UUID/default/live-video fields, so no generated input-width vectors
    // cross this boundary.
    let buffa_keynote_theme_out_directory =
        PathBuf::from(env::var("OUT_DIR")?).join("buffa-keynote-theme");
    buffa_build::Config::new()
        .files(&[buffa_projection_directory.join("KNThemeArchiveProjection.proto")])
        .includes(&[buffa_projection_directory])
        .out_dir(&buffa_keynote_theme_out_directory)
        .include_file("iwa_keynote_theme_buffa_protos.rs")
        .generate_views(true)
        .lazy_views(true)
        .preserve_unknown_fields(false)
        .generate_json(false)
        .generate_text(false)
        .reflect_mode(buffa_build::ReflectMode::Off)
        .idiomatic_field_names(true)
        .unless(restored)
        .compile()?;
    enforce_keynote_theme_projection_budget(&buffa_keynote_theme_out_directory)?;

    // A semantic Keynote title/body edge ends at one placeholder's owned text
    // storage through three required inheritance envelopes. Generate only
    // that singular chain; source records remain the preservation authority.
    let buffa_keynote_placeholder_text_out_directory =
        PathBuf::from(env::var("OUT_DIR")?).join("buffa-keynote-placeholder-text");
    buffa_build::Config::new()
        .files(&[buffa_projection_directory.join("KNPlaceholderTextOwnerArchive.proto")])
        .includes(&[buffa_projection_directory])
        .out_dir(&buffa_keynote_placeholder_text_out_directory)
        .include_file("iwa_keynote_placeholder_text_buffa_protos.rs")
        .generate_views(true)
        .lazy_views(true)
        .preserve_unknown_fields(false)
        .generate_json(false)
        .generate_text(false)
        .reflect_mode(buffa_build::ReflectMode::Off)
        .idiomatic_field_names(true)
        .unless(restored)
        .compile()?;
    enforce_keynote_placeholder_text_projection_budget(
        &buffa_keynote_placeholder_text_out_directory,
    )?;

    // Focused semantic slide ownership needs the note/title/body edges, the
    // slide's scalar selector fields, and the required transition envelope.
    // Unknown content remains byte-authoritative in caller-owned IWA.
    let buffa_keynote_speaker_notes_out_directory =
        PathBuf::from(env::var("OUT_DIR")?).join("buffa-keynote-speaker-notes");
    buffa_build::Config::new()
        .files(&[buffa_projection_directory.join("KNSpeakerNotesArchive.proto")])
        .includes(&[buffa_projection_directory])
        .out_dir(&buffa_keynote_speaker_notes_out_directory)
        .include_file("iwa_keynote_speaker_notes_buffa_protos.rs")
        .generate_views(true)
        .lazy_views(true)
        .preserve_unknown_fields(false)
        .generate_json(false)
        .generate_text(false)
        .reflect_mode(buffa_build::ReflectMode::Off)
        .idiomatic_field_names(true)
        .unless(restored)
        .compile()?;
    enforce_keynote_speaker_notes_projection_budget(&buffa_keynote_speaker_notes_out_directory)?;

    // Read-only table discovery needs only the slide envelope and the two
    // repeated drawable-reference lists.  Buffa records those nested
    // elements as lazy byte ranges; the focused codec forces each selected
    // reference only after its strict aggregate preflight has completed.
    let buffa_keynote_slide_drawables_out_directory =
        PathBuf::from(env::var("OUT_DIR")?).join("buffa-keynote-slide-drawables");
    buffa_build::Config::new()
        .files(&[buffa_projection_directory.join("KNSlideDrawableOrderArchive.proto")])
        .includes(&[buffa_projection_directory])
        .out_dir(&buffa_keynote_slide_drawables_out_directory)
        .include_file("iwa_keynote_slide_drawables_buffa_protos.rs")
        .generate_views(true)
        .lazy_views(true)
        .preserve_unknown_fields(false)
        .generate_json(false)
        .generate_text(false)
        .reflect_mode(buffa_build::ReflectMode::Off)
        .idiomatic_field_names(true)
        .unless(restored)
        .compile()?;
    enforce_keynote_slide_drawables_projection_budget(
        &buffa_keynote_slide_drawables_out_directory,
    )?;

    // Slide numbers need one visibility bit plus a small scalar storage and
    // textual-attachment chain.  The repeated attachment table is raw bytes
    // here and receives one bounded handwritten strict pass in the codec.
    let buffa_keynote_slide_number_out_directory =
        PathBuf::from(env::var("OUT_DIR")?).join("buffa-keynote-slide-number");
    buffa_build::Config::new()
        .files(&[buffa_projection_directory.join("KNSlideNumberArchive.proto")])
        .includes(&[buffa_projection_directory])
        .out_dir(&buffa_keynote_slide_number_out_directory)
        .include_file("iwa_keynote_slide_number_buffa_protos.rs")
        .generate_views(true)
        .lazy_views(true)
        .preserve_unknown_fields(false)
        .generate_json(false)
        .generate_text(false)
        .reflect_mode(buffa_build::ReflectMode::Off)
        .idiomatic_field_names(true)
        .unless(restored)
        .compile()?;
    enforce_keynote_slide_number_projection_budget(&buffa_keynote_slide_number_out_directory)?;

    let buffa_keynote_soundtrack_settings_out_directory =
        PathBuf::from(env::var("OUT_DIR")?).join("buffa-keynote-soundtrack-settings");
    buffa_build::Config::new()
        .files(&[buffa_projection_directory.join("KNSoundtrackSettingsArchive.proto")])
        .includes(&[buffa_projection_directory])
        .out_dir(&buffa_keynote_soundtrack_settings_out_directory)
        .include_file("iwa_keynote_soundtrack_settings_buffa_protos.rs")
        .generate_views(true)
        .lazy_views(true)
        .preserve_unknown_fields(false)
        .generate_json(false)
        .generate_text(false)
        .reflect_mode(buffa_build::ReflectMode::Off)
        .idiomatic_field_names(true)
        .unless(restored)
        .compile()?;
    enforce_keynote_soundtrack_settings_projection_budget(
        &buffa_keynote_soundtrack_settings_out_directory,
    )?;

    // Keynote slide transitions use only a small nested scalar path.  The
    // source archive remains authoritative for preservation; Buffa supplies a
    // borrowed semantic cross-check after strict wire preflight.
    let buffa_keynote_slide_transition_out_directory =
        PathBuf::from(env::var("OUT_DIR")?).join("buffa-keynote-slide-transition");
    buffa_build::Config::new()
        .files(&[buffa_projection_directory.join("KNSlideTransitionArchive.proto")])
        .includes(&[buffa_projection_directory])
        .out_dir(&buffa_keynote_slide_transition_out_directory)
        .include_file("iwa_keynote_slide_transition_buffa_protos.rs")
        .generate_views(true)
        .lazy_views(true)
        .preserve_unknown_fields(false)
        .generate_json(false)
        .generate_text(false)
        .reflect_mode(buffa_build::ReflectMode::Off)
        .idiomatic_field_names(true)
        .unless(restored)
        .compile()?;
    enforce_keynote_slide_transition_projection_budget(
        &buffa_keynote_slide_transition_out_directory,
    )?;

    // Keynote slide backgrounds retain the complete FillArchive source.  The
    // private projection only forces the singular RGB color branch; gradient
    // and image payloads remain borrowed opaque bytes and are checked by the
    // handwritten schema validator.
    let buffa_keynote_slide_background_out_directory =
        PathBuf::from(env::var("OUT_DIR")?).join("buffa-keynote-slide-background");
    buffa_build::Config::new()
        .files(&[buffa_projection_directory.join("KNSlideBackgroundArchive.proto")])
        .includes(&[buffa_projection_directory])
        .out_dir(&buffa_keynote_slide_background_out_directory)
        .include_file("iwa_keynote_slide_background_buffa_protos.rs")
        .generate_views(true)
        .lazy_views(true)
        .preserve_unknown_fields(false)
        .generate_json(false)
        .generate_text(false)
        .reflect_mode(buffa_build::ReflectMode::Off)
        .idiomatic_field_names(true)
        .unless(restored)
        .compile()?;
    enforce_keynote_slide_background_projection_budget(
        &buffa_keynote_slide_background_out_directory,
    )?;
    Ok(())
}

fn enforce_keynote_theme_projection_budget(directory: &Path) -> Result<(), Box<dyn Error>> {
    const EXPECTED_FILES: usize = 5;
    const MAX_GENERATED_BYTES: u64 = 128 * 1024;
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
            .ok_or("theme generated file count overflow")?;
        bytes = bytes
            .checked_add(entry.metadata()?.len())
            .ok_or("theme generated byte count overflow")?;
        let generated = fs::read_to_string(entry.path())?;
        repeated = repeated
            .checked_add(generated.matches("RepeatedView").count())
            .ok_or("theme generated repeated-view count overflow")?;
        lazy_repeated = lazy_repeated
            .checked_add(generated.matches("LazyRepeatedView").count())
            .ok_or("theme generated lazy-repeated-view count overflow")?;
    }
    if files != EXPECTED_FILES || bytes > MAX_GENERATED_BYTES || repeated != 0 || lazy_repeated != 0
    {
        return Err(format!(
            "Keynote theme projection generated {files} files/{bytes} bytes/{repeated} RepeatedView mentions/{lazy_repeated} LazyRepeatedView mentions; expected {EXPECTED_FILES} files, at most {MAX_GENERATED_BYTES} bytes, and no repeated views"
        )
        .into());
    }
    Ok(())
}

fn enforce_keynote_document_projection_budget(directory: &Path) -> Result<(), Box<dyn Error>> {
    const EXPECTED_FILES: usize = 5;
    // Buffa 0.9.2 emits 59,240 bytes for the singular show-reference path.
    // Keep the allowance narrow so an unreviewed closure cannot enter the
    // root projection.
    const MAX_GENERATED_BYTES: u64 = 60 * 1024;

    let mut files = 0usize;
    let mut bytes = 0u64;
    let mut generated_repeated_views = 0usize;
    let mut generated_lazy_repeated_views = 0usize;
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
        generated_repeated_views = generated_repeated_views
            .checked_add(generated.matches("RepeatedView").count())
            .ok_or("generated repeated-view count overflow")?;
        generated_lazy_repeated_views = generated_lazy_repeated_views
            .checked_add(generated.matches("LazyRepeatedView").count())
            .ok_or("generated lazy-repeated-view count overflow")?;
    }

    if files != EXPECTED_FILES
        || bytes > MAX_GENERATED_BYTES
        || generated_repeated_views != 0
        || generated_lazy_repeated_views != 0
    {
        return Err(format!(
            "Keynote document projection generated {files} files/{bytes} bytes/{generated_repeated_views} RepeatedView mentions/{generated_lazy_repeated_views} LazyRepeatedView mentions; expected {EXPECTED_FILES} files, at most {MAX_GENERATED_BYTES} bytes, and no repeated views"
        )
        .into());
    }
    Ok(())
}

fn enforce_theme_archive_projection_budget(directory: &Path) -> Result<(), Box<dyn Error>> {
    // The theme sidecar intentionally has no repeated generated view.  The
    // strict codec owns the input-width preset lists and all extension/raw
    // spans, so this check prevents an accidental schema widening from
    // changing the allocation profile of the owner.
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
            .ok_or("theme projection generated file-count overflow")?;
        bytes = bytes
            .checked_add(entry.metadata()?.len())
            .ok_or("theme projection generated-byte count overflow")?;
        let generated = fs::read_to_string(entry.path())?;
        repeated = repeated
            .checked_add(generated.matches("RepeatedView").count())
            .ok_or("theme projection generated repeated-view count overflow")?;
        lazy_repeated = lazy_repeated
            .checked_add(generated.matches("LazyRepeatedView").count())
            .ok_or("theme projection generated lazy-repeated-view count overflow")?;
    }
    if files != EXPECTED_FILES || bytes > MAX_GENERATED_BYTES || repeated != 0 || lazy_repeated != 0
    {
        return Err(format!(
            "theme archive projection generated {files} files/{bytes} bytes/{repeated} RepeatedView mentions/{lazy_repeated} LazyRepeatedView mentions; expected {EXPECTED_FILES} files, at most {MAX_GENERATED_BYTES} bytes, and no repeated views"
        )
        .into());
    }
    Ok(())
}

fn enforce_keynote_show_projection_budget(directory: &Path) -> Result<(), Box<dyn Error>> {
    const EXPECTED_FILES: usize = 5;
    // The current Buffa 0.9.2 output is 140,049 bytes. Keep only a small
    // formatter/codegen patch allowance so an accidental schema expansion
    // fails at build time.
    const MAX_GENERATED_BYTES: u64 = 140 * 1024;

    let mut files = 0usize;
    let mut bytes = 0u64;
    let mut generated_repeated_views = 0usize;
    let mut generated_lazy_repeated_views = 0usize;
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
        generated_repeated_views = generated_repeated_views
            .checked_add(generated.matches("RepeatedView").count())
            .ok_or("generated repeated-view count overflow")?;
        generated_lazy_repeated_views = generated_lazy_repeated_views
            .checked_add(generated.matches("LazyRepeatedView").count())
            .ok_or("generated lazy-repeated-view count overflow")?;
    }

    if files != EXPECTED_FILES
        || bytes > MAX_GENERATED_BYTES
        || generated_repeated_views != 0
        || generated_lazy_repeated_views != 0
    {
        return Err(format!(
            "Keynote show projection generated {files} files/{bytes} bytes/{generated_repeated_views} RepeatedView mentions/{generated_lazy_repeated_views} LazyRepeatedView mentions; expected {EXPECTED_FILES} files, at most {MAX_GENERATED_BYTES} bytes, and no repeated views"
        )
        .into());
    }
    Ok(())
}

fn enforce_keynote_placeholder_text_projection_budget(
    directory: &Path,
) -> Result<(), Box<dyn Error>> {
    const EXPECTED_FILES: usize = 5;
    // Five singular shells keep codegen compact while leaving formatter and
    // generator-version headroom. No input-width storage is generated.
    const MAX_GENERATED_BYTES: u64 = 144 * 1024;

    let mut files = 0usize;
    let mut bytes = 0u64;
    let mut generated_repeated_views = 0usize;
    let mut generated_lazy_repeated_views = 0usize;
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
        generated_repeated_views = generated_repeated_views
            .checked_add(generated.matches("RepeatedView").count())
            .ok_or("generated repeated-view count overflow")?;
        generated_lazy_repeated_views = generated_lazy_repeated_views
            .checked_add(generated.matches("LazyRepeatedView").count())
            .ok_or("generated lazy-repeated-view count overflow")?;
    }

    if files != EXPECTED_FILES
        || bytes > MAX_GENERATED_BYTES
        || generated_repeated_views != 0
        || generated_lazy_repeated_views != 0
    {
        return Err(format!(
            "Keynote placeholder-text projection generated {files} files/{bytes} bytes/{generated_repeated_views} RepeatedView mentions/{generated_lazy_repeated_views} LazyRepeatedView mentions; expected {EXPECTED_FILES} files, at most {MAX_GENERATED_BYTES} bytes, and no repeated views"
        )
        .into());
    }
    Ok(())
}

fn enforce_keynote_speaker_notes_projection_budget(directory: &Path) -> Result<(), Box<dyn Error>> {
    const EXPECTED_FILES: usize = 5;
    // Buffa 0.9.2 emits 169,750 bytes with the semantic placeholder refs. The
    // 168-KiB ceiling leaves modest codegen/formatter headroom.
    const MAX_GENERATED_BYTES: u64 = 168 * 1024;

    let mut files = 0usize;
    let mut bytes = 0u64;
    let mut generated_repeated_views = 0usize;
    let mut generated_lazy_repeated_views = 0usize;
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
        generated_repeated_views = generated_repeated_views
            .checked_add(generated.matches("RepeatedView").count())
            .ok_or("generated repeated-view count overflow")?;
        generated_lazy_repeated_views = generated_lazy_repeated_views
            .checked_add(generated.matches("LazyRepeatedView").count())
            .ok_or("generated lazy-repeated-view count overflow")?;
    }

    if files != EXPECTED_FILES
        || bytes > MAX_GENERATED_BYTES
        || generated_repeated_views != 0
        || generated_lazy_repeated_views != 0
    {
        return Err(format!(
            "Keynote speaker-notes projection generated {files} files/{bytes} bytes/{generated_repeated_views} RepeatedView mentions/{generated_lazy_repeated_views} LazyRepeatedView mentions; expected {EXPECTED_FILES} files, at most {MAX_GENERATED_BYTES} bytes, and no repeated views"
        )
        .into());
    }
    Ok(())
}

fn enforce_keynote_slide_drawables_projection_budget(
    directory: &Path,
) -> Result<(), Box<dyn Error>> {
    const EXPECTED_FILES: usize = 5;
    // The repeated references are deliberately generated as lazy byte-range
    // views. Keep a narrow cap around the reviewed five-file closure so a
    // future schema expansion cannot silently reintroduce eager storage.
    const MAX_GENERATED_BYTES: u64 = 224 * 1024;

    let mut files = 0usize;
    let mut bytes = 0u64;
    let mut lazy_repeated_views = 0usize;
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
        lazy_repeated_views = lazy_repeated_views
            .checked_add(
                fs::read_to_string(entry.path())?
                    .matches("LazyRepeatedView")
                    .count(),
            )
            .ok_or("generated lazy-repeated-view count overflow")?;
    }

    if files != EXPECTED_FILES || bytes > MAX_GENERATED_BYTES || lazy_repeated_views < 2 {
        return Err(format!(
            "Keynote slide-drawable projection generated {files} files/{bytes} bytes/{lazy_repeated_views} LazyRepeatedView mentions; expected {EXPECTED_FILES} files, at most {MAX_GENERATED_BYTES} bytes, and both repeated fields lazy"
        )
        .into());
    }
    Ok(())
}

fn enforce_keynote_slide_number_projection_budget(directory: &Path) -> Result<(), Box<dyn Error>> {
    const EXPECTED_FILES: usize = 5;
    // Measured after the first deterministic generation; the small cushion
    // detects accidental closure growth while permitting codegen metadata.
    // Buffa 0.9.2 deterministically emits 113,235 bytes for this five-file
    // closure. The 116-KiB cap preserves a narrow 5.4-KiB ratchet margin.
    const MAX_GENERATED_BYTES: u64 = 116 * 1024;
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
            .ok_or("generated lazy repeated-view count overflow")?;
    }
    if files != EXPECTED_FILES || bytes > MAX_GENERATED_BYTES || repeated != 0 || lazy_repeated != 0
    {
        return Err(format!("Keynote slide-number projection generated {files} files/{bytes} bytes/{repeated} RepeatedView mentions/{lazy_repeated} LazyRepeatedView mentions; expected {EXPECTED_FILES} files, at most {MAX_GENERATED_BYTES} bytes, and no repeated views").into());
    }
    Ok(())
}

fn enforce_keynote_soundtrack_settings_projection_budget(
    directory: &Path,
) -> Result<(), Box<dyn Error>> {
    const EXPECTED_FILES: &[&str] = &[
        "KNSoundtrackSettingsArchive.__lazy_view.rs",
        "KNSoundtrackSettingsArchive.__view.rs",
        "KNSoundtrackSettingsArchive.rs",
        "LitchiIwaProjection.mod.rs",
        "iwa_keynote_soundtrack_settings_buffa_protos.rs",
    ];
    enforce_table_cell_exact_budget(
        directory,
        "Keynote soundtrack-settings",
        EXPECTED_FILES,
        28_015,
        "11caab15dc0c14f5e2018092f13ca9e91e69e1153ae7ec031eee5c7c8205e47c",
    )
}

fn enforce_keynote_slide_transition_projection_budget(
    directory: &Path,
) -> Result<(), Box<dyn Error>> {
    const EXPECTED_FILES: usize = 5;
    // Buffa 0.9.2 emits 209,620 bytes for the five scalar-only message
    // shells. Leave a small codegen/formatter allowance without permitting a
    // second schema closure to slip in unnoticed.
    const MAX_GENERATED_BYTES: u64 = 224 * 1024;

    let mut files = 0usize;
    let mut bytes = 0u64;
    let mut generated_repeated_views = 0usize;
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
        generated_repeated_views = generated_repeated_views
            .checked_add(
                fs::read_to_string(entry.path())?
                    .matches("LazyRepeatedView")
                    .count(),
            )
            .ok_or("generated repeated-view count overflow")?;
    }

    if files != EXPECTED_FILES || bytes > MAX_GENERATED_BYTES || generated_repeated_views != 0 {
        return Err(format!(
            "Keynote slide-transition projection generated {files} files/{bytes} bytes/{generated_repeated_views} LazyRepeatedView mentions; expected {EXPECTED_FILES} files, at most {MAX_GENERATED_BYTES} bytes, and no repeated views"
        )
        .into());
    }
    Ok(())
}

fn enforce_keynote_slide_background_projection_budget(
    directory: &Path,
) -> Result<(), Box<dyn Error>> {
    const EXPECTED_FILES: [&str; 5] = [
        "KNSlideBackgroundArchive.__lazy_view.rs",
        "KNSlideBackgroundArchive.__view.rs",
        "KNSlideBackgroundArchive.rs",
        "LitchiIwaKeynoteBackgroundProjection.mod.rs",
        "iwa_keynote_slide_background_buffa_protos.rs",
    ];
    const MAX_GENERATED_BYTES: u64 = 160 * 1024;

    let mut entries = fs::read_dir(directory)?
        .map(|result| result.map(|entry| (entry.file_name(), entry.path(), entry.file_type())))
        .collect::<Result<Vec<_>, _>>()?;
    entries.sort_by(|left, right| left.0.cmp(&right.0));
    let mut names = Vec::new();
    let mut bytes = 0u64;
    let mut repeated_views = 0usize;
    let mut digest = Sha256::new();
    for (file_name, path, file_type_result) in entries {
        if !file_type_result?.is_file() {
            continue;
        }
        let name = file_name.into_string().map_err(
            |_name| "Keynote slide-background projection generated a non-UTF-8 filename",
        )?;
        let generated = fs::read(&path)?;
        let text = std::str::from_utf8(&generated)?;
        bytes = bytes
            .checked_add(u64::try_from(generated.len())?)
            .ok_or("Keynote slide-background generated-byte count overflow")?;
        repeated_views = repeated_views
            .checked_add(text.matches("RepeatedView").count())
            .ok_or("Keynote slide-background repeated-view count overflow")?;
        digest.update(generated);
        names.push(name);
    }
    let aggregate_digest = digest
        .finalize()
        .iter()
        .map(|byte| format!("{byte:02x}"))
        .collect::<String>();
    const EXPECTED_DIGEST: &str =
        "5f2f8acc91c555c3f82eb9af389b842632ebd3a88cc7304284be3c83e5e152e2";
    if names.as_slice() != EXPECTED_FILES
        || bytes > MAX_GENERATED_BYTES
        || repeated_views != 0
        || aggregate_digest != EXPECTED_DIGEST
    {
        return Err(format!(
            "Keynote slide-background projection generated {names:?}/{bytes} bytes/{repeated_views} RepeatedView mentions/digest {aggregate_digest}; expected {EXPECTED_FILES:?}, at most {MAX_GENERATED_BYTES} bytes, zero repeated views, and digest {EXPECTED_DIGEST}"
        )
        .into());
    }
    Ok(())
}
