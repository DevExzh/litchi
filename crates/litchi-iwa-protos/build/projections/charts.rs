use std::{
    env,
    error::Error,
    fs,
    path::{Path, PathBuf},
};

use super::super::generated_cache::Unless as _;

pub(super) fn caption(
    buffa_projection_directory: &Path,
    restored: bool,
) -> Result<(), Box<dyn Error>> {
    // Keynote chart caption reads need only the optional drawable super,
    // optional caption reference, and required nested identifier. Keep the
    // chart extension closure out of generated code.
    let buffa_keynote_chart_caption_out_directory =
        PathBuf::from(env::var("OUT_DIR")?).join("buffa-keynote-chart-caption");
    buffa_build::Config::new()
        .files(&[buffa_projection_directory.join("TSCHChartCaptionArchive.proto")])
        .includes(&[buffa_projection_directory])
        .out_dir(&buffa_keynote_chart_caption_out_directory)
        .include_file("iwa_keynote_chart_caption_buffa_protos.rs")
        .generate_views(true)
        .lazy_views(true)
        .preserve_unknown_fields(false)
        .generate_json(false)
        .generate_text(false)
        .reflect_mode(buffa_build::ReflectMode::Off)
        .idiomatic_field_names(true)
        .unless(restored)
        .compile()?;
    enforce_keynote_chart_caption_projection_budget(&buffa_keynote_chart_caption_out_directory)?;
    Ok(())
}

pub(super) fn settings(
    buffa_projection_directory: &Path,
    restored: bool,
) -> Result<(), Box<dyn Error>> {
    // Keynote chart-title reads need only the two scalar fields from the
    // generated ChartNonStyleArchive extension. Keep the outer non-style
    // envelope and every unrelated generated field caller-owned.
    let buffa_keynote_chart_title_out_directory =
        PathBuf::from(env::var("OUT_DIR")?).join("buffa-keynote-chart-title");
    buffa_build::Config::new()
        .files(&[buffa_projection_directory.join("TSCHChartTitleArchive.proto")])
        .includes(&[buffa_projection_directory])
        .out_dir(&buffa_keynote_chart_title_out_directory)
        .include_file("iwa_keynote_chart_title_buffa_protos.rs")
        .generate_views(true)
        .lazy_views(true)
        .preserve_unknown_fields(false)
        .generate_json(false)
        .generate_text(false)
        .reflect_mode(buffa_build::ReflectMode::Off)
        .idiomatic_field_names(true)
        .unless(restored)
        .compile()?;
    enforce_keynote_chart_title_projection_budget(&buffa_keynote_chart_title_out_directory)?;

    // Keynote chart-legend reads need only the field-20 scalar from the
    // generated ChartNonStyleArchive extension. Keep the outer non-style
    // envelope and every unrelated generated field caller-owned.
    let buffa_keynote_chart_legend_out_directory =
        PathBuf::from(env::var("OUT_DIR")?).join("buffa-keynote-chart-legend");
    buffa_build::Config::new()
        .files(&[buffa_projection_directory.join("TSCHChartLegendArchive.proto")])
        .includes(&[buffa_projection_directory])
        .out_dir(&buffa_keynote_chart_legend_out_directory)
        .include_file("iwa_keynote_chart_legend_buffa_protos.rs")
        .generate_views(true)
        .lazy_views(true)
        .preserve_unknown_fields(false)
        .generate_json(false)
        .generate_text(false)
        .reflect_mode(buffa_build::ReflectMode::Off)
        .idiomatic_field_names(true)
        .unless(restored)
        .compile()?;
    enforce_keynote_chart_legend_projection_budget(&buffa_keynote_chart_legend_out_directory)?;

    // Chart-arrangement reads need only the chart drawable `super`
    // envelope and the two lock controls inherited from DrawableArchive.
    // Keep every unrelated drawable field caller-owned for strict validation
    // and source-preserving rewrites.
    let buffa_chart_arrangement_out_directory =
        PathBuf::from(env::var("OUT_DIR")?).join("buffa-chart-arrangement");
    buffa_build::Config::new()
        .files(&[buffa_projection_directory.join("TSCHChartArrangementArchive.proto")])
        .includes(&[buffa_projection_directory])
        .out_dir(&buffa_chart_arrangement_out_directory)
        .include_file("iwa_chart_arrangement_buffa_protos.rs")
        .generate_views(true)
        .lazy_views(true)
        .preserve_unknown_fields(false)
        .generate_json(false)
        .generate_text(false)
        .reflect_mode(buffa_build::ReflectMode::Off)
        .idiomatic_field_names(true)
        .unless(restored)
        .compile()?;
    enforce_chart_arrangement_projection_budget(&buffa_chart_arrangement_out_directory)?;

    // Chart metadata reads retain only the selected modern/legacy scalar,
    // reference, label, and row-count messages.  Outer extension bytes and
    // unknown fields stay with the handwritten source-preserving codec.
    let buffa_chart_metadata_out_directory =
        PathBuf::from(env::var("OUT_DIR")?).join("buffa-chart-metadata");
    buffa_build::Config::new()
        .files(&[buffa_projection_directory.join("TSCHChartMetadataArchive.proto")])
        .includes(&[buffa_projection_directory])
        .out_dir(&buffa_chart_metadata_out_directory)
        .include_file("iwa_chart_metadata_buffa_protos.rs")
        .generate_views(true)
        .lazy_views(true)
        .preserve_unknown_fields(false)
        .generate_json(false)
        .generate_text(false)
        .reflect_mode(buffa_build::ReflectMode::Off)
        .idiomatic_field_names(true)
        .unless(restored)
        .compile()?;
    enforce_chart_metadata_projection_budget(&buffa_chart_metadata_out_directory)?;

    // Chart data retains repeated rows and values on the handwritten source
    // path. Buffa only generates lazy views for the chart grid span and one
    // GridValue's scalar fields, so no unbounded repeated allocation crosses
    // this boundary.
    let buffa_chart_data_out_directory =
        PathBuf::from(env::var("OUT_DIR")?).join("buffa-chart-data");
    buffa_build::Config::new()
        .files(&[buffa_projection_directory.join("TSCHChartDataArchive.proto")])
        .includes(&[buffa_projection_directory])
        .out_dir(&buffa_chart_data_out_directory)
        .include_file("iwa_chart_data_buffa_protos.rs")
        .generate_views(true)
        .lazy_views(true)
        .preserve_unknown_fields(false)
        .generate_json(false)
        .generate_text(false)
        .reflect_mode(buffa_build::ReflectMode::Off)
        .idiomatic_field_names(true)
        .unless(restored)
        .compile()?;
    enforce_chart_data_projection_budget(&buffa_chart_data_out_directory)?;

    // Keynote chart-axis-title reads need only the four scalar fields from
    // the generated ChartAxisNonStyleArchive extension. Keep the outer
    // non-style envelope and every unrelated generated field caller-owned.
    let buffa_keynote_chart_axis_title_out_directory =
        PathBuf::from(env::var("OUT_DIR")?).join("buffa-keynote-chart-axis-title");
    buffa_build::Config::new()
        .files(&[buffa_projection_directory.join("TSCHChartAxisTitleArchive.proto")])
        .includes(&[buffa_projection_directory])
        .out_dir(&buffa_keynote_chart_axis_title_out_directory)
        .include_file("iwa_keynote_chart_axis_title_buffa_protos.rs")
        .generate_views(true)
        .lazy_views(true)
        .preserve_unknown_fields(false)
        .generate_json(false)
        .generate_text(false)
        .reflect_mode(buffa_build::ReflectMode::Off)
        .idiomatic_field_names(true)
        .unless(restored)
        .compile()?;
    enforce_keynote_chart_axis_title_projection_budget(
        &buffa_keynote_chart_axis_title_out_directory,
    )?;

    // Keynote chart value-axis settings need only the adjacent decades field,
    // major/minor step counts, scale enum, and the two nested user-bound
    // numbers.  The handwritten codec performs strict raw preflight before
    // touching this private borrowed view and preserves every source span.
    let buffa_keynote_chart_axis_value_settings_out_directory =
        PathBuf::from(env::var("OUT_DIR")?).join("buffa-keynote-chart-axis-value-settings");
    buffa_build::Config::new()
        .files(&[buffa_projection_directory.join("TSCHChartAxisValueSettingsArchive.proto")])
        .includes(&[buffa_projection_directory])
        .out_dir(&buffa_keynote_chart_axis_value_settings_out_directory)
        .include_file("iwa_keynote_chart_axis_value_settings_buffa_protos.rs")
        .generate_views(true)
        .lazy_views(true)
        .preserve_unknown_fields(false)
        .generate_json(false)
        .generate_text(false)
        .reflect_mode(buffa_build::ReflectMode::Off)
        .idiomatic_field_names(true)
        .unless(restored)
        .compile()?;
    enforce_keynote_chart_axis_value_settings_projection_budget(
        &buffa_keynote_chart_axis_value_settings_out_directory,
    )?;
    Ok(())
}

fn enforce_keynote_chart_caption_projection_budget(directory: &Path) -> Result<(), Box<dyn Error>> {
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
            "Keynote chart-caption projection generated {files} files/{bytes} bytes/{repeated} RepeatedView mentions/{lazy_repeated} LazyRepeatedView mentions; expected {EXPECTED_FILES} files, at most {MAX_GENERATED_BYTES} bytes, and no repeated views"
        )
        .into());
    }
    Ok(())
}

fn enforce_keynote_chart_title_projection_budget(directory: &Path) -> Result<(), Box<dyn Error>> {
    const EXPECTED_FILES: usize = 5;
    const MAX_GENERATED_BYTES: u64 = 52 * 1024;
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
            "Keynote chart-title projection generated {files} files/{bytes} bytes/{repeated} RepeatedView mentions/{lazy_repeated} LazyRepeatedView mentions; expected {EXPECTED_FILES} files, at most {MAX_GENERATED_BYTES} bytes, and no repeated views"
        )
        .into());
    }
    Ok(())
}

fn enforce_keynote_chart_legend_projection_budget(directory: &Path) -> Result<(), Box<dyn Error>> {
    // A scalar-only lazy projection should remain the same small five-file
    // generated shape as the chart-title projection. In particular, no
    // repeated closure or retained unknown-field collection may enter this
    // ingress by accident.
    const EXPECTED_FILES: usize = 5;
    const MAX_GENERATED_BYTES: u64 = 52 * 1024;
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
            "Keynote chart-legend projection generated {files} files/{bytes} bytes/{repeated} RepeatedView mentions/{lazy_repeated} LazyRepeatedView mentions; expected {EXPECTED_FILES} files, at most {MAX_GENERATED_BYTES} bytes, and no repeated views"
        )
        .into());
    }
    Ok(())
}

fn enforce_chart_arrangement_projection_budget(directory: &Path) -> Result<(), Box<dyn Error>> {
    // The arrangement projection contains one nested message and two scalar
    // controls. Keep the generated shape small and free of repeated storage;
    // all unrelated drawable bytes stay in the strict source router.
    const EXPECTED_FILES: usize = 5;
    const MAX_GENERATED_BYTES: u64 = 64 * 1024;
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
            "chart-arrangement projection generated {files} files/{bytes} bytes/{repeated} RepeatedView mentions/{lazy_repeated} LazyRepeatedView mentions; expected {EXPECTED_FILES} files, at most {MAX_GENERATED_BYTES} bytes, and no repeated views"
        )
        .into());
    }
    Ok(())
}

fn enforce_chart_metadata_projection_budget(directory: &Path) -> Result<(), Box<dyn Error>> {
    // The metadata projection intentionally includes bounded repeated label
    // and row views.  Keep the generated sidecar finite while allowing the
    // schema's lazy repeated accessors to evolve without a digest ratchet.
    const EXPECTED_FILES: usize = 5;
    const MAX_GENERATED_BYTES: u64 = 192 * 1024;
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
            "chart-metadata projection generated {files} files/{bytes} bytes; expected {EXPECTED_FILES} files and at most {MAX_GENERATED_BYTES} bytes"
        )
        .into());
    }
    Ok(())
}

fn enforce_chart_data_projection_budget(directory: &Path) -> Result<(), Box<dyn Error>> {
    // The projection contains only ChartArchive.grid bytes and four scalar
    // GridValue fields. Repeated rows and values must remain absent from the
    // generated view so a hostile chart cannot force eager collection.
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
            "chart-data projection generated {files} files/{bytes} bytes/{repeated} RepeatedView mentions/{lazy_repeated} LazyRepeatedView mentions; expected {EXPECTED_FILES} files, at most {MAX_GENERATED_BYTES} bytes, and no repeated views"
        )
        .into());
    }
    Ok(())
}

fn enforce_keynote_chart_axis_title_projection_budget(
    directory: &Path,
) -> Result<(), Box<dyn Error>> {
    const EXPECTED_FILES: usize = 5;
    const MAX_GENERATED_BYTES: u64 = 52 * 1024;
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
            "Keynote chart-axis-title projection generated {files} files/{bytes} bytes/{repeated} RepeatedView mentions/{lazy_repeated} LazyRepeatedView mentions; expected {EXPECTED_FILES} files, at most {MAX_GENERATED_BYTES} bytes, and no repeated views"
        )
        .into());
    }
    Ok(())
}

fn enforce_keynote_chart_axis_value_settings_projection_budget(
    directory: &Path,
) -> Result<(), Box<dyn Error>> {
    // Buffa emits five source units for this scalar-only projection (the
    // include file plus the root/nested view and owned-view companions). Keep
    // the ceiling finite and reject any accidental repeated/deferred vector
    // closure.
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
            "Keynote chart value-axis settings projection generated {files} files/{bytes} bytes/{repeated} RepeatedView mentions/{lazy_repeated} LazyRepeatedView mentions; expected {EXPECTED_FILES} files, at most {MAX_GENERATED_BYTES} bytes, and no repeated views"
        )
        .into());
    }
    Ok(())
}
