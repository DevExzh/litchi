use std::{
    env,
    error::Error,
    fs,
    path::{Path, PathBuf},
};

use super::super::generated_cache::Unless as _;
use super::budget::enforce_table_cell_exact_budget;

pub(super) fn generate(
    buffa_projection_directory: &Path,
    restored: bool,
) -> Result<(), Box<dyn Error>> {
    // Scalar-cell edits traverse several collection-heavy native archives.
    // Project only singular envelopes and scalars; the generated-free codec
    // streams repeated tiles, rows, headers, strings, and dependency records.
    let buffa_table_cell_storage_out_directory =
        PathBuf::from(env::var("OUT_DIR")?).join("buffa-numbers-table-cell-storage");
    buffa_build::Config::new()
        .files(&[buffa_projection_directory.join("TSTTableCellStorageArchive.proto")])
        .includes(&[buffa_projection_directory])
        .out_dir(&buffa_table_cell_storage_out_directory)
        .include_file("iwa_numbers_table_cell_storage_buffa_protos.rs")
        .generate_views(true)
        .lazy_views(true)
        .preserve_unknown_fields(false)
        .generate_json(false)
        .generate_text(false)
        .reflect_mode(buffa_build::ReflectMode::Off)
        .idiomatic_field_names(true)
        .unless(restored)
        .compile()?;
    enforce_table_cell_storage_projection_budget(&buffa_table_cell_storage_out_directory)?;

    // Physical table sorting projects only singular scalar envelopes. Rows,
    // headers, UUIDs, and every repeated field stay on the handwritten
    // source-preserving path so generated Buffa code cannot materialise an
    // input-width mutation owner.
    let buffa_table_physical_sort_out_directory =
        PathBuf::from(env::var("OUT_DIR")?).join("buffa-table-physical-sort");
    buffa_build::Config::new()
        .files(&[buffa_projection_directory.join("TSTTablePhysicalSortArchive.proto")])
        .includes(&[buffa_projection_directory])
        .out_dir(&buffa_table_physical_sort_out_directory)
        .include_file("iwa_table_physical_sort_buffa_protos.rs")
        .generate_views(true)
        .lazy_views(true)
        .preserve_unknown_fields(false)
        .generate_json(false)
        .generate_text(false)
        .reflect_mode(buffa_build::ReflectMode::Off)
        .idiomatic_field_names(true)
        .unless(restored)
        .compile()?;
    enforce_table_physical_sort_projection_budget(&buffa_table_physical_sort_out_directory)?;

    // Popup-menu model and cell-spec decoding only needs singular wrappers.
    // The repeated model values and control-cell list entries remain on the
    // handwritten source-preserving route, so this sidecar cannot materialize
    // input-width generated vectors.
    let buffa_numbers_table_cell_pop_up_menu_out_directory =
        PathBuf::from(env::var("OUT_DIR")?).join("buffa-numbers-table-cell-pop-up-menu");
    buffa_build::Config::new()
        .files(&[buffa_projection_directory.join("TSTTableCellPopUpMenuArchive.proto")])
        .includes(&[buffa_projection_directory])
        .out_dir(&buffa_numbers_table_cell_pop_up_menu_out_directory)
        .include_file("iwa_numbers_table_cell_pop_up_menu_buffa_protos.rs")
        .generate_views(true)
        .lazy_views(true)
        .preserve_unknown_fields(false)
        .generate_json(false)
        .generate_text(false)
        .reflect_mode(buffa_build::ReflectMode::Off)
        .idiomatic_field_names(true)
        .unless(restored)
        .compile()?;
    enforce_numbers_table_cell_pop_up_menu_projection_budget(
        &buffa_numbers_table_cell_pop_up_menu_out_directory,
    )?;

    // Currency keeps the same source-authoritative scalar boundary as the
    // Number/Percentage formats, but needs its code and accounting flag.  The
    // focused sidecar deliberately contains no nested or repeated messages;
    // the handwritten core validates all unknown and known wire records.
    let buffa_numbers_table_cell_currency_format_out_directory =
        PathBuf::from(env::var("OUT_DIR")?).join("buffa-numbers-table-cell-currency-format");
    buffa_build::Config::new()
        .files(&[buffa_projection_directory.join("TSTTableCellCurrencyFormatArchive.proto")])
        .includes(&[buffa_projection_directory])
        .out_dir(&buffa_numbers_table_cell_currency_format_out_directory)
        .include_file("iwa_numbers_table_cell_currency_format_buffa_protos.rs")
        .generate_views(true)
        .lazy_views(true)
        .preserve_unknown_fields(false)
        .generate_json(false)
        .generate_text(false)
        .reflect_mode(buffa_build::ReflectMode::Off)
        .idiomatic_field_names(true)
        .unless(restored)
        .compile()?;
    enforce_numbers_table_cell_currency_format_projection_budget(
        &buffa_numbers_table_cell_currency_format_out_directory,
    )?;

    // Fraction keeps only the native discriminator, denominator strategy,
    // and the explicitly safe replacement flag in its lazy parity sidecar.
    // The handwritten scanner rejects replacement=true because this seam
    // cannot implement the value-replacement behavior; false is retained as
    // a source-authoritative extension during rewrites.
    let buffa_numbers_table_cell_fraction_format_out_directory =
        PathBuf::from(env::var("OUT_DIR")?).join("buffa-numbers-table-cell-fraction-format");
    buffa_build::Config::new()
        .files(&[buffa_projection_directory.join("TSTTableCellFractionFormatArchive.proto")])
        .includes(&[buffa_projection_directory])
        .out_dir(&buffa_numbers_table_cell_fraction_format_out_directory)
        .include_file("iwa_numbers_table_cell_fraction_format_buffa_protos.rs")
        .generate_views(true)
        .lazy_views(true)
        .preserve_unknown_fields(false)
        .generate_json(false)
        .generate_text(false)
        .reflect_mode(buffa_build::ReflectMode::Off)
        .idiomatic_field_names(true)
        .unless(restored)
        .compile()?;
    enforce_numbers_table_cell_fraction_format_projection_budget(
        &buffa_numbers_table_cell_fraction_format_out_directory,
    )?;

    // Text keeps only the native discriminator in its lazy parity sidecar.
    // The complete source payload remains authoritative so unknown extension
    // records can be retained by the handwritten rewrite path.
    let buffa_numbers_table_cell_text_format_out_directory =
        PathBuf::from(env::var("OUT_DIR")?).join("buffa-numbers-table-cell-text-format");
    buffa_build::Config::new()
        .files(&[buffa_projection_directory.join("TSTTableCellTextFormatArchive.proto")])
        .includes(&[buffa_projection_directory])
        .out_dir(&buffa_numbers_table_cell_text_format_out_directory)
        .include_file("iwa_numbers_table_cell_text_format_buffa_protos.rs")
        .generate_views(true)
        .lazy_views(true)
        .preserve_unknown_fields(false)
        .generate_json(false)
        .generate_text(false)
        .reflect_mode(buffa_build::ReflectMode::Off)
        .idiomatic_field_names(true)
        .unless(restored)
        .compile()?;
    enforce_numbers_table_cell_text_format_projection_budget(
        &buffa_numbers_table_cell_text_format_out_directory,
    )?;

    // DateTime keeps only the native discriminator and date-and-time pattern
    // in its lazy parity sidecar. The complete source payload remains
    // authoritative so unknown extension records and groups are retained by
    // the handwritten rewrite path.
    let buffa_numbers_table_cell_date_time_format_out_directory =
        PathBuf::from(env::var("OUT_DIR")?).join("buffa-numbers-table-cell-date-time-format");
    buffa_build::Config::new()
        .files(&[buffa_projection_directory.join("TSTTableCellDateTimeFormatArchive.proto")])
        .includes(&[buffa_projection_directory])
        .out_dir(&buffa_numbers_table_cell_date_time_format_out_directory)
        .include_file("iwa_numbers_table_cell_date_time_format_buffa_protos.rs")
        .generate_views(true)
        .lazy_views(true)
        .preserve_unknown_fields(false)
        .generate_json(false)
        .generate_text(false)
        .reflect_mode(buffa_build::ReflectMode::Off)
        .idiomatic_field_names(true)
        .unless(restored)
        .compile()?;
    enforce_numbers_table_cell_date_time_format_projection_budget(
        &buffa_numbers_table_cell_date_time_format_out_directory,
    )?;

    // Custom-format registries contain repeated UUID/archive/condition
    // payloads. Keep those entries as borrowed bytes in the Buffa sidecar so
    // generated code cannot materialise input-width collections; the strict
    // handwritten layer scans and rewrites every nested archive while this
    // projection checks only the selected scalar shapes.
    let buffa_numbers_table_cell_custom_format_out_directory =
        PathBuf::from(env::var("OUT_DIR")?).join("buffa-numbers-table-cell-custom-format");
    buffa_build::Config::new()
        .files(&[buffa_projection_directory.join("TSTTableCellCustomFormatArchive.proto")])
        .includes(&[buffa_projection_directory])
        .out_dir(&buffa_numbers_table_cell_custom_format_out_directory)
        .include_file("iwa_numbers_table_cell_custom_format_buffa_protos.rs")
        .generate_views(true)
        .lazy_views(true)
        .preserve_unknown_fields(false)
        .generate_json(false)
        .generate_text(false)
        .reflect_mode(buffa_build::ReflectMode::Off)
        .idiomatic_field_names(true)
        .unless(restored)
        .compile()?;
    enforce_numbers_table_cell_custom_format_projection_budget(
        &buffa_numbers_table_cell_custom_format_out_directory,
    )?;

    // Duration keeps the native discriminator, presentation style, unit range,
    // and automatic-unit flag in its lazy parity sidecar. The complete source
    // payload remains authoritative so unknown extension records and groups
    // are retained by the handwritten rewrite path.
    let buffa_numbers_table_cell_duration_format_out_directory =
        PathBuf::from(env::var("OUT_DIR")?).join("buffa-numbers-table-cell-duration-format");
    buffa_build::Config::new()
        .files(&[buffa_projection_directory.join("TSTTableCellDurationFormatArchive.proto")])
        .includes(&[buffa_projection_directory])
        .out_dir(&buffa_numbers_table_cell_duration_format_out_directory)
        .include_file("iwa_numbers_table_cell_duration_format_buffa_protos.rs")
        .generate_views(true)
        .lazy_views(true)
        .preserve_unknown_fields(false)
        .generate_json(false)
        .generate_text(false)
        .reflect_mode(buffa_build::ReflectMode::Off)
        .idiomatic_field_names(true)
        .unless(restored)
        .compile()?;
    enforce_numbers_table_cell_duration_format_projection_budget(
        &buffa_numbers_table_cell_duration_format_out_directory,
    )?;

    let buffa_table_cell_dependency_out_directory =
        PathBuf::from(env::var("OUT_DIR")?).join("buffa-numbers-table-cell-dependency");
    buffa_build::Config::new()
        .files(&[buffa_projection_directory.join("TSCETableCellDependenciesArchive.proto")])
        .includes(&[buffa_projection_directory])
        .out_dir(&buffa_table_cell_dependency_out_directory)
        .include_file("iwa_numbers_table_cell_dependency_buffa_protos.rs")
        .generate_views(true)
        .lazy_views(true)
        .preserve_unknown_fields(false)
        .generate_json(false)
        .generate_text(false)
        .reflect_mode(buffa_build::ReflectMode::Off)
        .idiomatic_field_names(true)
        .unless(restored)
        .compile()?;
    enforce_table_cell_dependency_projection_budget(&buffa_table_cell_dependency_out_directory)?;
    Ok(())
}

fn enforce_numbers_table_cell_pop_up_menu_projection_budget(
    directory: &Path,
) -> Result<(), Box<dyn Error>> {
    let mut bytes = 0u64;
    let mut repeated_views = 0usize;
    let mut lazy_repeated_views = 0usize;
    let mut lazy_message_fields = 0usize;
    let mut files = 0usize;
    for entry in fs::read_dir(directory)? {
        let entry = entry?;
        if !entry.file_type()?.is_file() {
            continue;
        }
        files = files
            .checked_add(1)
            .ok_or("popup generated file overflow")?;
        let generated = fs::read(entry.path())?;
        bytes = bytes
            .checked_add(u64::try_from(generated.len())?)
            .ok_or("popup generated byte overflow")?;
        let text = std::str::from_utf8(&generated)?;
        repeated_views = repeated_views
            .checked_add(text.matches("RepeatedView").count())
            .ok_or("popup repeated-view count overflow")?;
        lazy_repeated_views = lazy_repeated_views
            .checked_add(text.matches("LazyRepeatedView").count())
            .ok_or("popup lazy-repeated-view count overflow")?;
        lazy_message_fields = lazy_message_fields
            .checked_add(text.matches("LazyMessageFieldView").count())
            .ok_or("popup lazy-message-field count overflow")?;
    }
    if files != 5
        || bytes > 180 * 1024
        || repeated_views != 0
        || lazy_repeated_views != 0
        || lazy_message_fields != 0
    {
        return Err(format!(
            "Numbers table-cell popup projection generated {files} files/{bytes} bytes/{repeated_views} repeated/{lazy_repeated_views} lazy repeated/{lazy_message_fields} lazy message fields"
        )
        .into());
    }
    Ok(())
}

fn enforce_numbers_table_cell_currency_format_projection_budget(
    directory: &Path,
) -> Result<(), Box<dyn Error>> {
    const EXPECTED_FILES: usize = 5;
    const MAX_GENERATED_BYTES: u64 = 128 * 1024;

    let mut bytes = 0u64;
    let mut repeated_views = 0usize;
    let mut lazy_repeated_views = 0usize;
    let mut lazy_message_fields = 0usize;
    let mut files = 0usize;
    for entry in fs::read_dir(directory)? {
        let entry = entry?;
        if !entry.file_type()?.is_file() {
            continue;
        }
        files = files
            .checked_add(1)
            .ok_or("currency generated file count overflow")?;
        let generated = fs::read(entry.path())?;
        bytes = bytes
            .checked_add(u64::try_from(generated.len())?)
            .ok_or("currency generated byte count overflow")?;
        let text = std::str::from_utf8(&generated)?;
        repeated_views = repeated_views
            .checked_add(text.matches("RepeatedView").count())
            .ok_or("currency repeated-view count overflow")?;
        lazy_repeated_views = lazy_repeated_views
            .checked_add(text.matches("LazyRepeatedView").count())
            .ok_or("currency lazy-repeated-view count overflow")?;
        lazy_message_fields = lazy_message_fields
            .checked_add(text.matches("LazyMessageFieldView").count())
            .ok_or("currency lazy-message-field count overflow")?;
    }
    if files != EXPECTED_FILES
        || bytes > MAX_GENERATED_BYTES
        || repeated_views != 0
        || lazy_repeated_views != 0
        || lazy_message_fields != 0
    {
        return Err(format!(
            "Numbers table-cell currency projection generated {files} files/{bytes} bytes/{repeated_views} repeated/{lazy_repeated_views} lazy repeated/{lazy_message_fields} lazy message fields; expected {EXPECTED_FILES} files, at most {MAX_GENERATED_BYTES} bytes, and no repeated or deferred message views"
        )
        .into());
    }
    Ok(())
}

fn enforce_numbers_table_cell_fraction_format_projection_budget(
    directory: &Path,
) -> Result<(), Box<dyn Error>> {
    const EXPECTED_FILES: usize = 5;
    const MAX_GENERATED_BYTES: u64 = 128 * 1024;

    let mut bytes = 0u64;
    let mut repeated_views = 0usize;
    let mut lazy_repeated_views = 0usize;
    let mut lazy_message_fields = 0usize;
    let mut files = 0usize;
    for entry in fs::read_dir(directory)? {
        let entry = entry?;
        if !entry.file_type()?.is_file() {
            continue;
        }
        files = files
            .checked_add(1)
            .ok_or("fraction generated file count overflow")?;
        let generated = fs::read(entry.path())?;
        bytes = bytes
            .checked_add(u64::try_from(generated.len())?)
            .ok_or("fraction generated byte count overflow")?;
        let text = std::str::from_utf8(&generated)?;
        repeated_views = repeated_views
            .checked_add(text.matches("RepeatedView").count())
            .ok_or("fraction repeated-view count overflow")?;
        lazy_repeated_views = lazy_repeated_views
            .checked_add(text.matches("LazyRepeatedView").count())
            .ok_or("fraction lazy-repeated-view count overflow")?;
        lazy_message_fields = lazy_message_fields
            .checked_add(text.matches("LazyMessageFieldView").count())
            .ok_or("fraction lazy-message-field count overflow")?;
    }
    if files != EXPECTED_FILES
        || bytes > MAX_GENERATED_BYTES
        || repeated_views != 0
        || lazy_repeated_views != 0
        || lazy_message_fields != 0
    {
        return Err(format!(
            "Numbers table-cell fraction projection generated {files} files/{bytes} bytes/{repeated_views} repeated/{lazy_repeated_views} lazy repeated/{lazy_message_fields} lazy message fields; expected {EXPECTED_FILES} files, at most {MAX_GENERATED_BYTES} bytes, and no repeated or deferred message views"
        )
        .into());
    }
    Ok(())
}

fn enforce_numbers_table_cell_text_format_projection_budget(
    directory: &Path,
) -> Result<(), Box<dyn Error>> {
    const EXPECTED_FILES: usize = 5;
    const MAX_GENERATED_BYTES: u64 = 128 * 1024;

    let mut bytes = 0u64;
    let mut repeated_views = 0usize;
    let mut lazy_repeated_views = 0usize;
    let mut lazy_message_fields = 0usize;
    let mut files = 0usize;
    for entry in fs::read_dir(directory)? {
        let entry = entry?;
        if !entry.file_type()?.is_file() {
            continue;
        }
        files = files
            .checked_add(1)
            .ok_or("text generated file count overflow")?;
        let generated = fs::read(entry.path())?;
        bytes = bytes
            .checked_add(u64::try_from(generated.len())?)
            .ok_or("text generated byte count overflow")?;
        let text = std::str::from_utf8(&generated)?;
        repeated_views = repeated_views
            .checked_add(text.matches("RepeatedView").count())
            .ok_or("text repeated-view count overflow")?;
        lazy_repeated_views = lazy_repeated_views
            .checked_add(text.matches("LazyRepeatedView").count())
            .ok_or("text lazy-repeated-view count overflow")?;
        lazy_message_fields = lazy_message_fields
            .checked_add(text.matches("LazyMessageFieldView").count())
            .ok_or("text lazy-message-field count overflow")?;
    }
    if files != EXPECTED_FILES
        || bytes > MAX_GENERATED_BYTES
        || repeated_views != 0
        || lazy_repeated_views != 0
        || lazy_message_fields != 0
    {
        return Err(format!(
            "Numbers table-cell text projection generated {files} files/{bytes} bytes/{repeated_views} repeated/{lazy_repeated_views} lazy repeated/{lazy_message_fields} lazy message fields; expected {EXPECTED_FILES} files, at most {MAX_GENERATED_BYTES} bytes, and no repeated or deferred message views"
        )
        .into());
    }
    Ok(())
}

fn enforce_numbers_table_cell_date_time_format_projection_budget(
    directory: &Path,
) -> Result<(), Box<dyn Error>> {
    const EXPECTED_FILES: usize = 5;
    const MAX_GENERATED_BYTES: u64 = 128 * 1024;

    let mut bytes = 0u64;
    let mut repeated_views = 0usize;
    let mut lazy_repeated_views = 0usize;
    let mut lazy_message_fields = 0usize;
    let mut files = 0usize;
    for entry in fs::read_dir(directory)? {
        let entry = entry?;
        if !entry.file_type()?.is_file() {
            continue;
        }
        files = files
            .checked_add(1)
            .ok_or("date-time generated file count overflow")?;
        let generated = fs::read(entry.path())?;
        bytes = bytes
            .checked_add(u64::try_from(generated.len())?)
            .ok_or("date-time generated byte count overflow")?;
        let text = std::str::from_utf8(&generated)?;
        repeated_views = repeated_views
            .checked_add(text.matches("RepeatedView").count())
            .ok_or("date-time repeated-view count overflow")?;
        lazy_repeated_views = lazy_repeated_views
            .checked_add(text.matches("LazyRepeatedView").count())
            .ok_or("date-time lazy-repeated-view count overflow")?;
        lazy_message_fields = lazy_message_fields
            .checked_add(text.matches("LazyMessageFieldView").count())
            .ok_or("date-time lazy-message-field count overflow")?;
    }
    if files != EXPECTED_FILES
        || bytes > MAX_GENERATED_BYTES
        || repeated_views != 0
        || lazy_repeated_views != 0
        || lazy_message_fields != 0
    {
        return Err(format!(
            "Numbers table-cell date-time projection generated {files} files/{bytes} bytes/{repeated_views} repeated/{lazy_repeated_views} lazy repeated/{lazy_message_fields} lazy message fields; expected {EXPECTED_FILES} files, at most {MAX_GENERATED_BYTES} bytes, and no repeated or deferred message views"
        )
        .into());
    }
    Ok(())
}

fn enforce_numbers_table_cell_custom_format_projection_budget(
    directory: &Path,
) -> Result<(), Box<dyn Error>> {
    // The custom sidecar intentionally contains repeated scalar byte views;
    // nested custom archives and conditions are parsed by the handwritten
    // source-preserving codec. Keep the generated closure bounded and forbid
    // eager/deferred message ownership from widening that boundary.
    const EXPECTED_FILES: usize = 5;
    const MAX_GENERATED_BYTES: u64 = 256 * 1024;

    let mut bytes = 0u64;
    let mut repeated_views = 0usize;
    let mut lazy_repeated_views = 0usize;
    let mut lazy_message_fields = 0usize;
    let mut files = 0usize;
    for entry in fs::read_dir(directory)? {
        let entry = entry?;
        if !entry.file_type()?.is_file() {
            continue;
        }
        files = files
            .checked_add(1)
            .ok_or("custom generated file count overflow")?;
        let generated = fs::read(entry.path())?;
        bytes = bytes
            .checked_add(u64::try_from(generated.len())?)
            .ok_or("custom generated byte count overflow")?;
        let text = std::str::from_utf8(&generated)?;
        repeated_views = repeated_views
            .checked_add(text.matches("RepeatedView").count())
            .ok_or("custom repeated-view count overflow")?;
        lazy_repeated_views = lazy_repeated_views
            .checked_add(text.matches("LazyRepeatedView").count())
            .ok_or("custom lazy-repeated-view count overflow")?;
        lazy_message_fields = lazy_message_fields
            .checked_add(text.matches("LazyMessageFieldView").count())
            .ok_or("custom lazy-message-field count overflow")?;
    }
    if files != EXPECTED_FILES
        || bytes > MAX_GENERATED_BYTES
        || repeated_views == 0
        || lazy_repeated_views != 0
        || lazy_message_fields != 0
    {
        return Err(format!(
            "Numbers table-cell custom projection generated {files} files/{bytes} bytes/{repeated_views} repeated/{lazy_repeated_views} lazy repeated/{lazy_message_fields} lazy message fields; expected {EXPECTED_FILES} files, at most {MAX_GENERATED_BYTES} bytes, repeated views, and no deferred message fields"
        )
        .into());
    }
    Ok(())
}

fn enforce_numbers_table_cell_duration_format_projection_budget(
    directory: &Path,
) -> Result<(), Box<dyn Error>> {
    const EXPECTED_FILES: usize = 5;
    const MAX_GENERATED_BYTES: u64 = 128 * 1024;

    let mut bytes = 0u64;
    let mut repeated_views = 0usize;
    let mut lazy_repeated_views = 0usize;
    let mut lazy_message_fields = 0usize;
    let mut files = 0usize;
    for entry in fs::read_dir(directory)? {
        let entry = entry?;
        if !entry.file_type()?.is_file() {
            continue;
        }
        files = files
            .checked_add(1)
            .ok_or("duration generated file count overflow")?;
        let generated = fs::read(entry.path())?;
        bytes = bytes
            .checked_add(u64::try_from(generated.len())?)
            .ok_or("duration generated byte count overflow")?;
        let text = std::str::from_utf8(&generated)?;
        repeated_views = repeated_views
            .checked_add(text.matches("RepeatedView").count())
            .ok_or("duration repeated-view count overflow")?;
        lazy_repeated_views = lazy_repeated_views
            .checked_add(text.matches("LazyRepeatedView").count())
            .ok_or("duration lazy-repeated-view count overflow")?;
        lazy_message_fields = lazy_message_fields
            .checked_add(text.matches("LazyMessageFieldView").count())
            .ok_or("duration lazy-message-field count overflow")?;
    }
    if files != EXPECTED_FILES
        || bytes > MAX_GENERATED_BYTES
        || repeated_views != 0
        || lazy_repeated_views != 0
        || lazy_message_fields != 0
    {
        return Err(format!(
            "Numbers table-cell duration projection generated {files} files/{bytes} bytes/{repeated_views} repeated/{lazy_repeated_views} lazy repeated/{lazy_message_fields} lazy message fields; expected {EXPECTED_FILES} files, at most {MAX_GENERATED_BYTES} bytes, and no repeated or deferred message views"
        )
        .into());
    }
    Ok(())
}

fn enforce_table_cell_storage_projection_budget(directory: &Path) -> Result<(), Box<dyn Error>> {
    const EXPECTED_FILES: &[&str] = &[
        "LitchiIwaTableCellProjection.mod.rs",
        "TSTTableCellStorageArchive.__lazy_view.rs",
        "TSTTableCellStorageArchive.__view.rs",
        "TSTTableCellStorageArchive.rs",
        "iwa_numbers_table_cell_storage_buffa_protos.rs",
    ];
    enforce_table_cell_exact_budget(
        directory,
        "Numbers table-cell storage",
        EXPECTED_FILES,
        471_883,
        "d592734eade10cc79469a54356e2b5e0c4dbfba2b909dec0f9d9c68383e9c441",
    )
}

fn enforce_table_physical_sort_projection_budget(directory: &Path) -> Result<(), Box<dyn Error>> {
    const EXPECTED_FILES: &[&str] = &[
        "LitchiIwaTablePhysicalSortProjection.mod.rs",
        "TSTTablePhysicalSortArchive.__lazy_view.rs",
        "TSTTablePhysicalSortArchive.__view.rs",
        "TSTTablePhysicalSortArchive.rs",
        "iwa_table_physical_sort_buffa_protos.rs",
    ];
    let mut names = fs::read_dir(directory)?
        .map(|entry| {
            let entry = entry?;
            if entry.file_type()?.is_file() {
                Ok(Some(entry.file_name().into_string().map_err(
                    |_| "physical-sort generated filename is not UTF-8",
                )?))
            } else {
                Ok(None)
            }
        })
        .collect::<Result<Vec<_>, Box<dyn Error>>>()?
        .into_iter()
        .flatten()
        .collect::<Vec<_>>();
    names.sort_unstable();
    let mut expected = EXPECTED_FILES.to_vec();
    expected.sort_unstable();
    if names != expected {
        return Err(format!(
            "physical table-sort projection generated files {names:?}; expected {expected:?}"
        )
        .into());
    }
    let mut bytes = 0u64;
    for entry in fs::read_dir(directory)? {
        let entry = entry?;
        if entry.file_type()?.is_file() {
            bytes = bytes
                .checked_add(entry.metadata()?.len())
                .ok_or("physical-sort generated byte overflow")?;
        }
    }
    let lazy = fs::read_to_string(directory.join("TSTTablePhysicalSortArchive.__lazy_view.rs"))?;
    if lazy.contains("RepeatedView") {
        return Err(
            "physical table-sort Buffa lazy projection exposed repeated storage or Prost".into(),
        );
    }
    if bytes > 256_000 {
        return Err(format!(
            "physical table-sort Buffa projection generated {bytes} bytes; maximum is 256000"
        )
        .into());
    }
    Ok(())
}

fn enforce_table_cell_dependency_projection_budget(directory: &Path) -> Result<(), Box<dyn Error>> {
    const EXPECTED_FILES: &[&str] = &[
        "LitchiIwaTableCellDependencyProjection.mod.rs",
        "TSCETableCellDependenciesArchive.__lazy_view.rs",
        "TSCETableCellDependenciesArchive.__view.rs",
        "TSCETableCellDependenciesArchive.rs",
        "iwa_numbers_table_cell_dependency_buffa_protos.rs",
    ];
    enforce_table_cell_exact_budget(
        directory,
        "Numbers table-cell dependency",
        EXPECTED_FILES,
        548_730,
        "3dbd04826961d169af886b9736ce839e6880a7b3b5ec6464ee648c8bfe1a2cf4",
    )
}
