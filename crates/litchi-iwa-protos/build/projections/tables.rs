use std::{
    env,
    error::Error,
    fs,
    path::{Path, PathBuf},
};

use sha2::{Digest, Sha256};

use super::super::generated_cache::Unless as _;
use super::budget::enforce_table_cell_exact_budget;

pub(super) fn categories(
    buffa_projection_directory: &Path,
    restored: bool,
) -> Result<(), Box<dyn Error>> {
    // Group-by category labels need only a zero-field GroupNode envelope plus
    // UUID and four scalar wrappers. The streaming adapter routes recursive
    // children and CellValue branches without a generated repeated-field
    // vector. Keep this format-specific read-only projection separate from the
    // full TST/TSCE schema closure.
    let buffa_group_node_category_out_directory =
        PathBuf::from(env::var("OUT_DIR")?).join("buffa-group-node-category");
    buffa_build::Config::new()
        .files(&[buffa_projection_directory.join("TSTGroupNodeCategoryArchive.proto")])
        .includes(&[buffa_projection_directory])
        .out_dir(&buffa_group_node_category_out_directory)
        .include_file("iwa_group_node_category_buffa_protos.rs")
        .generate_views(true)
        .lazy_views(true)
        .preserve_unknown_fields(false)
        .generate_json(false)
        .generate_text(false)
        .reflect_mode(buffa_build::ReflectMode::Off)
        .idiomatic_field_names(true)
        .unless(restored)
        .compile()?;
    enforce_group_node_category_projection_budget(&buffa_group_node_category_out_directory)?;
    Ok(())
}

pub(super) fn structure(
    buffa_projection_directory: &Path,
    restored: bool,
) -> Result<(), Box<dyn Error>> {
    // Numbers reaches a table model through field 2 of TableInfo. Keep the
    // drawable base archive and all display metadata out of generated code;
    // the format adapter owns strict source validation and raw preservation.
    let buffa_table_info_out_directory =
        PathBuf::from(env::var("OUT_DIR")?).join("buffa-table-info");
    buffa_build::Config::new()
        .files(&[buffa_projection_directory.join("TSTTableInfoArchive.proto")])
        .includes(&[buffa_projection_directory])
        .out_dir(&buffa_table_info_out_directory)
        .include_file("iwa_table_info_buffa_protos.rs")
        .generate_views(true)
        .lazy_views(true)
        .preserve_unknown_fields(false)
        .generate_json(false)
        .generate_text(false)
        .reflect_mode(buffa_build::ReflectMode::Off)
        .idiomatic_field_names(true)
        .unless(restored)
        .compile()?;
    enforce_table_info_projection_budget(&buffa_table_info_out_directory)?;

    // Numbers name reads need only the direct sheet name, the form-sheet
    // inheritance envelope, and the table model's identity/display strings.
    // Keep repeated drawable and model metadata outside generated code; the
    // strict borrowed codec owns all traversal and resource limits.
    let buffa_numbers_names_out_directory =
        PathBuf::from(env::var("OUT_DIR")?).join("buffa-numbers-names");
    buffa_build::Config::new()
        .files(&[buffa_projection_directory.join("TNNumbersNamesArchive.proto")])
        .includes(&[buffa_projection_directory])
        .out_dir(&buffa_numbers_names_out_directory)
        .include_file("iwa_numbers_names_buffa_protos.rs")
        .generate_views(true)
        .lazy_views(true)
        .preserve_unknown_fields(false)
        .generate_json(false)
        .generate_text(false)
        .reflect_mode(buffa_build::ReflectMode::Off)
        .idiomatic_field_names(true)
        .unless(restored)
        .compile()?;
    enforce_numbers_names_projection_budget(&buffa_numbers_names_out_directory)?;

    let buffa_numbers_sheet_order_out_directory =
        PathBuf::from(env::var("OUT_DIR")?).join("buffa-numbers-sheet-order");
    buffa_build::Config::new()
        .files(&[buffa_projection_directory.join("TNNumbersSheetReferenceArchive.proto")])
        .includes(&[buffa_projection_directory])
        .out_dir(&buffa_numbers_sheet_order_out_directory)
        .include_file("iwa_numbers_sheet_order_buffa_protos.rs")
        .generate_views(true)
        .lazy_views(true)
        .preserve_unknown_fields(false)
        .generate_json(false)
        .generate_text(false)
        .reflect_mode(buffa_build::ReflectMode::Off)
        .idiomatic_field_names(true)
        .unless(restored)
        .compile()?;
    enforce_numbers_sheet_order_projection_budget(&buffa_numbers_sheet_order_out_directory)?;
    Ok(())
}

pub(super) fn settings(
    buffa_projection_directory: &Path,
    restored: bool,
) -> Result<(), Box<dyn Error>> {
    // Numbers table-header settings require only dimensions and nine scalar
    // header/footer/freeze/repetition facts. Keep required style/data-store
    // references and all repeated table content outside generated code.
    let buffa_table_header_settings_out_directory =
        PathBuf::from(env::var("OUT_DIR")?).join("buffa-numbers-table-header-settings");
    buffa_build::Config::new()
        .files(&[buffa_projection_directory.join("TSTTableHeaderSettingsArchive.proto")])
        .includes(&[buffa_projection_directory])
        .out_dir(&buffa_table_header_settings_out_directory)
        .include_file("iwa_numbers_table_header_settings_buffa_protos.rs")
        .generate_views(true)
        .lazy_views(true)
        .preserve_unknown_fields(false)
        .generate_json(false)
        .generate_text(false)
        .reflect_mode(buffa_build::ReflectMode::Off)
        .idiomatic_field_names(true)
        .unless(restored)
        .compile()?;
    enforce_table_header_settings_projection_budget(&buffa_table_header_settings_out_directory)?;

    let buffa_table_title_out_directory =
        PathBuf::from(env::var("OUT_DIR")?).join("buffa-numbers-table-title");
    buffa_build::Config::new()
        .files(&[buffa_projection_directory.join("TSTTableTitleSettingsArchive.proto")])
        .includes(&[buffa_projection_directory])
        .out_dir(&buffa_table_title_out_directory)
        .include_file("iwa_numbers_table_title_buffa_protos.rs")
        .generate_views(true)
        .lazy_views(true)
        .preserve_unknown_fields(false)
        .generate_json(false)
        .generate_text(false)
        .reflect_mode(buffa_build::ReflectMode::Off)
        .idiomatic_field_names(true)
        .unless(restored)
        .compile()?;
    enforce_table_title_projection_budget(&buffa_table_title_out_directory)?;

    // The sort-order envelope needs only its required scalar scope.  The
    // repeated rule records remain borrowed and source-authoritative in the
    // handwritten codec so a generated view cannot materialise input-width
    // vectors or become the rewrite owner.
    let buffa_table_sort_order_out_directory =
        PathBuf::from(env::var("OUT_DIR")?).join("buffa-numbers-table-sort-order");
    buffa_build::Config::new()
        .files(&[buffa_projection_directory.join("TSTTableSortOrderArchive.proto")])
        .includes(&[buffa_projection_directory])
        .out_dir(&buffa_table_sort_order_out_directory)
        .include_file("iwa_numbers_table_sort_order_buffa_protos.rs")
        .generate_views(true)
        .lazy_views(true)
        .preserve_unknown_fields(false)
        .generate_json(false)
        .generate_text(false)
        .reflect_mode(buffa_build::ReflectMode::Off)
        .idiomatic_field_names(true)
        .unless(restored)
        .compile()?;
    enforce_numbers_table_sort_order_projection_budget(&buffa_table_sort_order_out_directory)?;
    Ok(())
}

pub(super) fn formula(
    buffa_projection_directory: &Path,
    restored: bool,
) -> Result<(), Box<dyn Error>> {
    let buffa_formula_out_directory = PathBuf::from(env::var("OUT_DIR")?).join("buffa-formula");
    buffa_build::Config::new()
        .files(&[buffa_projection_directory.join("TSCEFormulaArchive.proto")])
        .includes(&[buffa_projection_directory])
        .out_dir(&buffa_formula_out_directory)
        .include_file("iwa_formula_buffa_protos.rs")
        .generate_views(true)
        .lazy_views(true)
        .preserve_unknown_fields(false)
        .generate_json(false)
        .generate_text(false)
        .reflect_mode(buffa_build::ReflectMode::Off)
        .idiomatic_field_names(true)
        .unless(restored)
        .compile()?;
    enforce_formula_projection_budget(&buffa_formula_out_directory)?;
    Ok(())
}

fn enforce_group_node_category_projection_budget(directory: &Path) -> Result<(), Box<dyn Error>> {
    const EXPECTED_FILES: usize = 5;
    const MAX_GENERATED_BYTES: u64 = 160 * 1024;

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
            "GroupNode category projection generated {files} files/{bytes} bytes; expected {EXPECTED_FILES} files and at most {MAX_GENERATED_BYTES} bytes"
        )
        .into());
    }
    Ok(())
}

fn enforce_table_info_projection_budget(directory: &Path) -> Result<(), Box<dyn Error>> {
    const EXPECTED_FILES: usize = 5;
    // Buffa 0.9.2 emits 84,487 bytes for the table-model reference, required
    // drawable envelope, and scalar lock. Keep a narrow codegen allowance
    // without permitting an unreviewed schema closure.
    const MAX_GENERATED_BYTES: u64 = 84 * 1024;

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
            "Numbers TableInfo/lock projection generated {files} files/{bytes} bytes/{generated_repeated_view_mentions} RepeatedView mentions; expected {EXPECTED_FILES} files, at most {MAX_GENERATED_BYTES} bytes, and no repeated views"
        )
        .into());
    }
    Ok(())
}

fn enforce_numbers_names_projection_budget(directory: &Path) -> Result<(), Box<dyn Error>> {
    const EXPECTED_FILES: usize = 5;
    // Buffa 0.9.2 emits 83,513 bytes for the three singular name shells.
    // Leave only a narrow generator/formatter allowance so another schema
    // closure cannot enter this read-only projection unnoticed.
    const MAX_GENERATED_BYTES: u64 = 84 * 1024;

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
            "Numbers names projection generated {files} files/{bytes} bytes/{generated_repeated_views} RepeatedView mentions/{generated_lazy_repeated_views} LazyRepeatedView mentions; expected {EXPECTED_FILES} files, at most {MAX_GENERATED_BYTES} bytes, and no repeated views"
        )
        .into());
    }
    Ok(())
}

fn enforce_numbers_sheet_order_projection_budget(directory: &Path) -> Result<(), Box<dyn Error>> {
    const HEX: &[u8; 16] = b"0123456789abcdef";
    const EXPECTED_FILES: [&str; 5] = [
        "LitchiIwaProjection.mod.rs",
        "TNNumbersSheetReferenceArchive.__lazy_view.rs",
        "TNNumbersSheetReferenceArchive.__view.rs",
        "TNNumbersSheetReferenceArchive.rs",
        "iwa_numbers_sheet_order_buffa_protos.rs",
    ];
    // Buffa 0.9.2 emits 32,841 bytes for the isolated three-scalar reference.
    // Retain only a small formatter/codegen allowance without admitting a
    // second message or generated repeated-field machinery.
    const MAX_GENERATED_BYTES: u64 = 33 * 1024;
    const EXPECTED_DIGEST: &str =
        "0178dc45ed49d4bfbc001b28dc696f8029ae6f23f096b9ae8411e5d9846ff274";

    let mut entries = fs::read_dir(directory)?
        .map(|entry| entry.map(|value| value.path()))
        .collect::<Result<Vec<_>, _>>()?;
    entries.retain(|path| path.is_file());
    entries.sort_unstable_by(|left, right| left.file_name().cmp(&right.file_name()));
    let names = entries
        .iter()
        .map(|path| {
            path.file_name()
                .and_then(|name| name.to_str())
                .map(str::to_owned)
                .ok_or_else(|| {
                    format!(
                        "generated Numbers sheet-order path is not UTF-8: {}",
                        path.display()
                    )
                })
        })
        .collect::<Result<Vec<_>, _>>()?;
    let mut bytes = 0u64;
    let mut repeated_views = 0usize;
    let mut lazy_repeated_views = 0usize;
    let mut digest = Sha256::new();
    for path in &entries {
        let generated = fs::read(path)?;
        bytes = bytes
            .checked_add(u64::try_from(generated.len())?)
            .ok_or("Numbers sheet-order generated-byte count overflow")?;
        let text = std::str::from_utf8(&generated)?;
        repeated_views += text.matches("RepeatedView").count();
        lazy_repeated_views += text.matches("LazyRepeatedView").count();
        digest.update(generated);
    }
    let finalized = digest.finalize();
    let mut aggregate_digest = String::with_capacity(finalized.len() * 2);
    for byte in finalized {
        aggregate_digest.push(char::from(HEX[usize::from(byte >> 4)]));
        aggregate_digest.push(char::from(HEX[usize::from(byte & 0x0f)]));
    }
    if names != EXPECTED_FILES
        || bytes > MAX_GENERATED_BYTES
        || repeated_views != 0
        || lazy_repeated_views != 0
        || aggregate_digest != EXPECTED_DIGEST
    {
        return Err(format!(
            "Numbers sheet-order projection generated {names:?}/{bytes} bytes/{repeated_views} RepeatedView mentions/{lazy_repeated_views} LazyRepeatedView mentions/digest {aggregate_digest}; expected {EXPECTED_FILES:?}, at most {MAX_GENERATED_BYTES} bytes, zero repeated views, and digest {EXPECTED_DIGEST}"
        )
        .into());
    }
    Ok(())
}

fn enforce_table_header_settings_projection_budget(directory: &Path) -> Result<(), Box<dyn Error>> {
    const EXPECTED_FILES: usize = 5;
    // Buffa 0.9.2 emits 51,742 bytes for the nine scalar settings. Leave only
    // a narrow codegen/formatter allowance without admitting table data.
    const MAX_GENERATED_BYTES: u64 = 52 * 1024;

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
            "Numbers table-header settings projection generated {files} files/{bytes} bytes/{generated_repeated_views} RepeatedView mentions/{generated_lazy_repeated_views} LazyRepeatedView mentions; expected {EXPECTED_FILES} files, at most {MAX_GENERATED_BYTES} bytes, and no repeated views"
        )
        .into());
    }
    Ok(())
}

fn enforce_table_title_projection_budget(directory: &Path) -> Result<(), Box<dyn Error>> {
    const EXPECTED_FILES: [&str; 5] = [
        "LitchiIwaProjection.mod.rs",
        "TSTTableTitleSettingsArchive.__lazy_view.rs",
        "TSTTableTitleSettingsArchive.__view.rs",
        "TSTTableTitleSettingsArchive.rs",
        "iwa_numbers_table_title_buffa_protos.rs",
    ];
    // Buffa 0.9.2 emits 32,594 bytes for the three scalar fields. Keep less
    // than 1.5 KiB of formatter/generator headroom; the digest below detects
    // even a within-cap change.
    const MAX_GENERATED_BYTES: u64 = 33 * 1024;
    const EXPECTED_DIGEST: &str =
        "b936429df078db89d6a8db7fd8e4bd87278359e59e3e7801654d130d0c77d408";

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
            .map_err(|_name| "Numbers table-title generated a non-UTF-8 filename")?;
        let generated = fs::read(&path)?;
        let text = std::str::from_utf8(&generated)?;
        bytes = bytes
            .checked_add(u64::try_from(generated.len())?)
            .ok_or("Numbers table-title generated byte count overflow")?;
        repeated_views = repeated_views
            .checked_add(text.matches("RepeatedView").count())
            .ok_or("Numbers table-title repeated-view count overflow")?;
        lazy_repeated_views = lazy_repeated_views
            .checked_add(text.matches("LazyRepeatedView").count())
            .ok_or("Numbers table-title lazy-repeated-view count overflow")?;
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
            "Numbers table-title projection generated {names:?}/{bytes} bytes/{repeated_views} RepeatedView mentions/{lazy_repeated_views} LazyRepeatedView mentions/digest {aggregate_digest}; expected {EXPECTED_FILES:?}, at most {MAX_GENERATED_BYTES} bytes, zero repeated views, and digest {EXPECTED_DIGEST}"
        )
        .into());
    }
    Ok(())
}

fn enforce_numbers_table_sort_order_projection_budget(
    directory: &Path,
) -> Result<(), Box<dyn Error>> {
    let mut files = 0usize;
    let mut bytes = 0u64;
    let mut repeated_views = 0usize;
    let mut lazy_repeated_views = 0usize;
    for entry in fs::read_dir(directory)? {
        let entry = entry?;
        if !entry.file_type()?.is_file() {
            continue;
        }
        files = files
            .checked_add(1)
            .ok_or("sort projection file overflow")?;
        let generated = fs::read(entry.path())?;
        bytes = bytes
            .checked_add(u64::try_from(generated.len())?)
            .ok_or("sort projection byte overflow")?;
        let text = std::str::from_utf8(&generated)?;
        repeated_views = repeated_views
            .checked_add(text.matches("RepeatedView").count())
            .ok_or("sort projection repeated-view overflow")?;
        lazy_repeated_views = lazy_repeated_views
            .checked_add(text.matches("LazyRepeatedView").count())
            .ok_or("sort projection lazy-repeated-view overflow")?;
    }
    if files != 5 || bytes > 120_000 || repeated_views != 0 || lazy_repeated_views != 0 {
        return Err(format!(
            "Numbers table-sort-order projection generated {files} files/{bytes} bytes/{repeated_views} repeated/{lazy_repeated_views} lazy repeated views"
        )
        .into());
    }
    Ok(())
}

fn enforce_formula_projection_budget(directory: &Path) -> Result<(), Box<dyn Error>> {
    const EXPECTED_FILES: &[&str] = &[
        "LitchiIwaFormulaProjection.mod.rs",
        "TSCEFormulaArchive.__lazy_view.rs",
        "TSCEFormulaArchive.__view.rs",
        "TSCEFormulaArchive.rs",
        "iwa_formula_buffa_protos.rs",
    ];
    enforce_table_cell_exact_budget(
        directory,
        "FormulaArchive",
        EXPECTED_FILES,
        384_270,
        "c80f75763c35f4b03e34e4f7eec0948da1e498469358aed742ca83f94278f3f1",
    )
}
