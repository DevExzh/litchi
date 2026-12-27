use std::{error::Error, fs, path::Path};

/// Buffa output directories whose codecs decode under
/// `lazy_view_element_memory_limit`. That allowance is sized for deferred
/// fragment slots only, so these lazy views may charge nothing else.
const LAZY_FRAGMENT_ONLY_PROJECTIONS: &[&str] = &[
    "buffa-chart-arrangement",
    "buffa-chart-data",
    "buffa-chart-metadata",
    "buffa-data-reference",
    "buffa-drawable-container",
    "buffa-drawable-parent",
    "buffa-formula",
    "buffa-group-node-category",
    "buffa-image-adjustments",
    "buffa-keynote-chart-axis-title",
    "buffa-keynote-chart-caption",
    "buffa-keynote-chart-legend",
    "buffa-keynote-chart-title",
    "buffa-keynote-document",
    "buffa-keynote-media-creation",
    "buffa-keynote-media-lifecycle",
    "buffa-keynote-media-properties",
    "buffa-keynote-movie-caption",
    "buffa-keynote-movie-geometry",
    "buffa-keynote-placeholder-text",
    "buffa-keynote-show",
    "buffa-keynote-slide-background",
    "buffa-keynote-slide-drawables",
    "buffa-keynote-slide-number",
    "buffa-keynote-slide-transition",
    "buffa-keynote-soundtrack-settings",
    "buffa-keynote-speaker-notes",
    "buffa-keynote-theme",
    "buffa-movie-playback",
    "buffa-number-attachment",
    "buffa-numbers-comment-storage",
    "buffa-numbers-names",
    "buffa-numbers-sheet-order",
    "buffa-numbers-table-cell-currency-format",
    "buffa-numbers-table-cell-date-time-format",
    "buffa-numbers-table-cell-dependency",
    "buffa-numbers-table-cell-duration-format",
    "buffa-numbers-table-cell-fraction-format",
    "buffa-numbers-table-cell-pop-up-menu",
    "buffa-numbers-table-cell-storage",
    "buffa-numbers-table-cell-text-format",
    "buffa-numbers-table-header-settings",
    "buffa-numbers-table-sort-order",
    "buffa-numbers-table-title",
    "buffa-package-metadata",
    "buffa-package-metadata-media",
    "buffa-pages-body",
    "buffa-pages-drawable-order",
    "buffa-pages-footnote",
    "buffa-pages-footnote-marker",
    "buffa-pages-hidden-state",
    "buffa-pages-media",
    "buffa-pages-movie-caption",
    "buffa-pages-section",
    "buffa-pages-section-background",
    "buffa-table-info",
    "buffa-table-physical-sort",
    "buffa-theme-archive",
];

/// Buffa output directories whose codecs set their own element-memory budget
/// (or decode no lazy view), so their generated charges are not restricted.
const SELF_BUDGETED_PROJECTIONS: &[&str] = &[
    "buffa-annotation-author",
    "buffa-archive-header",
    "buffa-keynote-build-creation",
    "buffa-keynote-chart-axis-value-settings",
    "buffa-keynote-shape-creation",
    "buffa-numbers-table-cell-custom-format",
    "buffa-text-storage",
];

/// The only element-memory charge a fragment-only lazy view may make: the
/// borrowed slot of one deferred message fragment.
const LAZY_FRAGMENT_CHARGE: &str = "::core::mem::size_of::<&'a [u8]>())";

/// Fail the build unless every lazy view decoded under
/// `lazy_view_element_memory_limit` charges deferred fragment slots only.
///
/// The allowance admits at most one slot per two input bytes. A generated
/// repeated element view, or any other new charge, would let a decode retain
/// memory the allowance was never sized for, so it must fail here and be
/// reviewed rather than be admitted at run time.
pub(super) fn enforce_lazy_view_fragment_charges(
    out_directory: &Path,
) -> Result<(), Box<dyn Error>> {
    let mut generated_directories = Vec::new();
    for entry_result in fs::read_dir(out_directory)? {
        let entry = entry_result?;
        let name = entry
            .file_name()
            .into_string()
            .map_err(|_name| "Buffa output directory name is not UTF-8")?;
        if entry.file_type()?.is_dir() && name.starts_with("buffa-") {
            generated_directories.push(name);
        }
    }
    generated_directories.sort_unstable();
    let mut classified = LAZY_FRAGMENT_ONLY_PROJECTIONS
        .iter()
        .chain(SELF_BUDGETED_PROJECTIONS)
        .map(|name| (*name).to_owned())
        .collect::<Vec<_>>();
    classified.sort_unstable();
    if generated_directories != classified {
        return Err(format!(
            "Buffa output directories {generated_directories:?} differ from the classified projections {classified:?}; classify every projection by the element-memory budget its codec uses"
        )
        .into());
    }

    for projection in LAZY_FRAGMENT_ONLY_PROJECTIONS {
        let directory = out_directory.join(projection);
        let mut lazy_views = 0usize;
        for entry_result in fs::read_dir(&directory)? {
            let entry = entry_result?;
            let name = entry.file_name();
            let Some(name) = name.to_str() else {
                return Err(format!("{projection} generated a non-UTF-8 filename").into());
            };
            if !name.ends_with(".__lazy_view.rs") {
                continue;
            }
            lazy_views = lazy_views
                .checked_add(1)
                .ok_or("lazy view count overflow")?;
            let generated = fs::read_to_string(entry.path())?;
            if let Some(offset) = generated.find("decode_view_ctx") {
                let line = generated[..offset].lines().count();
                return Err(format!(
                    "{projection}/{name}:{line} decodes an eager view, whose element charges its codec's lazy_view_element_memory_limit allowance does not cover"
                )
                .into());
            }
            for (offset, _call) in generated.match_indices("register_element_memory(") {
                let argument = generated[offset + "register_element_memory(".len()..].trim_start();
                if !argument.starts_with(LAZY_FRAGMENT_CHARGE) {
                    let line = generated[..offset].lines().count();
                    return Err(format!(
                        "{projection}/{name}:{line} charges element memory for more than a deferred fragment slot; its codec's lazy_view_element_memory_limit allowance does not cover that charge"
                    )
                    .into());
                }
            }
        }
        if lazy_views == 0 {
            return Err(format!("{projection} generated no lazy view to check").into());
        }
    }
    Ok(())
}
