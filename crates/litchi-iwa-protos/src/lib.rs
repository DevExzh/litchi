#![forbid(unsafe_code)]

//! Raw generated Protocol Buffer types used by Apple iWork IWA archives.
//!
//! This crate owns only the schema and code-generation boundary. It does not
//! decode IWA objects, traverse packages, or provide application-specific
//! semantics. Consumers that need those behaviors should depend on the
//! appropriate `litchi-pages`, `litchi-keynote`, `litchi-numbers`, or
//! `litchi-iwa-archive` crate instead.

#[cfg(test)]
mod production_codec_guard;

/// Traits and errors for working with owned native schema messages.
pub use buffa::{DecodeError, Message};

/// A numeric enum value without a corresponding native schema variant.
#[derive(Debug, Copy, Clone, PartialEq, Eq)]
pub struct UnknownEnumValue(pub i32);

impl std::fmt::Display for UnknownEnumValue {
    fn fmt(&self, f: &mut std::fmt::Formatter<'_>) -> std::fmt::Result {
        write!(f, "unknown enumeration value {}", self.0)
    }
}

impl std::error::Error for UnknownEnumValue {}

// Reserve in preorder to match the write pass. Sharing this computation
// keeps per-field temporaries off recursive messages' debug stack frames.
fn nested_size<T: Message>(value: &T, cache: &mut buffa::SizeCache) -> u64 {
    let slot = cache.reserve();
    let len = value.compute_size(cache);
    cache.set(slot, len);
    let len = u64::from(len);
    buffa::encoding::varint_len(len) as u64 + len
}

// Owned schema messages represent known fields. The package codecs in
// `litchi-iwa-codecs` preserve unknown fields in the original source bytes.
mod generated;

// These hidden projections are shared with `litchi-iwa-codecs`. Each module
// includes an isolated schema so generated names cannot collide.

/// Buffa views for the archive-header adapter.
///
/// The projection is deliberately not an untrusted-ingress API. In Buffa
/// 0.9.2, deferred lazy message access replays the element-memory budget that
/// remained where the fragment was recorded, so the budget bounds each
/// deferred subtree rather than the whole decode. Archive adapters must
/// establish their own complete resource policy before accepting untrusted
/// payloads through this path.
#[doc(hidden)]
pub mod buffa_archive_header_generated {
    #![allow(non_snake_case, reason = "Buffa uses the schema package name.")]
    #![allow(elided_lifetimes_in_paths, reason = "Buffa elides view lifetimes.")]
    include!(concat!(
        env!("OUT_DIR"),
        "/buffa-archive-header/iwa_archive_header_buffa_protos.rs"
    ));
}

#[doc(hidden)]
pub mod buffa_data_reference_generated {
    #![allow(non_snake_case, reason = "Buffa uses the schema package name.")]
    include!(concat!(
        env!("OUT_DIR"),
        "/buffa-data-reference/iwa_data_reference_buffa_protos.rs"
    ));
}

#[doc(hidden)]
pub mod buffa_theme_archive_generated {
    #![allow(non_snake_case, reason = "Buffa uses the schema package name.")]
    include!(concat!(
        env!("OUT_DIR"),
        "/buffa-theme-archive/iwa_theme_archive_buffa_protos.rs"
    ));
}

#[doc(hidden)]
pub mod buffa_text_storage_generated {
    #![allow(non_snake_case, reason = "Buffa uses the schema package name.")]
    include!(concat!(
        env!("OUT_DIR"),
        "/buffa-text-storage/iwa_text_storage_buffa_protos.rs"
    ));
}

#[doc(hidden)]
pub mod buffa_comment_storage_generated {
    #![allow(non_snake_case, reason = "Buffa uses the schema package name.")]
    #![allow(elided_lifetimes_in_paths, reason = "Buffa elides view lifetimes.")]
    include!(concat!(
        env!("OUT_DIR"),
        "/buffa-numbers-comment-storage/iwa_comment_storage_buffa_protos.rs"
    ));
}

#[doc(hidden)]
pub mod buffa_annotation_author_generated {
    #![allow(non_snake_case, reason = "Buffa uses the schema package name.")]
    #![allow(elided_lifetimes_in_paths, reason = "Buffa elides view lifetimes.")]
    include!(concat!(
        env!("OUT_DIR"),
        "/buffa-annotation-author/iwa_annotation_author_buffa_protos.rs"
    ));
}

#[doc(hidden)]
pub mod buffa_group_node_category_generated {
    #![allow(non_snake_case, reason = "Buffa uses the schema package name.")]
    include!(concat!(
        env!("OUT_DIR"),
        "/buffa-group-node-category/iwa_group_node_category_buffa_protos.rs"
    ));
}

#[doc(hidden)]
pub mod buffa_keynote_document_generated {
    #![allow(non_snake_case, reason = "Buffa uses the schema package name.")]
    #![allow(elided_lifetimes_in_paths, reason = "Buffa elides view lifetimes.")]
    include!(concat!(
        env!("OUT_DIR"),
        "/buffa-keynote-document/iwa_keynote_document_buffa_protos.rs"
    ));
}

#[doc(hidden)]
pub mod buffa_keynote_chart_caption_generated {
    #![allow(non_snake_case, reason = "Buffa uses the schema package name.")]
    #![allow(elided_lifetimes_in_paths, reason = "Buffa elides view lifetimes.")]
    include!(concat!(
        env!("OUT_DIR"),
        "/buffa-keynote-chart-caption/iwa_keynote_chart_caption_buffa_protos.rs"
    ));
}

#[doc(hidden)]
pub mod buffa_keynote_movie_caption_generated {
    #![allow(non_snake_case, reason = "Buffa uses the schema package name.")]
    #![allow(elided_lifetimes_in_paths, reason = "Buffa elides view lifetimes.")]
    include!(concat!(
        env!("OUT_DIR"),
        "/buffa-keynote-movie-caption/iwa_keynote_movie_caption_buffa_protos.rs"
    ));
}

#[doc(hidden)]
pub mod buffa_movie_playback_generated {
    #![allow(non_snake_case, reason = "Buffa uses the schema package name.")]
    include!(concat!(
        env!("OUT_DIR"),
        "/buffa-movie-playback/iwa_movie_playback_buffa_protos.rs"
    ));
}

#[doc(hidden)]
pub mod buffa_image_adjustments_generated {
    #![allow(non_snake_case, reason = "Buffa uses the schema package name.")]
    #![allow(elided_lifetimes_in_paths, reason = "Buffa elides view lifetimes.")]
    include!(concat!(
        env!("OUT_DIR"),
        "/buffa-image-adjustments/iwa_image_adjustments_buffa_protos.rs"
    ));
}

#[doc(hidden)]
pub mod buffa_keynote_movie_geometry_generated {
    #![allow(non_snake_case, reason = "Buffa uses the schema package name.")]
    #![allow(elided_lifetimes_in_paths, reason = "Buffa elides view lifetimes.")]
    include!(concat!(
        env!("OUT_DIR"),
        "/buffa-keynote-movie-geometry/iwa_keynote_movie_geometry_buffa_protos.rs"
    ));
}

#[doc(hidden)]
pub mod buffa_keynote_media_properties_generated {
    #![allow(non_snake_case, reason = "Buffa uses the schema package name.")]
    #![allow(elided_lifetimes_in_paths, reason = "Buffa elides view lifetimes.")]
    include!(concat!(
        env!("OUT_DIR"),
        "/buffa-keynote-media-properties/iwa_keynote_media_properties_buffa_protos.rs"
    ));
}

#[doc(hidden)]
pub mod buffa_keynote_media_lifecycle_generated {
    #![allow(non_snake_case, reason = "Buffa uses the schema package name.")]
    #![allow(elided_lifetimes_in_paths, reason = "Buffa elides view lifetimes.")]
    include!(concat!(
        env!("OUT_DIR"),
        "/buffa-keynote-media-lifecycle/iwa_keynote_media_lifecycle_buffa_protos.rs"
    ));
}

#[doc(hidden)]
pub mod buffa_keynote_media_creation_generated {
    #![allow(non_snake_case, reason = "Buffa uses the schema package name.")]
    #![allow(elided_lifetimes_in_paths, reason = "Buffa elides view lifetimes.")]
    include!(concat!(
        env!("OUT_DIR"),
        "/buffa-keynote-media-creation/iwa_keynote_media_creation_buffa_protos.rs"
    ));
}

#[doc(hidden)]
pub mod buffa_keynote_shape_creation_generated {
    #![allow(non_snake_case, reason = "Buffa uses the schema package name.")]
    #![allow(elided_lifetimes_in_paths, reason = "Buffa elides view lifetimes.")]
    include!(concat!(
        env!("OUT_DIR"),
        "/buffa-keynote-shape-creation/iwa_keynote_shape_creation_buffa_protos.rs"
    ));
}

#[doc(hidden)]
pub mod buffa_keynote_build_creation_generated {
    #![allow(non_snake_case, reason = "Buffa uses the schema package name.")]
    #![allow(elided_lifetimes_in_paths, reason = "Buffa elides view lifetimes.")]
    include!(concat!(
        env!("OUT_DIR"),
        "/buffa-keynote-build-creation/iwa_keynote_build_creation_buffa_protos.rs"
    ));
}

#[doc(hidden)]
pub mod buffa_keynote_chart_title_generated {
    #![allow(non_snake_case, reason = "Buffa uses the schema package name.")]
    include!(concat!(
        env!("OUT_DIR"),
        "/buffa-keynote-chart-title/iwa_keynote_chart_title_buffa_protos.rs"
    ));
}

#[doc(hidden)]
pub mod buffa_keynote_chart_legend_generated {
    #![allow(non_snake_case, reason = "Buffa uses the schema package name.")]
    include!(concat!(
        env!("OUT_DIR"),
        "/buffa-keynote-chart-legend/iwa_keynote_chart_legend_buffa_protos.rs"
    ));
}

#[doc(hidden)]
pub mod buffa_chart_arrangement_generated {
    #![allow(non_snake_case, reason = "Buffa uses the schema package name.")]
    #![allow(elided_lifetimes_in_paths, reason = "Buffa elides view lifetimes.")]
    include!(concat!(
        env!("OUT_DIR"),
        "/buffa-chart-arrangement/iwa_chart_arrangement_buffa_protos.rs"
    ));
}

#[doc(hidden)]
pub mod buffa_chart_metadata_generated {
    #![allow(non_snake_case, reason = "Buffa uses the schema package name.")]
    #![allow(elided_lifetimes_in_paths, reason = "Buffa elides view lifetimes.")]
    include!(concat!(
        env!("OUT_DIR"),
        "/buffa-chart-metadata/iwa_chart_metadata_buffa_protos.rs"
    ));
}

#[doc(hidden)]
pub mod buffa_chart_data_generated {
    #![allow(non_snake_case, reason = "Buffa uses the schema package name.")]
    include!(concat!(
        env!("OUT_DIR"),
        "/buffa-chart-data/iwa_chart_data_buffa_protos.rs"
    ));
}

#[doc(hidden)]
pub mod buffa_keynote_chart_axis_title_generated {
    #![allow(non_snake_case, reason = "Buffa uses the schema package name.")]
    include!(concat!(
        env!("OUT_DIR"),
        "/buffa-keynote-chart-axis-title/iwa_keynote_chart_axis_title_buffa_protos.rs"
    ));
}

#[doc(hidden)]
pub mod buffa_keynote_chart_axis_value_settings_generated {
    #![allow(non_snake_case, reason = "Buffa uses the schema package name.")]
    #![allow(elided_lifetimes_in_paths, reason = "Buffa elides view lifetimes.")]
    include!(concat!(
        env!("OUT_DIR"),
        "/buffa-keynote-chart-axis-value-settings/iwa_keynote_chart_axis_value_settings_buffa_protos.rs"
    ));
}

#[doc(hidden)]
pub mod buffa_keynote_placeholder_text_generated {
    #![allow(non_snake_case, reason = "Buffa uses the schema package name.")]
    #![allow(elided_lifetimes_in_paths, reason = "Buffa elides view lifetimes.")]
    include!(concat!(
        env!("OUT_DIR"),
        "/buffa-keynote-placeholder-text/iwa_keynote_placeholder_text_buffa_protos.rs"
    ));
}

#[doc(hidden)]
pub mod buffa_keynote_speaker_notes_generated {
    #![allow(non_snake_case, reason = "Buffa uses the schema package name.")]
    #![allow(elided_lifetimes_in_paths, reason = "Buffa elides view lifetimes.")]
    include!(concat!(
        env!("OUT_DIR"),
        "/buffa-keynote-speaker-notes/iwa_keynote_speaker_notes_buffa_protos.rs"
    ));
}

#[doc(hidden)]
pub mod buffa_keynote_slide_drawables_generated {
    #![allow(non_snake_case, reason = "Buffa uses the schema package name.")]
    #![allow(elided_lifetimes_in_paths, reason = "Buffa elides view lifetimes.")]
    include!(concat!(
        env!("OUT_DIR"),
        "/buffa-keynote-slide-drawables/iwa_keynote_slide_drawables_buffa_protos.rs"
    ));
}

#[doc(hidden)]
pub mod buffa_keynote_slide_number_generated {
    #![allow(non_snake_case, reason = "Buffa uses the schema package name.")]
    #![allow(elided_lifetimes_in_paths, reason = "Buffa elides view lifetimes.")]
    include!(concat!(
        env!("OUT_DIR"),
        "/buffa-keynote-slide-number/iwa_keynote_slide_number_buffa_protos.rs"
    ));
}

#[doc(hidden)]
pub mod buffa_number_attachment_generated {
    #![allow(non_snake_case, reason = "Buffa uses the schema package name.")]
    #![allow(elided_lifetimes_in_paths, reason = "Buffa elides view lifetimes.")]
    include!(concat!(
        env!("OUT_DIR"),
        "/buffa-number-attachment/iwa_number_attachment_buffa_protos.rs"
    ));
}

#[doc(hidden)]
pub mod buffa_keynote_soundtrack_settings_generated {
    #![allow(non_snake_case, reason = "Buffa uses the schema package name.")]
    include!(concat!(
        env!("OUT_DIR"),
        "/buffa-keynote-soundtrack-settings/iwa_keynote_soundtrack_settings_buffa_protos.rs"
    ));
}

#[doc(hidden)]
pub mod buffa_numbers_sheet_order_generated {
    #![allow(non_snake_case, reason = "Buffa uses the schema package name.")]
    include!(concat!(
        env!("OUT_DIR"),
        "/buffa-numbers-sheet-order/iwa_numbers_sheet_order_buffa_protos.rs"
    ));
}

#[doc(hidden)]
pub mod buffa_pages_drawable_order_generated {
    #![allow(non_snake_case, reason = "Buffa uses the schema package name.")]
    include!(concat!(
        env!("OUT_DIR"),
        "/buffa-pages-drawable-order/iwa_pages_drawable_order_buffa_protos.rs"
    ));
}

#[doc(hidden)]
pub mod buffa_numbers_table_title_generated {
    #![allow(non_snake_case, reason = "Buffa uses the schema package name.")]
    include!(concat!(
        env!("OUT_DIR"),
        "/buffa-numbers-table-title/iwa_numbers_table_title_buffa_protos.rs"
    ));
}

#[doc(hidden)]
pub mod buffa_numbers_table_cell_storage_generated {
    #![allow(non_snake_case, reason = "Buffa uses the schema package name.")]
    include!(concat!(
        env!("OUT_DIR"),
        "/buffa-numbers-table-cell-storage/iwa_numbers_table_cell_storage_buffa_protos.rs"
    ));
}

#[doc(hidden)]
pub mod buffa_table_physical_sort_generated {
    #![allow(non_snake_case, reason = "Buffa uses the schema package name.")]
    include!(concat!(
        env!("OUT_DIR"),
        "/buffa-table-physical-sort/iwa_table_physical_sort_buffa_protos.rs"
    ));
}

#[doc(hidden)]
pub mod buffa_numbers_table_cell_pop_up_menu_generated {
    #![allow(non_snake_case, reason = "Buffa uses the schema package name.")]
    include!(concat!(
        env!("OUT_DIR"),
        "/buffa-numbers-table-cell-pop-up-menu/iwa_numbers_table_cell_pop_up_menu_buffa_protos.rs"
    ));
}

#[doc(hidden)]
pub mod buffa_numbers_table_cell_currency_format_generated {
    #![allow(non_snake_case, reason = "Buffa uses the schema package name.")]
    include!(concat!(
        env!("OUT_DIR"),
        "/buffa-numbers-table-cell-currency-format/iwa_numbers_table_cell_currency_format_buffa_protos.rs"
    ));
}

#[doc(hidden)]
pub mod buffa_numbers_table_cell_fraction_format_generated {
    #![allow(non_snake_case, reason = "Buffa uses the schema package name.")]
    include!(concat!(
        env!("OUT_DIR"),
        "/buffa-numbers-table-cell-fraction-format/iwa_numbers_table_cell_fraction_format_buffa_protos.rs"
    ));
}

#[doc(hidden)]
pub mod buffa_numbers_table_cell_text_format_generated {
    #![allow(non_snake_case, reason = "Buffa uses the schema package name.")]
    include!(concat!(
        env!("OUT_DIR"),
        "/buffa-numbers-table-cell-text-format/iwa_numbers_table_cell_text_format_buffa_protos.rs"
    ));
}

#[doc(hidden)]
pub mod buffa_numbers_table_cell_date_time_format_generated {
    #![allow(non_snake_case, reason = "Buffa uses the schema package name.")]
    include!(concat!(
        env!("OUT_DIR"),
        "/buffa-numbers-table-cell-date-time-format/iwa_numbers_table_cell_date_time_format_buffa_protos.rs"
    ));
}

#[doc(hidden)]
pub mod buffa_numbers_table_cell_custom_format_generated {
    #![allow(non_snake_case, reason = "Buffa uses the schema package name.")]
    include!(concat!(
        env!("OUT_DIR"),
        "/buffa-numbers-table-cell-custom-format/iwa_numbers_table_cell_custom_format_buffa_protos.rs"
    ));
}

#[doc(hidden)]
pub mod buffa_numbers_table_cell_duration_format_generated {
    #![allow(non_snake_case, reason = "Buffa uses the schema package name.")]
    include!(concat!(
        env!("OUT_DIR"),
        "/buffa-numbers-table-cell-duration-format/iwa_numbers_table_cell_duration_format_buffa_protos.rs"
    ));
}

#[doc(hidden)]
pub mod buffa_numbers_table_cell_dependency_generated {
    #![allow(non_snake_case, reason = "Buffa uses the schema package name.")]
    include!(concat!(
        env!("OUT_DIR"),
        "/buffa-numbers-table-cell-dependency/iwa_numbers_table_cell_dependency_buffa_protos.rs"
    ));
}

/// Hidden lazy-view roots for raw-preserving PackageMetadata publication.
#[doc(hidden)]
pub mod buffa_package_metadata_generated {
    #![allow(non_snake_case, reason = "Buffa uses the schema package name.")]
    include!(concat!(
        env!("OUT_DIR"),
        "/buffa-package-metadata/iwa_package_metadata_buffa_protos.rs"
    ));
}

/// Hidden Buffa scalar views for PackageMetadata media lifecycle records.
///
/// The generated projection intentionally contains no repeated fields.  The
/// handwritten media codec streams DataInfo and ComponentDataReference owner
/// records directly from the caller-owned source bytes and uses these views
/// only as schema/parity oracles.
#[doc(hidden)]
pub mod buffa_package_metadata_media_generated {
    #![allow(non_snake_case, reason = "Buffa uses the schema package name.")]
    #![allow(elided_lifetimes_in_paths, reason = "Buffa elides view lifetimes.")]
    include!(concat!(
        env!("OUT_DIR"),
        "/buffa-package-metadata-media/iwa_package_metadata_media_buffa_protos.rs"
    ));
}

#[doc(hidden)]
pub mod buffa_formula_generated {
    #![allow(non_snake_case, reason = "Buffa uses the schema package name.")]
    include!(concat!(
        env!("OUT_DIR"),
        "/buffa-formula/iwa_formula_buffa_protos.rs"
    ));
}

#[doc(hidden)]
pub mod buffa_table_info_generated {
    #![allow(non_snake_case, reason = "Buffa uses the schema package name.")]
    #![allow(elided_lifetimes_in_paths, reason = "Buffa elides view lifetimes.")]
    include!(concat!(
        env!("OUT_DIR"),
        "/buffa-table-info/iwa_table_info_buffa_protos.rs"
    ));
}

#[doc(hidden)]
pub mod buffa_keynote_show_generated {
    #![allow(non_snake_case, reason = "Buffa uses the schema package name.")]
    #![allow(elided_lifetimes_in_paths, reason = "Buffa elides view lifetimes.")]
    include!(concat!(
        env!("OUT_DIR"),
        "/buffa-keynote-show/iwa_keynote_show_buffa_protos.rs"
    ));
}

#[doc(hidden)]
pub mod buffa_keynote_theme_generated {
    #![allow(non_snake_case, reason = "Buffa uses the schema package name.")]
    #![allow(elided_lifetimes_in_paths, reason = "Buffa elides view lifetimes.")]
    include!(concat!(
        env!("OUT_DIR"),
        "/buffa-keynote-theme/iwa_keynote_theme_buffa_protos.rs"
    ));
}

#[doc(hidden)]
pub mod buffa_pages_section_generated {
    #![allow(non_snake_case, reason = "Buffa uses the schema package name.")]
    #![allow(elided_lifetimes_in_paths, reason = "Buffa elides view lifetimes.")]
    include!(concat!(
        env!("OUT_DIR"),
        "/buffa-pages-section/iwa_pages_section_buffa_protos.rs"
    ));
}

#[doc(hidden)]
pub mod buffa_pages_section_background_generated {
    #![allow(non_snake_case, reason = "Buffa uses the schema package name.")]
    #![allow(elided_lifetimes_in_paths, reason = "Buffa elides view lifetimes.")]
    include!(concat!(
        env!("OUT_DIR"),
        "/buffa-pages-section-background/iwa_pages_section_background_buffa_protos.rs"
    ));
}

#[doc(hidden)]
pub mod buffa_pages_body_generated {
    #![allow(non_snake_case, reason = "Buffa uses the schema package name.")]
    #![allow(elided_lifetimes_in_paths, reason = "Buffa elides view lifetimes.")]
    include!(concat!(
        env!("OUT_DIR"),
        "/buffa-pages-body/iwa_pages_body_buffa_protos.rs"
    ));
}

#[doc(hidden)]
pub mod buffa_pages_hidden_state_generated {
    #![allow(non_snake_case, reason = "Buffa uses the schema package name.")]
    include!(concat!(
        env!("OUT_DIR"),
        "/buffa-pages-hidden-state/iwa_pages_hidden_state_buffa_protos.rs"
    ));
}

#[doc(hidden)]
pub mod buffa_pages_media_generated {
    #![allow(non_snake_case, reason = "Buffa uses the schema package name.")]
    include!(concat!(
        env!("OUT_DIR"),
        "/buffa-pages-media/iwa_pages_media_buffa_protos.rs"
    ));
}

#[doc(hidden)]
pub mod buffa_drawable_parent_generated {
    #![allow(non_snake_case, reason = "Buffa uses the schema package name.")]
    #![allow(elided_lifetimes_in_paths, reason = "Buffa elides view lifetimes.")]
    include!(concat!(
        env!("OUT_DIR"),
        "/buffa-drawable-parent/iwa_drawable_parent_buffa_protos.rs"
    ));
}

#[doc(hidden)]
pub mod buffa_drawable_container_generated {
    #![allow(non_snake_case, reason = "Buffa uses the schema package name.")]
    #![allow(elided_lifetimes_in_paths, reason = "Buffa elides view lifetimes.")]
    include!(concat!(
        env!("OUT_DIR"),
        "/buffa-drawable-container/iwa_drawable_container_buffa_protos.rs"
    ));
}

#[doc(hidden)]
pub mod buffa_pages_movie_caption_generated {
    #![allow(non_snake_case, reason = "Buffa uses the schema package name.")]
    #![allow(elided_lifetimes_in_paths, reason = "Buffa elides view lifetimes.")]
    include!(concat!(
        env!("OUT_DIR"),
        "/buffa-pages-movie-caption/iwa_pages_movie_caption_buffa_protos.rs"
    ));
}

#[doc(hidden)]
pub mod buffa_pages_footnote_generated {
    #![allow(non_snake_case, reason = "Buffa uses the schema package name.")]
    #![allow(elided_lifetimes_in_paths, reason = "Buffa elides view lifetimes.")]
    include!(concat!(
        env!("OUT_DIR"),
        "/buffa-pages-footnote/iwa_pages_footnote_buffa_protos.rs"
    ));
}

#[doc(hidden)]
pub mod buffa_pages_footnote_marker_generated {
    #![allow(non_snake_case, reason = "Buffa uses the schema package name.")]
    include!(concat!(
        env!("OUT_DIR"),
        "/buffa-pages-footnote-marker/iwa_pages_footnote_marker_buffa_protos.rs"
    ));
}

#[doc(hidden)]
pub mod buffa_numbers_names_generated {
    #![allow(non_snake_case, reason = "Buffa uses the schema package name.")]
    #![allow(elided_lifetimes_in_paths, reason = "Buffa elides view lifetimes.")]
    include!(concat!(
        env!("OUT_DIR"),
        "/buffa-numbers-names/iwa_numbers_names_buffa_protos.rs"
    ));
}

#[doc(hidden)]
pub mod buffa_numbers_table_header_settings_generated {
    #![allow(non_snake_case, reason = "Buffa uses the schema package name.")]
    include!(concat!(
        env!("OUT_DIR"),
        "/buffa-numbers-table-header-settings/iwa_numbers_table_header_settings_buffa_protos.rs"
    ));
}

#[doc(hidden)]
pub mod buffa_numbers_table_sort_order_generated {
    #![allow(non_snake_case, reason = "Buffa uses the schema package name.")]
    include!(concat!(
        env!("OUT_DIR"),
        "/buffa-numbers-table-sort-order/iwa_numbers_table_sort_order_buffa_protos.rs"
    ));
}

#[doc(hidden)]
pub mod buffa_keynote_slide_transition_generated {
    #![allow(non_snake_case, reason = "Buffa uses the schema package name.")]
    #![allow(elided_lifetimes_in_paths, reason = "Buffa elides view lifetimes.")]
    include!(concat!(
        env!("OUT_DIR"),
        "/buffa-keynote-slide-transition/iwa_keynote_slide_transition_buffa_protos.rs"
    ));
}

#[doc(hidden)]
pub mod buffa_keynote_slide_background_generated {
    #![allow(non_snake_case, reason = "Buffa uses the schema package name.")]
    #![allow(elided_lifetimes_in_paths, reason = "Buffa elides view lifetimes.")]
    include!(concat!(
        env!("OUT_DIR"),
        "/buffa-keynote-slide-background/iwa_keynote_slide_background_buffa_protos.rs"
    ));
}

// Keep only schema modules with current workspace consumers at the crate root.
// The generated collaboration/change-set modules (`*_sos`) and `tsck` remain
// available to the generated messages for wire-schema completeness, but do
// not form part of the supported raw-protobuf surface.
pub use generated::{kn, tn, tp, tsa, tsce, tsch, tsd, tsk, tsp, tss, tst, tswp};

#[cfg(test)]
mod tests;
