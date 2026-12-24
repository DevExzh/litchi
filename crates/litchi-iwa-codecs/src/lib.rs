#![forbid(unsafe_code)]

//! Handwritten codecs for individual iWork IWA records.
//!
//! Pages, Numbers and Keynote share the following record families.
//!
//! - `archive` handles archive headers.
//! - [`package`] handles the metadata registry and media records.
//! - [`text`] handles [hyperlinks](text::hyperlink), [number attachments](text::number_attachment),
//!   `storage`, `annotation_author` and `comment_storage`, including comment lifecycle operations.
//! - [`drawable`] handles `parent`, `container`, `image_adjustments`, `movie_playback`,
//!   `movie_caption`, `shape_properties` and `shape_style`.
//! - [`chart`] handles `style`, `arrangement`, `metadata`, `data`, and `grid_creation`,
//!   along with `axis_value_settings`, `axis_title`, `title`, `legend`, `caption`,
//!   and `caption_graph`.
//! - [`table`] handles `info`, `model_discovery`, `appearance`, `title`, `header_settings`,
//!   `hidden_state`, `group_node_category`, `sort_order`, `physical_sort`, `formula`, `merge_formula`,
//!   `dimension` and `cells` (storage, dependency, controls, pop-up menus and formats).
//! - [`theme`] handles the [theme archive](theme::archive) and its `presets`.
//!
//! [Numbers](numbers) also handles sheet and table `names`, `sheet_order` and the `custom_format` registry.
//!
//! [Keynote](keynote) also has presentation codecs (`document`, `show`, `soundtrack_settings`
//! and `theme`), slide codecs (`slide_background`, `slide_drawables`, `slide_number`,
//! `slide_transition`, `placeholder_text` and `speaker_notes`), media codecs (`media`,
//! `media_properties`, `media_lifecycle`, `movie_caption` and `movie_geometry`), and
//! creation codecs (`build_creation`, `media_creation` and `shape_creation`).
//!
//! [Pages](pages) has document codecs (`body`, `page_layout` and `document_settings`),
//! section codecs (`section`, `section_background` and `header_footer`), footnote codecs
//! (`footnote`, `footnote_marker` and `footnote_graph`), and `drawable_order` and `media`.
//!
//! The schema and generated views live in `litchi-iwa-protos`.

#[doc(hidden)]
pub mod archive;

pub mod chart;
pub mod drawable;
mod fill;
mod input;
pub mod keynote;
pub mod numbers;
pub mod package;
pub mod pages;
mod scalar;
pub mod table;
pub mod text;
pub mod theme;

// Each deferred fragment costs one slice and at least two input bytes.
// The schema build checks that these are the only lazy-view charges.
const fn lazy_view_element_memory_limit(max_message_bytes: usize) -> usize {
    (max_message_bytes / 2).saturating_mul(size_of::<&[u8]>())
}
