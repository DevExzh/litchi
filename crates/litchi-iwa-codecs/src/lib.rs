#![forbid(unsafe_code)]

//! Handwritten codecs for individual iWork IWA records.
//!
//! Pages, Numbers and Keynote share the following record families.
//!
//! - [`text`] handles [hyperlinks](text::hyperlink), [number attachments](text::number_attachment),
//!   `annotation_author` and `comment_storage`, including comment lifecycle operations.
//! - [`drawable`] handles `parent`, `container`, `image_adjustments`, `movie_playback`,
//!   `shape_properties` and `shape_style`.
//! - [`chart`] handles shared chart `style` archives.
//! - [`theme`] handles the [theme archive](theme::archive) and its `presets`.
//!
//! The schema and generated views live in `litchi-iwa-protos`.

pub mod chart;
pub mod drawable;
pub mod text;
pub mod theme;

// Each deferred fragment costs one slice and at least two input bytes.
// The schema build checks that these are the only lazy-view charges.
const fn lazy_view_element_memory_limit(max_message_bytes: usize) -> usize {
    (max_message_bytes / 2).saturating_mul(size_of::<&[u8]>())
}
