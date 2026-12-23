#![forbid(unsafe_code)]

//! Handwritten codecs for individual iWork IWA records.
//!
//! The [`text`] family handles [hyperlink fields](text::hyperlink) and
//! [number attachments](text::number_attachment) shared by Pages, Numbers
//! and Keynote. The schema and generated views live in `litchi-iwa-protos`.

pub mod chart;
pub mod drawable;
pub mod text;
pub mod theme;

// Each deferred fragment costs one slice and at least two input bytes.
// The schema build checks that these are the only lazy-view charges.
const fn lazy_view_element_memory_limit(max_message_bytes: usize) -> usize {
    (max_message_bytes / 2).saturating_mul(size_of::<&[u8]>())
}
