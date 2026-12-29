//! Atomic semantic transactions over an opened presentation.
//!
//! One immutable root composes slide/text/notes edits with common, grouped, and
//! endpoint-closed connector shape transfer; picture-part creation/removal;
//! ordinary charts, media, table styles, legacy/modern comments and typed
//! extensions; master/layout authoring; and dependency relationship transfer.
//! Publication uses an exact finite OPC resource patch and classifies shape
//! transfer refusals before mutation.

mod append;
mod chunks;
pub(crate) mod copy_plan;
pub(crate) mod cross_copy_plan;
mod enclosed_removal;
pub(crate) mod expanded;
mod geometry;
mod group_bounds;
mod insert;
mod limit;
mod mixed;
mod model;
mod new_slide;
mod patch;
mod properties;
mod removal_proof;
pub(crate) mod remove_plan;
pub(crate) mod sections;
mod slide_properties;
mod text_format;
mod transaction;
#[doc(hidden)]
pub use transaction::shape_batch::{ShapeAddition, ShapeBatch};
pub(crate) use transaction::transfer::{Mode as TransferMode, Transfer};
mod xml;

#[cfg(test)]
mod action_edit_tests;
#[cfg(test)]
mod action_extras_tests;
#[cfg(all(test, feature = "equation"))]
mod equation_edit_tests;
#[cfg(test)]
mod link_edit_tests;
#[cfg(test)]
mod mce_retention_tests;
#[cfg(all(test, feature = "equation"))]
mod ole_equation_edit_tests;
#[cfg(test)]
mod picture_edit_tests;
#[cfg(test)]
mod slide_root_memo_tests;
#[cfg(test)]
mod tests;
#[cfg(test)]
mod text_format_tests;
#[cfg(test)]
mod text_run_tests;
#[cfg(test)]
mod text_structure_tests;
#[cfg(test)]
mod transition_edit_tests;

/// The failure type of this transaction family.
///
/// The family reports the crate's [`crate::Error`]; resource refusals of the
/// family's own [`Limits`] use [`crate::Error::Limit`] with a
/// [`LimitKind`]. Splitting a focused error out of the crate error is
/// deferred.
pub use crate::Error;
pub use limit::{CodecLimitKind, LimitKind};
pub use model::{
    Limits, MAX_SHAPE_PROPERTIES_REPLACEMENTS, MAX_SHAPE_TEXT_REPLACEMENTS,
    ShapePropertiesReplacement, ShapeTextReplacement, Slide, Snapshot,
};
pub use patch::{Conflict, History, Patch, Resolution, ThreeWayPlan};

/// Configuration of a primary edit: the bounds of its [`Limits`]. The defaults
/// are the finite [`Limits::default`].
#[derive(Debug, Clone, Copy, Default, PartialEq, Eq)]
pub struct EditOptions {
    limits: Limits,
}

impl EditOptions {
    /// Select the edit's bounds.
    #[must_use]
    pub const fn limits(mut self, limits: Limits) -> Self {
        self.limits = limits;
        self
    }

    /// The edit's bounds.
    #[must_use]
    pub const fn limits_value(&self) -> Limits {
        self.limits
    }
}
pub(crate) use append::TextBoxCache;
pub(crate) use text_format::advance::sync_advance;
pub(crate) use text_format::guard as property_guard;
pub use text_format::inheritance::{TableTextStyles, TextStyle, TextStyles};
pub use text_format::shape_3d;
pub use text_format::{
    CellFill, CellMargin, CellStyle, CharacterFormat, DrawingFormat, FillImage, GlyphFormat,
    GlyphOutline, LinearGradient, ListStyle, MAX_FONT_SIZE, MAX_TYPEFACE_BYTES, MIN_FONT_SIZE,
    ParagraphFormat, PictureFill, RelativeRect, Rgb, ShapeFill, ShapeStyle, TextAssignment,
    TextBody, TextFrameFormat, TextProperties, TextTarget,
};
pub(crate) use text_format::{
    TextChange, stage_text_properties_with_limits, stage_text_property_chunks_with_limits,
    stage_text_structure_with_limits,
};
pub(crate) use transaction::inserted_location;
pub use transaction::{
    BackgroundEdit, Commit, Diagnostics, Edit, InsertedKind, MediaFile, MediaPlayback,
    MediaPlaybackChange, ModernCommentChange, OleFrameChange, PresentationSettings, SmartArtParts,
};

pub(crate) use chunks::{
    ChunkAdmission, admit_shape_property_chunks, admit_shape_text_chunks,
    stage_shape_property_chunks_admitted_with_limits, stage_shape_property_chunks_with_limits,
    stage_shape_text_chunks_admitted_with_limits, stage_shape_text_chunks_with_limits,
};
pub(crate) use enclosed_removal::{
    stage_enclosed_shape_removal_with_limits, validate_enclosed_removal_pair_with_limits,
};
pub(crate) use geometry::geometry_skeleton_with_limits;
#[cfg(test)]
pub(crate) use model::fingerprint_log;
pub(crate) use model::{
    PartDigests, capture_with_parent_digests_and_semantic_limits,
    capture_with_provenance_and_semantic_limits, package_fingerprint,
    package_fingerprint_with_memo,
};
pub(crate) use new_slide::{
    Planned as NewSlidePlaceholder, plan as plan_new_slide_placeholders,
    read_back_with_limits as read_back_new_slide, slide_xml_with_limits as new_slide_xml,
};
pub(crate) use patch::{apply_to_new_with_semantic_limits, apply_with_semantic_limits};
pub(crate) use properties::stage_shape_properties_with_limits;
pub(crate) use removal_proof::normalize_shape_removal_pair_with_limits;
pub(crate) use remove_plan::apply_patch_with_semantic_limits as apply_removal_patch_with_semantic_limits;
pub(crate) use remove_plan::{
    NON_POSITIONAL_EXTENSIONS, removal_layout_edge, validate_insertion_owner,
    validate_removal_presentation_owner, validate_removal_slide_surface,
};
pub(crate) use sections::SECTION_EXTENSION_URI;
pub(crate) use slide_properties::{
    normalize_slide_properties, slide_properties_skeleton, stage_common_slide_name,
    stage_slide_properties,
};
pub(crate) use transaction::{
    next_shape_id, rewrite_notes_body, text_box_output_bound, text_shape_fragment,
    validate_text_box_input, verify_notes_text,
};
pub(crate) use xml::{
    SingleTextCache, insert_slide_binding, reorder_slide_bindings, shape_text_skeleton_with_limits,
    stage_shape_removal_from, stage_shape_texts_with_limits, strip_appended_text_boxes_with_limits,
    try_shape_text_skeleton, validate_slide_bindings,
};
pub(crate) use xml::{
    remove_slide_binding, slide_binding_removal_spans, validate_slide_catalog_delta,
};

#[cfg(test)]
mod owner_commit_tests;

#[cfg(test)]
pub(crate) use transaction::text_box_fragment;
