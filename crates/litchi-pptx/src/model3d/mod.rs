//! Contextual `PresentationML` 3D-model ownership.
//!
//! The shared [`litchi_drawingml::model3d`] grammar owns the `am3d:model3d`
//! sequence and its bounded inert children.  This module adds the PPTX
//! graphic-frame anchor, OPC relationship policy, opaque GLB/image resources,
//! and atomic slide-level CRUD without exposing relationship IDs or part
//! names through the ordinary facade.

pub mod codec;
mod fit;
pub use fit::Fit;
mod glb;
pub mod model;
pub(crate) mod package;
pub mod validation;

#[cfg(test)]
mod tests;

pub use model::{Asset, Data, Link, Model, Preview, Scene, Shape, Unknown};
mod edit;
pub use edit::{Commit, Diagnostics, Edit, Error, LimitKind, Patch};

/// The `a:graphicData/@uri` value used by a `PresentationML` 3D model frame.
pub const GRAPHIC_URI: &str = litchi_drawingml::model3d::NAMESPACE;

/// Relationship type used by Office for a model3d binary asset.
pub const MODEL_RELATIONSHIP: &str =
    "http://schemas.microsoft.com/office/2017/06/relationships/model3d";
/// Content type used by Office for an embedded glTF binary model.
pub(crate) const MODEL_CONTENT_TYPE: &str = "model/gltf.binary";

pub(crate) fn is_model_content_type(value: &str) -> bool {
    matches!(value, MODEL_CONTENT_TYPE | "model/gltf-binary")
}

pub(crate) const MAX_SLIDE_XML_BYTES: usize = 64 * 1024 * 1024;
pub(crate) const MAX_MODELS_PER_SLIDE: usize = 4_096;
pub(crate) const MAX_SHAPES_PER_SLIDE: usize = 100_000;
pub(crate) const MAX_MODEL_BYTES: usize = 64 * 1024 * 1024;
pub(crate) const MAX_PREVIEW_BYTES: usize = 32 * 1024 * 1024;
pub(crate) const MAX_TOTAL_PAYLOAD_BYTES: usize = 96 * 1024 * 1024;
pub(crate) const MAX_LINK_BYTES: usize = 16 * 1024;
pub(crate) const MAX_XML_DEPTH: usize = 256;

/// A model frame before markup compatibility selects its picture fallback.
#[derive(Debug, Default, Clone)]
#[non_exhaustive]
pub struct Frame {
    pub(crate) transform: std::ops::Range<usize>,
    pub(crate) lighting: std::ops::Range<usize>,
    /// Extent of the model's camera viewport in EMUs.
    pub viewport: Option<i64>,
    /// Description on the graphic frame, falling back to the compatibility picture.
    pub alt: Option<String>,
    /// X, Y and Z rotation in 60,000ths of a degree.
    pub rotation: [Option<i32>; 3],
    /// Slide relationship of the embedded GLB.
    pub asset: Option<String>,
    /// Slide relationship of the renderer's raster preview.
    pub preview: Option<String>,
    /// Slide relationship of the fallback image.
    pub fallback: Option<String>,
    /// Multiple choices, incomplete geometry or inconsistent owner identifiers.
    pub ambiguous: bool,
}

/// Media for a 3D model or its compatibility picture.
#[derive(Debug, Clone)]
#[non_exhaustive]
pub enum Source {
    /// Store a new binary resource.
    Embed(crate::media_parts::Resource),
    /// Reference media already embedded in the presentation.
    Part(litchi_opc::PackURI),
}

/// Edits to a 3D model and its fallback picture. Omitted values are retained.
#[derive(Debug, Default)]
pub struct Change {
    /// Description of both representations. Use `Some(None)` to clear.
    pub alt: Option<Option<String>>,
    /// X, Y, width and height in EMUs.
    pub bounds: [Option<i64>; 4],
    /// Name of both representations.
    pub name: Option<String>,
    /// X, Y and Z angles in 60,000ths of a degree.
    pub rotation: [Option<i32>; 3],
    /// Original viewport for replay of a custom zoom.
    pub viewport: Option<i64>,
    /// Embedded GLB model.
    pub src: Option<Source>,
    /// Raster and compatibility picture.
    pub preview: Option<Source>,
}

/// Check the GLB container, JSON and embedded resources without decoding meshes.
#[must_use]
pub fn is_glb(bytes: &[u8]) -> bool {
    Fit::read(bytes).is_ok()
}

/// Scale the camera with the short side while retaining the user's zoom.
pub(crate) fn resized(value: i64, before: i64, after: i64) -> Option<i64> {
    if before <= 0 || after <= 0 {
        return None;
    }
    let n = (i128::from(value) * i128::from(after) + i128::from(before) / 2) / i128::from(before);
    i64::try_from(n)
        .ok()
        .filter(|v| (1..=litchi_drawingml::coordinate::MAX_EMU).contains(v))
}

/// Return a replacement only if the view changes. Name the axis that
/// changes the short side so warning mode can still apply the other edit.
pub(crate) fn resize_viewport(
    old: Option<i64>,
    [w, h]: [i64; 2],
    [width, height]: [i64; 2],
) -> crate::Result<Option<i64>> {
    if w.min(h) == width.min(height) {
        return Ok(None);
    }
    let value = old
        .and_then(|v| resized(v, w.min(h), width.min(height)))
        .ok_or_else(|| {
            Error::refused(
                litchi_core::edit::RefusalKind::UnsupportedProperty,
                if width.min(h) != w.min(h) {
                    "width"
                } else {
                    "height"
                },
                "The model's camera viewport is missing or out of range. Resize it in PowerPoint.",
            )
        })?;
    Ok(Some(value).filter(|v| Some(*v) != old))
}
