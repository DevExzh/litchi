//! Contextual `PresentationML` 3D-model ownership.
//!
//! The shared [`litchi_drawingml::model3d`] grammar owns the `am3d:model3d`
//! sequence and its bounded inert children.  This module adds the PPTX
//! graphic-frame anchor, OPC relationship policy, opaque GLB/image resources,
//! and atomic slide-level CRUD without exposing relationship IDs or part
//! names through the ordinary facade.

pub mod codec;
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
    /// X, Y, width and height in EMUs.
    pub bounds: [Option<i64>; 4],
    /// Name of both representations.
    pub name: Option<String>,
    /// X, Y and Z angles in 60,000ths of a degree.
    pub rotation: [Option<i32>; 3],
    /// Embedded GLB model.
    pub src: Option<Source>,
    /// Raster and compatibility picture.
    pub preview: Option<Source>,
}

/// Check the binary glTF 2.0 header and chunk lengths without decoding meshes.
#[must_use]
pub fn is_glb(bytes: &[u8]) -> bool {
    let number = |b: &[u8]| u32::from_le_bytes([b[0], b[1], b[2], b[3]]) as usize;
    if bytes.len() < 24
        || !bytes.starts_with(b"glTF\x02\0\0\0")
        || number(&bytes[8..]) != bytes.len()
        || &bytes[16..20] != b"JSON"
    {
        return false;
    }
    let mut chunks = &bytes[12..];
    while !chunks.is_empty() {
        if chunks.len() < 8 {
            return false;
        }
        let len = number(chunks);
        if !len.is_multiple_of(4) || len > chunks.len() - 8 {
            return false;
        }
        chunks = &chunks[8 + len..];
    }
    let json = &bytes[20..20 + number(&bytes[12..])];
    json.iter().find(|b| !b.is_ascii_whitespace()) == Some(&b'{')
        && json.iter().rfind(|b| !b.is_ascii_whitespace()) == Some(&b'}')
}
