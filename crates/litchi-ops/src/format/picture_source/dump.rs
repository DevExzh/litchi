//! Bounded access to native and preview images during dump.
use base64::{Engine as _, engine::general_purpose::STANDARD};
use litchi_opc::{OpcPackage, PackURI, PartData, SourceBackedPackage};

pub(crate) enum Parts<'a> {
    Eager(&'a OpcPackage),
    Source(&'a SourceBackedPackage),
}

pub(crate) enum Image<'a> {
    Borrowed(&'a [u8]),
    Shared(PartData),
}

impl Image<'_> {
    pub(crate) fn bytes(&self) -> &[u8] {
        match self {
            Self::Borrowed(bytes) => bytes,
            Self::Shared(data) => data.as_bytes(),
        }
    }
}

impl Parts<'_> {
    pub(crate) fn image(&self, name: &PackURI, limit: usize) -> Option<Image<'_>> {
        match self {
            Self::Eager(package) => {
                if package.part_metadata(name)?.payload_len().ok()? > limit {
                    return None;
                }
                let part = package.get_part(name).ok()?;
                part.ensure_payload().ok()?;
                Some(Image::Borrowed(part.blob()))
            },
            Self::Source(package) => {
                let part = package.part(name).ok()?;
                if part.declared_uncompressed_size().ok()? > limit as u64 {
                    return None;
                }
                Some(Image::Shared(part.data().ok()?))
            },
        }
    }
}

#[inline(never)]
pub(crate) fn encode(data: &[u8], mime: &str) -> String {
    let mut result = format!("data:{mime};base64,");
    STANDARD.encode_string(data, &mut result);
    result
}

// Leave room in a single patch for the base64 expansion and frame properties.
pub(crate) const MAX_SOURCE: usize = 3 * 1024 * 1024 - 8192;

#[cfg(feature = "xlsx")]
pub(crate) struct WorksheetPicture {
    pub(crate) original: Option<String>,
    pub(crate) preview: Option<String>,
    pub(crate) reserved: usize,
    pub(crate) ordinal: usize,
}

pub(crate) const SOURCE: &str = "SVG source";
pub(crate) const PREVIEW: &str = "original SVG raster fallback";
