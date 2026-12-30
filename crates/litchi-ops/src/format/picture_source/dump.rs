//! Bounded access to native and preview images during dump.
use litchi_ooxml_common::picture::TRANSPARENT_PNG;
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

    // A larger preview already differs by size. Never inflate it just to warn.
    pub(crate) fn loses_preview(&self, name: &PackURI) -> bool {
        self.image(name, TRANSPARENT_PNG.len())
            .is_none_or(|image| image.bytes() != TRANSPARENT_PNG)
    }
}

pub(crate) const SOURCE: &str = "SVG source";
pub(crate) const PREVIEW: &str = "original SVG raster fallback";
