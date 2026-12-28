//! Share the physical slide catalog with an editor that can outlive its input file.

use super::{Package, SourceBackedPresentation};
use crate::Result;
use std::sync::Arc;

impl Package {
    /// Build an editor with a private copy of the physical ZIP for later saves.
    ///
    /// # Errors
    /// Returns source capture and editor admission errors.
    pub fn from_retained_presentation(presentation: &SourceBackedPresentation) -> Result<Self> {
        let inner = &presentation.inner;
        let mut package = inner.package.clone();
        package.retain_edit_source()?;
        Self::from_presentation(&SourceBackedPresentation {
            inner: Arc::new(super::super::SourceInner {
                scenes: super::super::scenes::SceneCache::for_package(&package),
                package,
                _presentation: inner._presentation.clone(),
                slides: inner.slides.clone(),
                limits: inner.limits,
                semantic_limits: inner.semantic_limits.clone(),
                tolerance: inner.tolerance.clone(),
                strict_slide_list: inner.strict_slide_list,
            }),
        })
    }

    /// The original read view underlying this editor, before any edits.
    #[must_use]
    pub fn source_presentation(&self) -> SourceBackedPresentation {
        SourceBackedPresentation {
            inner: Arc::clone(&self.source),
        }
    }
}

impl Package {
    /// The content type and uncompressed length of an embedded image or clip
    /// in the effective slide, including parts restored by an inverse patch.
    ///
    /// # Errors
    /// Returns an error for an invalid slide position or a stale source.
    pub fn slide_media_info(
        &self,
        position: litchi_core::Position,
        media: &crate::media_parts::Reference<'_>,
    ) -> Result<Option<(String, u64)>> {
        let package = self.effective()?;
        package.check()?;
        let key = package
            .order
            .get(position.get())
            .ok_or(crate::Error::SlideIndexOutOfBounds {
                index: position.get(),
                len: package.order.len(),
            })?;
        if let Some(revision) = &package.topology {
            let slide = revision.prepared.part(&key.part_uri)?;
            let Some(name) = media.target(slide.rels()) else {
                return Ok(None);
            };
            return Ok(litchi_ooxml_common::embedded::prepared_part_info(
                &revision.prepared,
                &name,
            )?);
        }
        let source = &package.owner.package;
        let Some(name) = media.target(source.part(&key.part_uri)?.rels()) else {
            return Ok(None);
        };
        Ok(litchi_ooxml_common::embedded::source_part_info(
            source, &name,
        )?)
    }
}
