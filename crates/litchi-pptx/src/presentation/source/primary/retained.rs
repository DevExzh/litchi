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
