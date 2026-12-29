//! PPTX's typed creator for the unified operations surface.

use litchi_core::FileFormat;

use super::Pptx;
use crate::Result;
use crate::create::{CreateOptions, Flavor};
use crate::options::OpenOptions;

impl Pptx {
    pub(crate) fn template_extension(&self) -> Result<Option<&'static str>> {
        self.finish(|| {
            let content_type = match &self.0.owner {
                super::PptxOwner::Source(deck) => deck
                    .source_backed_package()
                    .main_document_part()?
                    .content_type(),
                super::PptxOwner::Eager(deck) => deck.opc()?.main_document_part()?.content_type(),
            };
            Ok(crate::create::ooxml::extension(content_type))
        })
    }
}

/// Build and adopt the native minimal PPTX presentation directly.
pub(crate) fn create(options: &CreateOptions) -> Result<Pptx> {
    let presentation = litchi_pptx::Package::new()?;
    let presentation = if options.flavor == Flavor::Document {
        presentation
    } else {
        litchi_pptx::Package::from_opc_package(crate::create::ooxml::blank(
            presentation.opc()?.clone(),
            FileFormat::Pptx,
            options.flavor,
        )?)?
    };
    match options.metadata_value() {
        Some(metadata) => super::metadata::create(presentation, metadata),
        None => Pptx::from_package(presentation, &OpenOptions::new()),
    }
}
