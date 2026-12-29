//! DOCX's typed creator for the unified operations surface.

use litchi_core::{FileFormat, Metadata};

use super::Docx;
use crate::Result;
use crate::create::{self, CreateOptions, Flavor};
use crate::options::OpenOptions;

impl Docx {
    pub(crate) fn template_info(&self) -> Result<(Option<&'static str>, bool)> {
        self.owner().finish(Ok(match self.owner() {
            super::DocxOwner::Source(doc) => match doc.source_backed_package() {
                Ok(package) => {
                    let main = package.main_document_part()?;
                    create::ooxml::template_info(main.content_type(), main.rels())
                },
                // An edit can leave a prepared graph. Only ask for it when
                // present, since preparing one on an untouched file walks the catalog.
                Err(litchi_docx::Error::Opc(
                    litchi_opc::OpcError::SourceBackedOverlayUnavailable { .. },
                )) => {
                    let main = doc.document_topology()?.main_document_part()?;
                    create::ooxml::template_info(main.content_type(), main.rels())
                },
                Err(error) => return Err(error.into()),
            },
            super::DocxOwner::Eager(doc) => {
                let main = doc.opc_package().main_document_part()?;
                create::ooxml::template_info(main.content_type(), main.rels())
            },
        }))
    }
}

/// Build and adopt a DOCX package without a ZIP serialization round trip.
pub(crate) fn create(options: &CreateOptions) -> Result<Docx> {
    let mut package = match options.flavor {
        Flavor::Document => litchi_docx::Package::new()?,
        Flavor::Template => litchi_docx::Package::new_template()?,
        Flavor::MacroTemplate => litchi_docx::Package::from_opc_package(create::ooxml::blank(
            litchi_docx::Package::new()?.opc_package().clone(),
            FileFormat::Docx,
            options.flavor,
        )?)?,
    };
    if let Some(metadata) = options.metadata_value() {
        apply_metadata(&mut package, metadata)?;
    }

    // A created package is already an owning leaf package.  Adopt it directly
    // so the unified handle does not decode, serialize, and reopen the ZIP.
    Docx::from_owned_package(package, &OpenOptions::new())
}

fn apply_metadata(package: &mut litchi_docx::Package, metadata: &Metadata) -> Result<()> {
    let mut core = metadata.clone();
    let mut edit = package.edit_metadata();
    if core.company.is_some()
        || core.manager.is_some()
        || core.application.is_some()
        || core.template.is_some()
    {
        let mut app = edit.app_props()?.unwrap_or_default();
        for (source, target) in [
            (&mut core.company, &mut app.company),
            (&mut core.manager, &mut app.manager),
            (&mut core.application, &mut app.application),
            (&mut core.template, &mut app.template),
        ] {
            if source.is_some() {
                *target = source.take();
            }
        }
        edit.set_app_props(Some(app));
    }
    if litchi_core::metadata::Field::ALL.into_iter().any(|field| {
        core.is_set(field) && !litchi_ooxml_common::properties::CORE_FIELDS.contains(&field)
    }) {
        return Err(create::invalid_created_metadata());
    }
    edit.set(core);
    *package = edit.commit()?.into_package();
    Ok(())
}
