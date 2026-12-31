//! XLSX's typed creator for the unified operations surface.

use litchi_core::FileFormat;

use super::Xlsx;
use crate::Result;
use crate::create::{CreateOptions, Flavor};
use crate::options::OpenOptions;

impl Xlsx {
    pub(crate) fn template_has_vba(&self) -> Result<bool> {
        if self.required_extension() != Some("xltm") {
            return Ok(false);
        }
        self.0.owner.finish(|| {
            Ok(match &self.0.owner {
                super::XlsxOwner::Source(book) => book
                    .source_backed_package()?
                    .main_document_part()?
                    .rels()
                    .iter()
                    .any(|rel| {
                        rel.reltype() == litchi_opc::constants::relationship_type::VBA_PROJECT
                    }),
                super::XlsxOwner::Eager(package) => package.has_vba_project()?,
            })
        })
    }

    pub(crate) fn required_extension(&self) -> Option<&'static str> {
        let flavor = match &self.0.owner {
            super::XlsxOwner::Source(book) => book.flavor(),
            super::XlsxOwner::Eager(package) => package.workbook_ref().flavor(),
        };
        match (flavor.is_template(), flavor.allows_macros()) {
            (true, true) => Some("xltm"),
            (true, false) => Some("xltx"),
            (false, true) => Some("xlsm"),
            (false, false) => None,
        }
    }
}

/// Build and adopt the native minimal XLSX workbook directly.
pub(crate) fn create(options: &CreateOptions) -> Result<Xlsx> {
    let workbook = litchi_xlsx::Package::new()?;
    let workbook = if options.flavor == Flavor::Document {
        workbook
    } else {
        litchi_xlsx::Package::from_opc(crate::create::ooxml::blank(
            workbook.into_plain_opc(),
            FileFormat::Xlsx,
            options.flavor,
        )?)?
    };
    match options.metadata_value() {
        Some(metadata) => super::metadata::create(workbook, metadata),
        None => Xlsx::from_workbook(workbook, &OpenOptions::new()),
    }
}

#[cfg(test)]
mod tests {
    use super::*;
    use crate::{Code, Conformance};

    #[test]
    fn default_creator_adopts_the_native_workbook() {
        let workbook = create(&CreateOptions::new()).expect("create XLSX");
        assert_eq!(workbook.format(), FileFormat::Xlsx);
        assert_eq!(workbook.worksheet_names().expect("sheet names"), ["Sheet1"]);
    }

    #[test]
    fn initial_metadata_is_authored_and_unstorable_fields_are_refused() {
        let metadata = litchi_core::Metadata {
            title: Some("Budget".to_owned()),
            company: Some("Litchi".to_owned()),
            ..litchi_core::Metadata::default()
        };
        let workbook = create(&CreateOptions::new().metadata(metadata)).expect("create XLSX");
        assert_eq!(
            workbook.metadata().unwrap().unwrap().title.as_deref(),
            Some("Budget")
        );
        assert_eq!(
            workbook.metadata().unwrap().unwrap().company.as_deref(),
            Some("Litchi")
        );

        let error = create(&CreateOptions::new().metadata(litchi_core::Metadata {
            codepage: Some(1252),
            ..litchi_core::Metadata::default()
        }))
        .expect_err("codepage is not an OOXML property");
        assert_eq!(error.code(), Code::UnsupportedProperty);
        assert_eq!(error.property_wire(), Some("codepage"));
    }

    #[test]
    fn unsupported_creator_options_are_typed_refusals() {
        for flavor in [Flavor::Document, Flavor::Template, Flavor::MacroTemplate] {
            let options = CreateOptions::new()
                .flavor(flavor)
                .conformance(Conformance::Strict);
            let error =
                crate::create_with(FileFormat::Xlsx, &options).expect_err("unsupported option");
            assert_eq!(error.code(), Code::UnsupportedCapability);
            assert_eq!(error.format(), Some(FileFormat::Xlsx));
        }
    }
}
