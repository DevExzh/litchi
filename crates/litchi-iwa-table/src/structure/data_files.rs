//! Check the package's declared data files without building a drawable graph.

use std::collections::HashSet;

use litchi_core::{Error, Resource, ResourceLimit, Result};
use litchi_iwa_codecs::package::media::{
    ComponentSnapshot, DataInfoSnapshot, DecodeError, DecodeLimit, DecodeOptions,
    PackageMetadataMediaVisitor, visit_package_metadata_media,
};

use crate::TableSource;
use crate::cell_format::metadata::{ENTRY_NAME, MESSAGE_TYPE};

struct Files<'a> {
    names: HashSet<&'a str>,
    components: &'a litchi_iwa_archive::ComponentCatalog,
    missing: Option<String>,
}

impl PackageMetadataMediaVisitor for Files<'_> {
    fn visit_component(
        &mut self,
        component: ComponentSnapshot<'_>,
    ) -> std::result::Result<(), DecodeError> {
        if !component.is_versioned() && self.missing.is_none() {
            let locator = component.effective_locator();
            let path = format!("Index/{locator}.iwa");
            if self.components.get(&path).is_none() {
                self.missing = Some(path);
            }
        }
        Ok(())
    }

    fn visit_data_info(
        &mut self,
        info: DataInfoSnapshot<'_>,
    ) -> std::result::Result<(), DecodeError> {
        // Apple also lists assets that have no local copy. Only a declared
        // materialized length commits the package to supplying a member.
        if self.missing.is_none() && info.materialized_length().is_some() {
            let name = info
                .file_name()
                .filter(|name| !name.is_empty())
                .ok_or_else(DecodeError::invalid_for_adapter)?;
            if !self.names.contains(name) {
                self.missing = Some(format!("Data/{name}"));
            }
        }
        Ok(())
    }
}

/// Check author registrations and materialized data in the retained catalog.
///
/// # Errors
/// Reports malformed metadata, missing members or a resource failure.
pub fn validate(source: &dyn TableSource) -> Result<()> {
    validate_at(source, &mut None)
}

/// Include the component-local position of a broken comment object.
///
/// # Errors
/// Returns the same errors as [`validate`].
pub fn validate_at(source: &dyn TableSource, object_index: &mut Option<u64>) -> Result<()> {
    *object_index = None;
    crate::comments_native::author::validate(source, object_index)?;
    let Some(catalog) = source.physical() else {
        return Err(Error::Unsupported("no physical iWork package".into()));
    };
    validate_members(catalog)
}

/// Check member names on an admitted physical package, even if workbook
/// projection failed while reading a required component.
///
/// # Errors
/// Returns the first missing member or a metadata or resource failure.
pub fn validate_members(catalog: &litchi_iwa_archive::SourceCatalog) -> Result<()> {
    let invalid = || Error::InvalidFormat(ENTRY_NAME.into());
    let component = catalog.components().get(ENTRY_NAME).ok_or_else(invalid)?;
    let mut messages = component
        .archive()
        .objects
        .iter()
        .flat_map(|o| &o.messages)
        .filter(|m| m.type_ == MESSAGE_TYPE);
    let payload = &messages.next().ok_or_else(invalid)?.data;
    if messages.next().is_some() {
        return Err(invalid());
    }
    let mut files = Files {
        names: HashSet::new(),
        missing: None,
        components: catalog.components(),
    };
    files
        .names
        .try_reserve(catalog.package().len())
        .map_err(|source| Error::Allocation {
            resource: "iWork data file names",
            source,
        })?;
    files.names.extend(
        catalog
            .package()
            .iter()
            .filter_map(|e| e.name().strip_prefix("Data/")),
    );
    visit_package_metadata_media(payload, DecodeOptions::for_source(payload), &mut files)
        .map_err(|error| error.resource_limit().map_or_else(invalid, limit))?;
    if let Some(name) = files.missing {
        return Err(Error::ComponentNotFound(name));
    }
    Ok(())
}

fn limit(limit: DecodeLimit) -> Error {
    use DecodeLimit as L;
    let (resource, observed, maximum) = match limit {
        L::Bytes { observed, maximum }
        | L::DigestBytes { observed, maximum }
        | L::NameBytes { observed, maximum } => (Resource::InputBytes, observed, maximum),
        L::Fields { observed, maximum }
        | L::Components { observed, maximum }
        | L::DataRecords { observed, maximum }
        | L::Owners { observed, maximum } => (Resource::Objects, observed, maximum),
        L::Work { observed, maximum } => (Resource::Work, observed, maximum),
        L::OutputBytes { observed, maximum } => (Resource::OutputBytes, observed, maximum),
        L::Nesting { observed, maximum } => (Resource::Depth, observed as usize, maximum as usize),
        _ => return Error::Other("unrecognized iWork media limit".into()),
    };
    ResourceLimit {
        resource,
        observed: observed as u64,
        limit: maximum as u64,
        scope: "iWork media inventory".into(),
    }
    .into()
}
