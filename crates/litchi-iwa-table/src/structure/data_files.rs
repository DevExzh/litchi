//! Check the package's declared data files without building a drawable graph.

use std::collections::HashSet;

use litchi_core::{Error, Resource, ResourceLimit, Result};
use litchi_iwa_codecs::package::media::{
    DataInfoSnapshot, DecodeError, DecodeLimit, DecodeOptions, PackageMetadataMediaVisitor,
    visit_package_metadata_media,
};

use crate::TableSource;
use crate::cell_format::metadata::{ENTRY_NAME, MESSAGE_TYPE};

struct Files<'a> {
    names: HashSet<&'a str>,
    missing: bool,
}

impl PackageMetadataMediaVisitor for Files<'_> {
    fn visit_data_info(
        &mut self,
        info: DataInfoSnapshot<'_>,
    ) -> std::result::Result<(), DecodeError> {
        // Apple also lists assets that have no local copy. Only a declared
        // materialized length commits the package to supplying a member.
        if info.materialized_length().is_some()
            && !info
                .file_name()
                .is_some_and(|name| self.names.contains(name))
        {
            self.missing = true;
        }
        Ok(())
    }
}

/// Check author registrations and materialized data in the retained catalog.
///
/// # Errors
/// Reports malformed metadata, missing members or a resource failure.
pub fn validate(source: &dyn TableSource) -> Result<()> {
    crate::comments_native::author::validate(source)?;
    let Some(catalog) = source.physical() else {
        return Err(Error::Unsupported("no physical iWork package".into()));
    };
    let invalid = || Error::InvalidFormat("invalid iWork media inventory".into());
    let component = source.catalog().get(ENTRY_NAME).ok_or_else(invalid)?;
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
        missing: false,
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
    if files.missing {
        return Err(Error::ComponentNotFound("iWork data file".into()));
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
