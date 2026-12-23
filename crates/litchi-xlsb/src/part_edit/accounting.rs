//! Retained history charges for a part-level edit.

use super::{
    ContentTypesImage, ContentTypesXml, Manifests, OpcPackage, PackURI, RelationshipState, Result,
    State,
};
use std::collections::HashSet;
use std::sync::Arc;

/// The semantic retained buffers of a native patch.
///
/// The patch keeps images, relationship data and publication-manifest proof,
/// not Rust container capacity or parser caches.  The semantic budget charges
/// both endpoint payloads and edge lists. Unchanged relationship XML is
/// shared source data, so only changed lexical images count against history.
#[derive(Debug, Default)]
pub(super) struct RetainedAccounting {
    pub(super) bytes: usize,
}

impl RetainedAccounting {
    fn add_bytes(&mut self, bytes: usize) {
        self.bytes = self.bytes.saturating_add(bytes);
    }

    pub(super) fn add_str(&mut self, value: &str) {
        self.add_bytes(value.len());
    }

    fn add_arc(&mut self, bytes: &Arc<Vec<u8>>) {
        self.add_bytes(bytes.len());
    }

    fn add_storage(&mut self, bytes: usize) {
        self.add_bytes(bytes);
    }

    pub(super) fn add_relationship_state(&mut self, state: &RelationshipState, xml_changed: bool) {
        if xml_changed && let Some(bytes) = &state.xml {
            self.add_arc(bytes);
        }
        for relationship in &state.entries {
            self.add_str(&relationship.id);
            self.add_str(&relationship.kind);
            self.add_str(&relationship.target);
        }
    }

    pub(super) fn add_state(&mut self, state: &State, xml_changed: bool) {
        self.add_str(&state.content_type);
        self.add_arc(&state.blob);
        self.add_relationship_state(&state.relationships, xml_changed);
    }

    pub(super) fn add_metadata_state(
        &mut self,
        package: &OpcPackage,
        name: &PackURI,
        metadata: litchi_opc::PartMetadata<'_>,
        xml_changed: bool,
    ) -> Result<()> {
        self.add_str(metadata.content_type());
        self.add_storage(metadata.payload_len()?);
        self.add_relationship_state(
            &RelationshipState::read(package, name, metadata.rels())?,
            xml_changed,
        );
        Ok(())
    }

    pub(super) fn add_content_types(&mut self, image: &ContentTypesImage) {
        // `bytes` and `publication` can be two views of the same endpoint
        // allocation.  Count that endpoint once, while separate before and
        // after images are charged independently by their callers.
        let mut endpoint_allocations = HashSet::new();
        for xml in [&image.bytes, &image.publication] {
            if let ContentTypesXml::Retained(bytes) = xml {
                if endpoint_allocations.insert(Arc::as_ptr(bytes) as usize) {
                    self.add_arc(bytes);
                }
            }
        }
        if image.exact_canonical.is_some()
            || (image.explicit && matches!(&image.publication, ContentTypesXml::Authored))
        {
            // An explicit authored replacement binds this digest during
            // manifest capture.  Admission has not materialized it yet, so
            // account for the same 32-byte endpoint that final capture will
            // retain without serializing canonical XML here.
            self.add_bytes(32);
        }
    }

    pub(super) fn add_manifests(&mut self, manifests: &Manifests) {
        if let Some(content_types) = &manifests.content_types {
            self.add_content_types(content_types);
        }
        for relationship in &manifests.relationships {
            self.add_str(relationship.owner.as_str());
        }
    }
}
