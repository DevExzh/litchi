//! Ordered insertion and removal of binary parts in one package mutation.

use super::{OpcPackage, Part, is_signature_infrastructure};
use crate::{BlobPart, PackURI};

/// One part change for [`OpcPackage::change_blob_parts`].
#[derive(Debug)]
pub enum BlobChange {
    /// Insert a binary part, replacing an exact name match.
    Put(Box<BlobPart>),
    /// Remove the part with this name or an equivalent spelling, if present.
    Remove(PackURI),
}

impl OpcPackage {
    /// Apply the same graph changes as ordered [`Self::add_part`] and
    /// [`Self::remove_part`] calls. As with those methods, the caller owns
    /// name selection and relationship updates.
    pub fn change_blob_parts(&mut self, changes: Vec<BlobChange>) {
        if changes.is_empty() {
            return;
        }
        // A batch of leaf images cannot introduce signature infrastructure.
        // Observe the original graph before any removals. For custom parts
        // or any insertion that could introduce signatures, observe every
        // intermediate graph as well, even if the next item removes it.
        let leaves = self.holds_only_built_in_parts()
            && changes.iter().all(|change| match change {
                BlobChange::Put(part) => {
                    part.rels().is_empty() && !is_signature_infrastructure(&**part)
                },
                BlobChange::Remove(_) => true,
            });
        for (i, change) in changes.into_iter().enumerate() {
            if i == 0 || !leaves {
                self.revoke_exact_source();
            }
            match change {
                BlobChange::Put(part) => self.insert_blob_part(part),
                BlobChange::Remove(name) => {
                    self.discard_part(&name);
                },
            }
        }
    }
}

#[cfg(test)]
mod tests {
    use super::*;
    use crate::SourceLimits;

    #[test]
    fn removal_uses_the_physical_key_for_the_part_and_its_retained_xml() {
        let mut source = OpcPackage::new();
        let stored = PackURI::new("/word/Drawing.xml").unwrap();
        let alias = PackURI::new("/WORD/drawing.XML").unwrap();
        let mut part = BlobPart::new(
            stored.clone(),
            "application/xml".into(),
            b"<drawing/>".to_vec(),
        );
        part.relate_to_ext("https://example.org", "urn:link");
        source.add_part(Box::new(part));
        let bytes = crate::PackageWriter::to_bytes(&source).unwrap();
        let mut source = OpcPackage::from_vec(bytes, SourceLimits::default()).unwrap();
        assert!(source.source_xml_parts.contains_key(&stored));
        assert!(source.source_relationships_xml.contains_key(&stored));

        let mut single = source.clone();
        assert!(single.remove_part(&alias));
        assert!(!single.remove_part(&stored));
        source.change_blob_parts(vec![BlobChange::Remove(alias)]);
        for package in [single, source] {
            assert!(package.part_metadata(&stored).is_none());
            assert!(!package.source_xml_parts.contains_key(&stored));
            assert!(!package.source_relationships_xml.contains_key(&stored));
        }
    }

    #[test]
    fn removal_preserves_the_policy_of_an_intermediate_signature() {
        let source = OpcPackage::from_vec(
            super::super::tests::create_two_part_source(),
            SourceLimits::default(),
        )
        .unwrap();
        for name in ["/xl/media/image1.png", "/_xmlsignatures/orphan.xml"] {
            let uri = PackURI::new(name).unwrap();
            let image = BlobPart::new(uri.clone(), "image/png".into(), vec![1]);
            let mut single = source.clone();
            single.add_part(Box::new(image.clone()));
            single.remove_part(&uri);
            let mut batch = source.clone();
            batch.change_blob_parts(vec![
                BlobChange::Put(Box::new(image)),
                BlobChange::Remove(uri),
            ]);
            assert_eq!(batch.signature, single.signature);
            assert_eq!(
                batch.requires_signature_edit_policy(),
                name.starts_with("/_xmlsignatures")
            );
            assert!(!batch.is_unmodified_owned_source());
        }
    }
}
