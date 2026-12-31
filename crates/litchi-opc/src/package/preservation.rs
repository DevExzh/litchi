//! Source members and their ownership for targeted ZIP publication.

use super::{
    HashMap, HashSet, OpcPackage, PACKAGE_URI, PackURI, PreservationProvenance,
    PreservedRelationshipsXml, SourceMember, SourceMemberKind, SourcePart, try_owned_string,
};
use std::sync::Arc;

impl PreservationProvenance {
    pub(super) fn from_package(
        source: &[u8],
        package: &OpcPackage,
        removed: &[PackURI],
    ) -> Option<Self> {
        let archive = soapberry_zip::ZipArchive::from_slice(source).ok()?;
        let entry_count = usize::try_from(archive.entries_hint()).ok()?;

        let mut actual_entry_count = 0usize;
        for entry in archive.entries() {
            entry.ok()?;
            actual_entry_count = actual_entry_count.checked_add(1)?;
        }
        if actual_entry_count != entry_count {
            return None;
        }

        let mut names = archive
            .entries()
            .map_while(|e| Some(e.ok()?.file_path().as_bytes()));
        Self::from_members(package, removed, entry_count, &mut names)
    }

    fn from_members(
        package: &OpcPackage,
        removed: &[PackURI],
        entry_count: usize,
        names: &mut dyn Iterator<Item = &[u8]>,
    ) -> Option<Self> {
        let content_types_xml = package.source_content_types_xml.as_ref()?.clone();
        let mut parts = HashMap::new();
        parts.try_reserve(package.part_count()).ok()?;
        let mut part_members = HashMap::new();
        part_members.try_reserve(package.part_count()).ok()?;
        let mut relationship_members = HashMap::new();
        relationship_members
            .try_reserve(package.part_count())
            .ok()?;
        for part in package.iter_parts_undecoded() {
            let partname = part.partname();
            let member_name = partname.membername();
            if part_members.insert(member_name, partname).is_some() {
                return None;
            }
            let relationships_uri = part.partname().rels_uri().ok()?;
            if relationship_members
                .insert(try_owned_string(relationships_uri.membername())?, partname)
                .is_some()
            {
                return None;
            }
            parts.insert(
                partname.clone(),
                SourcePart {
                    content_type: try_owned_string(part.content_type())?,
                    blob: part.payload_handle().payload().clone(),
                    relationships_xml: Arc::new(PreservedRelationshipsXml::from_package(
                        package,
                        part.partname(),
                        part.rels(),
                    )?),
                    member_present: false,
                    relationships_member_present: false,
                },
            );
        }

        // Members of removed parts are classified as those parts, which the
        // package no longer holds, so publication omits them.
        let mut removed_members = HashMap::new();
        removed_members.try_reserve(removed.len()).ok()?;
        let mut removed_relationships = HashMap::new();
        removed_relationships.try_reserve(removed.len()).ok()?;
        for partname in removed {
            if package.parts.contains_key(partname) {
                continue;
            }
            removed_members.insert(try_owned_string(partname.membername())?, partname.clone());
            let relationships_uri = partname.rels_uri().ok()?;
            removed_relationships.insert(
                try_owned_string(relationships_uri.membername())?,
                partname.clone(),
            );
        }

        let package_uri = PackURI::new(PACKAGE_URI).ok()?;
        let package_relationships_name = package_uri.rels_uri().ok()?.membername().to_owned();
        let mut content_types_present = false;
        let mut package_relationships_present = false;
        let mut seen_names = HashSet::new();
        seen_names.try_reserve(entry_count).ok()?;
        let mut members = Vec::new();
        members.try_reserve_exact(entry_count).ok()?;
        for raw_name in names {
            if !seen_names.insert(raw_name) {
                return None;
            }
            let Ok(name) = std::str::from_utf8(raw_name) else {
                members.push(SourceMember {
                    kind: SourceMemberKind::Unknown,
                });
                continue;
            };

            let kind = if name.eq_ignore_ascii_case("[Content_Types].xml") {
                if content_types_present {
                    return None;
                }
                content_types_present = true;
                SourceMemberKind::ContentTypes
            } else if name == package_relationships_name {
                if package_relationships_present {
                    return None;
                }
                package_relationships_present = true;
                SourceMemberKind::PackageRelationships
            } else if let Some(&partname) = part_members.get(name) {
                let part = parts.get_mut(partname)?;
                if part.member_present {
                    return None;
                }
                part.member_present = true;
                SourceMemberKind::Part(partname.clone())
            } else if let Some(&partname) = relationship_members.get(name) {
                let part = parts.get_mut(partname)?;
                if part.relationships_member_present {
                    return None;
                }
                part.relationships_member_present = true;
                SourceMemberKind::PartRelationships(partname.clone())
            } else if let Some(partname) = removed_members.get(name) {
                SourceMemberKind::Part(partname.clone())
            } else if let Some(partname) = removed_relationships.get(name) {
                SourceMemberKind::PartRelationships(partname.clone())
            } else {
                SourceMemberKind::Unknown
            };
            members.push(SourceMember { kind });
        }

        if members.len() != entry_count
            || !content_types_present
            || parts.values().any(|part| !part.member_present)
        {
            return None;
        }

        Some(Self {
            positional: None,
            members,
            parts,
            content_types_xml,
            package_relationships_xml: Arc::new(PreservedRelationshipsXml::from_package(
                package,
                &package_uri,
                package.rels(),
            )?),
        })
    }
}

impl OpcPackage {
    // Promotion captures the current graph, but the retained ZIP still has
    // the old relationships. Bind its member to the physical bytes so the
    // writer cannot copy it over the edited collection.
    pub(crate) fn rebind_removed_relationships(
        &mut self,
        name: &PackURI,
        original: Arc<Vec<u8>>,
        current: Arc<Vec<u8>>,
        links: &crate::Relationships,
    ) -> crate::Result<()> {
        let part = self
            .preservation
            .as_mut()
            .and_then(Arc::get_mut)
            .and_then(|source| source.parts.get_mut(name))
            .ok_or_else(|| crate::OpcError::PreservationUnavailable {
                reason: "missing relationship owner in source archive".to_owned(),
            })?;
        part.relationships_xml = Arc::new(PreservedRelationshipsXml::Source(original));
        self.retain_relationships_xml(name.clone(), current, links)
    }

    pub(crate) fn retain_content_types_manifest(
        &mut self,
        xml: Arc<Vec<u8>>,
        declarations: Arc<super::ContentTypeMap>,
    ) {
        self.source_content_types_xml = Some(xml);
        self.source_content_types = Some(declarations);
        self.allow_unused_overrides = true;
        self.content_types_source_state.reset();
    }

    pub(crate) fn preserve_source_members(
        &mut self,
        source: crate::SourceArtifact,
        xml: Arc<Vec<u8>>,
        declarations: Arc<super::ContentTypeMap>,
        limits: crate::SourceLimits,
    ) -> crate::Result<()> {
        self.retain_content_types_manifest(xml, declarations);
        self.read_limits = limits;
        // The owning parts already hold the decoded payloads. Keep only a
        // handle to the checked source for raw copies of pristine members.
        if let Some(index) = source.member_index()? {
            let entries = index.entries();
            let mut names = entries
                .iter()
                .map(soapberry_zip::PreservedEntry::raw_name_bytes);
            if let Some(mut proof) =
                PreservationProvenance::from_members(self, &[], entries.len(), &mut names)
            {
                let checksums = index.copy_checksums()?;
                self.bind_relationship_captures(&proof);
                proof.positional = Some(Box::new((source, checksums)));
                self.preservation = Some(Arc::new(proof));
            }
        }
        Ok(())
    }
}
