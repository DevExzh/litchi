//! Explicit owning conversion of the effective graph.

use super::*;

impl PreparedTopology {
    /// Materialize the effective catalog and payloads into an owning package.
    ///
    /// Replacements, additions, removals, content types and relationships come
    /// from this candidate, not the original archive. Unchanged payloads use
    /// one serial decoder session; retained replacements share their immutable
    /// allocation. This is an explicit whole-package operation, not an edit
    /// or publication fast path. Exact physical ZIP framing is not preserved
    /// by the owning representation; use [`Self::publish_to_stream`] for that.
    ///
    /// Managed base or transfer sources are refused before payload reads so
    /// their reservations cannot escape into an unaccounted owning package.
    /// All source and execution guards are checked before and after conversion,
    /// including when a decoding or construction step fails. Signed unchanged
    /// packages retain the owning layer's borrowed-ingress signature policy.
    ///
    /// # Errors
    /// Returns [`OpcError::ManagedPackageMaterialization`] for managed sources,
    /// or a source, execution, allocation, payload or relationship error.
    pub fn to_opc_package(&self) -> Result<OpcPackage> {
        self.check_source()?;
        let result = self.materialize_effective(false);
        self.check_source()?;
        result
    }

    /// Materialize the effective graph while retaining a bounded exact source
    /// archive for later owning publication.
    ///
    /// This is the explicit Eager conversion seam for a prepared candidate.
    /// The source-backed owner shares an existing in-memory archive or copies
    /// a positional source once under its input limit; unchanged members can
    /// then remain byte-for-byte preserved after the candidate is adopted.
    pub fn to_opc_package_preserving_source(&self) -> Result<OpcPackage> {
        self.check_source()?;
        let result = self.materialize_effective(true);
        self.check_source()?;
        result
    }

    fn materialize_effective(&self, preserve_source: bool) -> Result<OpcPackage> {
        if self.is_managed() {
            return Err(OpcError::ManagedPackageMaterialization);
        }
        if self.state.no_op {
            return if preserve_source {
                self.package.to_opc_package_preserving_source()
            } else {
                self.package.to_opc_package()
            };
        }
        self.package.disable_read_ahead_for_publication()?;
        let source = self.package.finish_stage(if preserve_source {
            self.package.materialization_source_shared().map(Some)
        } else {
            Ok(self.package.owned_source_shared())
        })?;
        let non_part_members = self.package.cloned_non_part_members()?;
        let mut package = OpcPackage::new();
        copy_relationships(self.rels(), package.rels_mut())?;
        self.check_source()?;
        let mut parts = Vec::new();
        parts
            .try_reserve_exact(self.state.effective_data().parts.len())
            .map_err(|source| OpcError::Allocation {
                resource: "OPC prepared materialized parts",
                source,
            })?;
        self.check_source()?;
        let mut session = self.package.archive.read_session();
        // The source member bytes of every replaced Part the source archive
        // still carries under the same name. Preservation provenance is
        // captured from the materialized parts, so without these it would
        // record a replacement as the source member's own payload and the
        // preserving writer would copy the stale member over the edit.
        let mut originals = Vec::new();
        for effective in &self.state.effective_data().parts {
            self.check_source()?;
            let bytes = match &effective.replacement {
                Some(bytes) => {
                    let partname = effective.partname(&self.package);
                    if source.is_some()
                        && let Some(index) = effective
                            .source_index
                            .or_else(|| self.package.part_index(partname))
                    {
                        // When the source member cannot be read, record a
                        // payload the replacement cannot equal, so the member
                        // is regenerated rather than the promotion failing.
                        // A changed source still fails the fences around it.
                        let original = self
                            .package
                            .read_part_with_session(index, &mut session, None)
                            .and_then(|data| data.into_arc())
                            .unwrap_or_else(|_| unequal_to(bytes.as_slice()));
                        originals.push((partname.clone(), original));
                    }
                    match bytes {
                        ChangedOverlayPayload::Shared(bytes) => Arc::clone(bytes),
                        ChangedOverlayPayload::Insertion(insert) => Arc::clone(insert.bytes()),
                        ChangedOverlayPayload::Owned(bytes) => Arc::new(bytes.clone()),
                    }
                },
                None => {
                    let index = effective.source_index.ok_or_else(|| {
                        overlay_unavailable("effective Part has neither source nor payload")
                    })?;
                    self.package
                        .read_part_with_session(index, &mut session, None)?
                        .into_arc()?
                },
            };
            self.check_source()?;
            let mut part = PartFactory::load_shared(
                effective.partname(&self.package).clone(),
                effective.content_type(&self.package).to_owned(),
                bytes,
            )?;
            copy_relationships(effective.relationships(&self.package), part.rels_mut())?;
            // A replacement is authored by the candidate. Keep it out of the
            // source XML provenance map so the preservation writer cannot
            // mistake the replacement allocation for the untouched source
            // member. Retained source parts keep their exact XML allocation.
            parts.push((part, effective.replacement.is_none()));
        }
        package.try_add_materialized_parts(parts, || self.check_source())?;
        package.set_non_part_members(non_part_members);
        package.set_tolerance_report(self.package.catalog.tolerance_report.clone());
        if let Some(source) = source {
            let removed = self.removed_source_parts()?;
            self.package.attach_owned_source_preservation(
                &mut package,
                false,
                source,
                &removed,
                None,
            )?;
            package.rebind_source_payloads(originals)?;
            if self.state.retained().can_replay_removals {
                self.retain_removal_metadata(&mut package)?;
            }
        }
        package.mark_source_ingress_signature_policy();
        Ok(package)
    }

    /// The source parts this candidate no longer holds: neither an effective
    /// Part's source nor an effective Part's name.
    fn removed_source_parts(&self) -> Result<Vec<PackURI>> {
        let parts = &self.state.effective_data().parts;
        let mut kept = HashSet::new();
        let mut kept_names = HashSet::new();
        kept.try_reserve(parts.len())
            .and_then(|()| kept_names.try_reserve(parts.len()))
            .map_err(|source| OpcError::Allocation {
                resource: "OPC prepared retained source parts",
                source,
            })?;
        for effective in parts {
            if let Some(index) = effective.source_index {
                kept.insert(index);
            }
            kept_names.insert(effective.partname(&self.package));
        }
        let mut removed = Vec::new();
        for (index, source_part) in self.package.catalog.parts.iter().enumerate() {
            if kept.contains(&index) || kept_names.contains(&source_part.partname) {
                continue;
            }
            removed
                .try_reserve(1)
                .map_err(|source| OpcError::Allocation {
                    resource: "OPC prepared removed source parts",
                    source,
                })?;
            removed.push(source_part.partname.clone());
        }
        Ok(removed)
    }
}

/// Bytes that differ from `bytes`: one byte longer.
fn unequal_to(bytes: &[u8]) -> Arc<Vec<u8>> {
    let mut different = Vec::with_capacity(bytes.len() + 1);
    different.extend_from_slice(bytes);
    different.push(0);
    Arc::new(different)
}

impl SourceBackedPackage {
    /// Transfer source archive provenance into an already materialized graph.
    ///
    /// The source bytes supplied by the conversion are shared with the owning
    /// package. The source manifest and relationship members are captured
    /// before the archive is attached, so a later eager edit can use targeted
    /// preservation for every untouched member. The OPC catalog is reused;
    /// only the bounded physical ZIP member scan needed by the publication
    /// provenance is performed. The preserving conversion supplies a bounded
    /// source copy for positional inputs; ordinary materialization supplies a
    /// source allocation only when one already exists in memory.
    pub(crate) fn attach_owned_source_preservation(
        &self,
        package: &mut OpcPackage,
        exact: bool,
        source: Arc<Vec<u8>>,
        removed: &[PackURI],
        accounting: Option<&mut OpcOperationAccounting>,
    ) -> Result<()> {
        let content_types = self.capture_manifests(package, accounting)?;
        package.attach_owned_source_preservation(
            source,
            Some(content_types),
            Some(Arc::clone(&self.catalog.content_types)),
            self.limits,
            exact,
            removed,
        )?;
        Ok(())
    }

    fn capture_manifests(
        &self,
        package: &mut OpcPackage,
        mut accounting: Option<&mut OpcOperationAccounting>,
    ) -> Result<Arc<Vec<u8>>> {
        let content_types = self
            .content_types_data_with_limit_and_accounting(
                self.limits.max_content_types_bytes(),
                accounting.as_deref_mut(),
            )?
            .into_arc()?;

        let package_uri = PackURI::new(PACKAGE_URI).map_err(OpcError::InvalidPackUri)?;
        let package_relationships = package.rels().clone();
        let source_package_rels_match =
            package_relationships.semantically_eq(&self.catalog.package_relationships);
        if source_package_rels_match
            && let Some(data) = self.relationships_data_for_with_limit_and_accounting(
                &package_uri,
                self.limits.max_relationship_xml_bytes(),
                accounting.as_deref_mut(),
            )?
        {
            package.retain_relationships_xml(
                package_uri.clone(),
                data.into_arc()?,
                &package_relationships,
            )?;
        }

        for source_part in &self.catalog.parts {
            // Metadata only: a deferred payload stays in the archive.
            let Some(current) = package.part_metadata(&source_part.partname) else {
                continue;
            };
            if !current.rels().semantically_eq(&source_part.relationships) {
                continue;
            }
            if let Some(data) = self.relationships_data_for_with_limit_and_accounting(
                &source_part.partname,
                self.limits.max_relationship_xml_bytes(),
                accounting.as_deref_mut(),
            )? {
                let relationships = current.rels().clone();
                package.retain_relationships_xml(
                    source_part.partname.clone(),
                    data.into_arc()?,
                    &relationships,
                )?;
            }
        }

        Ok(content_types)
    }

    /// Materialize an editable graph with the original manifest XML. For a
    /// positional source, unchanged ZIP members can be copied directly from
    /// the open archive during publication. If it has changed before writing,
    /// the writer uses the materialized parts instead. A change detected
    /// during streaming fails the write and the sink may contain a prefix.
    ///
    /// # Errors
    /// Returns the errors of [`Self::to_opc_package`] or of reading the
    /// relationship and content type members under the package limits.
    pub fn to_opc_package_with_source_members(&self) -> Result<OpcPackage> {
        if self.owned_source_shared().is_some() {
            return self.to_opc_package_preserving_source();
        }
        let mut package = self.to_opc_package()?;
        let content_types = self.capture_manifests(&mut package, None)?;
        package.preserve_source_members(
            self.source_artifact(),
            content_types,
            Arc::clone(&self.catalog.content_types),
            self.limits,
        )?;
        self.finish_stage(Ok(package))
    }
}

impl SourceArtifact {
    pub(crate) fn member_index(
        &self,
    ) -> Result<Option<soapberry_zip::PreservationIndex<'_, SourceReader>>> {
        self.snapshot.ensure_current()?;
        let mut scratch = vec![0; soapberry_zip::RECOMMENDED_BUFFER_SIZE];
        let index = self.archive.preservation_index(
            &mut scratch,
            soapberry_zip::office::ArchiveLimits::default(),
        );
        self.snapshot.ensure_current()?;
        Ok(index
            .ok()
            .filter(|index| index.archive_end_offset() == self.len()))
    }

    pub(crate) fn check_publication_source(&self) -> Result<()> {
        self.snapshot.ensure_current()
    }
}
