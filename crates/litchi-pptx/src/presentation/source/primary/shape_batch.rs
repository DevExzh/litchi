//! Publish one bounded direct shape splice through the primary slide edit.
use super::{Arc, Edit, Position, SlideEditSurface, SourcePayload};
use crate::opened::ShapeBatch;
use crate::{Error, Result};

/// Unwrapping an equation can leave its namespace on the surviving
/// shape. The scene is rewritten even though the block has disappeared.
/// A declaration on the tree itself or a URI in text proves nothing.
pub(super) fn has_unwrapped_shape(xml: &[u8]) -> Result<bool> {
    use litchi_ooxml_common::mce::NAMESPACE;
    use litchi_ooxml_common::xml::attributes::BytesStartExt as _;
    use quick_xml::events::Event;

    if memchr::memmem::find(xml, NAMESPACE.as_bytes()).is_none() {
        return Ok(false);
    }
    let mut reader = quick_xml::reader::NsReader::from_reader(xml);
    loop {
        match reader.read_resolved_event()? {
            (ns, Event::Start(tag))
                if crate::namespace::is_presentationml_name(&ns, tag.name(), b"sp") =>
            {
                for attribute in tag.checked_attributes() {
                    let attribute = attribute.map_err(quick_xml::Error::from)?;
                    if attribute.key.as_namespace_binding().is_some()
                        && attribute.value.as_ref() == NAMESPACE.as_bytes()
                    {
                        return Ok(true);
                    }
                }
            },
            (_, Event::Eof) => return Ok(false),
            _ => {},
        }
    }
}

enum Change<'a> {
    Splice(ShapeBatch<'a>),
    Move(Position, Position),
}

impl super::Package {
    /// Continue from published slide XML without copying and reopening the ZIP.
    /// A structural revision or managed source still needs ordinary publication.
    #[doc(hidden)]
    pub fn materialize_slide_batch(&self) -> Result<Option<crate::Package>> {
        if self.topology.is_some()
            || self.deferred.is_some()
            || self.owner.package.execution_context().is_some()
        {
            return Ok(None);
        }
        let mut graph = self.owner.package.to_opc_package_preserving_source()?;
        let mut replace = |name: &super::PackURI, bytes| {
            let original = graph.get_part(name)?.blob_arc();
            graph.try_replace_owned_xml_part_bytes(name, &original, bytes)
        };
        if let Some(bytes) = self.root.edited_bytes() {
            replace(self.owner._presentation.source_partname(), bytes)?;
        }
        for slide in self.overlays.iter() {
            if let Some(bytes) = slide.xml.edited_bytes() {
                replace(&slide.part_uri, bytes)?;
            }
        }
        self.check()?;
        crate::Package::from_opc_package_with_provenance_and_semantic_limits(
            graph,
            true,
            self.owner.semantic_limits.clone(),
        )
        .map(Some)
    }

    /// Check a possible cancellation after exhausting the slide overlay budget.
    #[doc(hidden)]
    pub fn same_eager_content(&self, other: &crate::Package) -> Result<bool> {
        self.check()?;
        let opc = other.opc()?;
        let source = &self.owner.package;
        let root = self.owner._presentation.source_partname();
        if self.root.as_bytes() != opc.get_part(root)?.blob()
            || source.non_part_members() != opc.non_part_members()
        {
            return Ok(false);
        }
        // Check the same part identities, relationships and payloads as
        // the opened package proof, reading only one source part at a time.
        let payload = |name: &super::PackURI, kind: &str, rels: &litchi_opc::Relationships| {
            let part = opc.get_part(name).ok()?;
            (part.partname() == name
                && part.content_type() == kind
                && rels.same_entries(part.rels()))
            .then(|| part.blob())
        };
        if let Some(revision) = &self.topology {
            let parts = revision.prepared.iter_parts()?;
            if parts.len() != opc.part_count() || !revision.prepared.rels().same_entries(opc.rels())
            {
                return Ok(false);
            }
            for part in parts {
                if payload(part.partname(), part.content_type(), part.rels())
                    != Some(part.data()?.as_bytes())
                {
                    return Ok(false);
                }
            }
        } else {
            if source.iter_parts().count() != opc.part_count()
                || !source.rels().same_entries(opc.rels())
            {
                return Ok(false);
            }
            for part in source.iter_parts() {
                let name = part.partname();
                let data;
                let bytes = if name == root {
                    self.root.as_bytes()
                } else if let Some(overlay) = self.overlays.iter().find(|s| &s.part_uri == name) {
                    overlay.xml.as_bytes()
                } else {
                    data = part.data()?;
                    data.as_bytes()
                };
                if payload(name, part.content_type(), part.rels()) != Some(bytes) {
                    return Ok(false);
                }
            }
        }
        self.check()?;
        Ok(true)
    }

    /// Whether another distinct slide would exceed this revision's overlay budget.
    #[doc(hidden)]
    #[must_use]
    pub fn slide_batch_full(&self) -> bool {
        self.topology
            .as_ref()
            .map_or(self.overlays.len(), |revision| revision.data.changes.len())
            >= super::MAX_SOURCE_BACKED_SLIDE_BATCH
    }
}

impl Edit {
    /// Insert adjacent runs with one splice and return the first run's ordinal.
    #[doc(hidden)]
    pub fn insert_runs_located(
        &mut self,
        slide: Position,
        body: crate::opened::TextBody,
        paragraph: Position,
        position: Position,
        properties: &[crate::opened::TextProperties<'_>],
    ) -> Result<Position> {
        self.change_text_body(
            slide,
            body,
            &crate::opened::TextChange::InsertRun {
                paragraph: paragraph.get(),
                position: position.get(),
                properties,
            },
        )
        .and_then(|inserted| {
            inserted
                .ok_or_else(|| Error::Invalid("a text insertion did not produce a position".into()))
        })
    }

    /// Whether a local formatting change must also replay as a topology patch.
    #[doc(hidden)]
    #[must_use]
    pub fn uses_topology_patch(&self) -> bool {
        self.source.topology.is_some() || self.working.topology.is_some()
    }

    /// Reorder siblings on an ordinary source slide without changing how
    /// later edits handle its whitespace. The eager editor handles topology
    /// changes and source policies requiring separate reservations.
    #[doc(hidden)]
    pub fn try_move_drawing(
        &mut self,
        slide: Position,
        from: Position,
        to: Position,
    ) -> Result<bool> {
        if self.uses_topology_patch() {
            return Ok(false);
        }
        Ok(self.change_shapes(slide, Change::Move(from, to))?.is_some())
    }

    /// Apply independent shape commands, returning the original scene and direct shape counts.
    #[doc(hidden)]
    pub fn edit_direct_shapes(
        &mut self,
        slide: Position,
        batch: ShapeBatch<'_>,
    ) -> Result<(usize, usize)> {
        self.change_shapes(slide, Change::Splice(batch))?
            .ok_or_else(|| {
                Error::Invalid("managed shape edits require individual reservations".into())
            })
    }

    // A source splice and an order change share the slide admission and
    // publication path. A managed source needs the individual editor.
    fn change_shapes(
        &mut self,
        slide: Position,
        change: Change<'_>,
    ) -> Result<Option<(usize, usize)>> {
        let surface = match change {
            Change::Splice(ShapeBatch::Append(_)) => SlideEditSurface::Append,
            Change::Splice(ShapeBatch::Remove(_)) => SlideEditSurface::Expanded,
            Change::Move(..) => SlideEditSurface::Local("move_drawing"),
        };
        let cache = Arc::clone(&self.working.owner.text_boxes);
        let physical = self.working.owner.limits;
        let mut counts = Some((0, 0));
        self.stage_slide_edit(
            slide,
            surface,
            |_, _| Ok(None),
            |edit| {
                if edit.context.is_some() {
                    counts = None;
                    return Ok(0);
                }
                let limits =
                    crate::open_options::selected(edit.source.semantic_limits.as_ref()).shape();
                let bytes = edit.working.as_bytes();
                let xml = match change {
                    Change::Move(from, to) => {
                        let Some(next) = crate::opened::Edit::reorder_xml(bytes, limits, from, to)?
                        else {
                            return Ok(0);
                        };
                        next
                    },
                    Change::Splice(batch) => {
                        if let ShapeBatch::Append(items) = batch
                            && edit.source.mce == crate::presentation::transition::SlideMce::Plain
                            && let Some(input) = edit.working.unmanaged_bytes()
                            && let Some((xml, scene, shapes)) = cache.append_batch(
                                input,
                                items,
                                edit.source.max_output_bytes,
                                limits,
                                physical,
                            )
                        {
                            counts = Some((scene, shapes));
                            edit.working = SourcePayload::Edited(xml);
                            edit.operation_used = true;
                            return Ok(1);
                        }
                        let (xml, scene, shapes) =
                            batch.splice(bytes, limits, edit.source.max_output_bytes)?;
                        counts = Some((scene, shapes));
                        xml
                    },
                };
                edit.working = SourcePayload::Edited(Arc::new(xml));
                edit.operation_used = true;
                Ok(1)
            },
        )?;
        Ok(counts)
    }
}

impl super::super::SourceSlide {
    /// Cheap admission hint for the first shape removal. A miss leaves
    /// resolution and the available-child diagnostic to the normal selector.
    #[doc(hidden)]
    pub fn may_have_shape(&self, ordinal: Position) -> Result<bool> {
        let part = self.part()?;
        let xml = part.source_data().as_bytes();
        // A direct p:sp has one non-visual properties element. Nested and
        // inactive shapes can only overcount, so still validate the splice.
        let mut start = 0;
        let possible = memchr::memmem::find_iter(xml, b"nvSpPr")
            .filter(|&at| {
                let prefix = &xml[start..at];
                start = at;
                memchr::memrchr(b'<', prefix)
                    .is_some_and(|open| prefix.get(open + 1) != Some(&b'/'))
            })
            .nth(ordinal.get())
            .is_some();
        self.owner.package.check_execution()?;
        self.owner.package.source_version()?;
        Ok(possible)
    }
}
