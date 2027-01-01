//! Keep slide references in the same opened-package patch as the deletion.
use super::{Edit, Slide, invalid, picture::unqualified_value, splice::Splice};
use crate::hyperlinks::link;
use crate::opened::xml;
use crate::shape::zoom::frame;
use crate::{Error, Result, SlideRemovalRefusal};
use litchi_core::xml::ReaderOrigin;
use litchi_ooxml_common::xml::attributes::BytesStartExt as _;
use litchi_opc::{
    PackURI, Part, Relationships,
    constants::{content_type as ct, relationship_type as rt},
};
use quick_xml::{NsReader, events::Event, name::Namespace, name::ResolveResult};
use std::collections::{BTreeMap, BTreeSet};

mod group;

impl Error {
    pub(crate) const fn noncanonical_slide_edge() -> Self {
        Self::refused(
            litchi_core::edit::RefusalKind::UnsupportedContent,
            "slide_removal",
            "the source patch cannot restore the spelling of this relationship. Use a whole-package edit",
        )
    }

    /// Whether a source-only slide removal needs a whole-package patch.
    #[doc(hidden)]
    pub fn needs_slide_removal_patch(&self) -> bool {
        self.slide_has_other_owners() || self.refusal() == Self::noncanonical_slide_edge().refusal()
    }

    fn slide_has_other_owners(&self) -> bool {
        self.refusal() == Self::slide_removal_refused(SlideRemovalRefusal::SharedOwner).refusal()
    }
}

impl Edit {
    /// Remove the slide and report changes to jumps and custom shows by name.
    #[doc(hidden)]
    pub fn remove_slide_with_links(&mut self, index: usize) -> Result<Vec<String>> {
        self.ensure_ready()?;
        let root = self.source_ref()?.presentation_name.clone();
        let mut warnings = Vec::new();
        let mut section_first = None;
        if let Some(slide) = self.slides.get(index)
            && let Some((warning, first)) = crate::opened::sections::removing(
                self.working.get_part(&root)?.blob(),
                slide.id,
                index,
            )?
        {
            warnings.push(warning);
            section_first = first;
        }
        match self.remove_slide(index) {
            Ok(_) => return Ok(warnings),
            Err(e) if e.slide_has_other_owners() => {},
            Err(e) => return Err(e),
        }
        let mut staged = self.clone();
        let selected = &self.slides[index];
        let main = self.working.get_part(&root)?;
        if memchr::memmem::find(main.blob(), b"custShow").is_some() {
            let updated = remove_show_entries(main.blob(), selected, index, &mut warnings)?;
            if let Some(xml) = updated {
                staged.working.get_part_mut(&root)?.set_blob(xml);
            }
        }
        let successor = self.slides.get(index + 1).map(|s| &s.part_name);
        let section = self
            .slides
            .iter()
            .find(|s| Some(s.id) == section_first)
            .map(|s| &s.part_name);
        for (number, owner) in self.slides.iter().enumerate() {
            let part = self.working.get_part(&owner.part_name)?;
            let ids = jump_ids(part.rels(), selected)?;
            if ids.is_empty() {
                continue;
            }
            if number == index {
                // A self-link disappears with its owner.
                let slide = staged.working.get_part_mut(&owner.part_name)?;
                for id in ids {
                    slide.rels_mut().remove(&id);
                }
                warnings.push(format!("Removed a self-link on slide {}.", index + 1));
                continue;
            }
            let mut zooms = BTreeSet::new();
            let mut frames = Vec::new();
            if memchr::memmem::find(part.blob(), b"AlternateContent").is_some() {
                frame::scan_frames(part.blob(), true, &mut |site| {
                    if site.frame.target == Some(selected.id) {
                        zooms.insert(site.frame.id);
                        warnings.push(format!(
                            "Removed slide zoom {:?} on slide {} targeting slide {}.",
                            site.frame.name,
                            number + 1,
                            index + 1
                        ));
                        frames.push((site.block, "removed"));
                    } else {
                        frames.push((site.block, site.frame.kind));
                    }
                    Ok(())
                })?;
            }
            // Validate the remaining references before the zoom writer can
            // release the fallback's relationship or shift its source offsets.
            let slide = staged.working.get_part_mut(&owner.part_name)?;
            change_jumps(
                slide,
                &ids,
                [successor, section],
                &frames,
                (&format!("slide {}", number + 1), index),
                self.semantic_limits().shape().output_bytes(),
                &mut warnings,
            )?;
            if !zooms.is_empty() {
                staged.edit_slide_zooms(number, &zooms, None)?;
            }
        }
        // The removed slide's own notes leave with it. Their backlink is
        // structural, even if another notes page jumps to this same slide.
        let notes = self
            .working
            .get_part(&selected.part_name)?
            .rels()
            .iter()
            .find(|r| matches!(r.reltype(), rt::NOTES_SLIDE | rt::STRICT_NOTES_SLIDE))
            .map(|r| r.target_partname())
            .transpose()?;
        for owner in self.working.iter_parts() {
            let label = match owner.content_type() {
                ct::PML_SLIDE_MASTER => "slide master",
                ct::PML_SLIDE_LAYOUT => "slide layout",
                ct::PML_NOTES_SLIDE
                    if !notes
                        .as_ref()
                        .is_some_and(|n| n.is_equivalent_to(owner.partname())) =>
                {
                    "notes page"
                },
                _ => continue,
            };
            let ids = jump_ids(owner.rels(), selected)?;
            if !ids.is_empty() {
                let place = format!("{label} {}", owner.partname().filename());
                change_jumps(
                    staged.working.get_part_mut(owner.partname())?,
                    &ids,
                    [successor, section],
                    &[],
                    (&place, index),
                    self.semantic_limits().shape().output_bytes(),
                    &mut warnings,
                )?;
            }
        }
        staged.remove_slide(index)?;
        *self = staged;
        Ok(warnings)
    }
}

fn jump_ids(rels: &Relationships, selected: &Slide) -> Result<BTreeSet<String>> {
    let mut ids = BTreeSet::new();
    for rel in rels.iter() {
        if !rel.is_external()
            && crate::parts::is_relationship_type(rel.reltype(), rt::SLIDE, "slide")
            && rel.target_partname()?.is_equivalent_to(&selected.part_name)
            && rel.target_query().is_none()
            && rel.target_fragment().is_none()
        {
            ids.insert(rel.r_id().to_owned());
        }
    }
    Ok(ids)
}

fn remove_show_entries(
    xml: &[u8],
    selected: &Slide,
    index: usize,
    warnings: &mut Vec<String>,
) -> Result<Option<Vec<u8>>> {
    let mut reader = NsReader::from_reader(xml);
    let origin = ReaderOrigin::of(xml);
    let mut splice = Splice::default();
    static PATH: &[&[u8]] = &[
        b"presentation",
        b"custShowLst",
        b"custShow",
        b"sldLst",
        b"sld",
    ];
    let mut path = Vec::new();
    let mut show = None;
    let mut ordinal = 0;
    let mut nodes = 0;
    loop {
        let start = xml::position(&reader, origin)?;
        let event = crate::namespace::reader::identity_event(&mut reader)?;
        let opens = matches!(event, Event::Start(_));
        match event {
            Event::Start(e) | Event::Empty(e) => {
                xml::bump(&mut nodes)?;
                let (ns, name) = reader.resolver().resolve_element(e.name());
                let known = xml::is_presentation_namespace(&ns)
                    && path.last().copied().unwrap_or(true)
                    && PATH.get(path.len()).copied() == Some(name.as_ref());
                if known && path.len() == 2 {
                    ordinal += 1;
                    show = Some(
                        link::attribute(&reader, &e, b"name", false)?
                            .filter(|s| !s.is_empty())
                            .unwrap_or_else(|| format!("unnamed show {ordinal}")),
                    );
                }
                if known
                    && path.len() == 4
                    && link::attribute(&reader, &e, b"id", true)?.as_deref()
                        == Some(&selected.relationship_id)
                {
                    if opens {
                        reader.read_to_end(e.name())?;
                    }
                    splice.replace(start..xml::position(&reader, origin)?, "");
                    if let Some(show) = show.take() {
                        warnings.push(format!(
                            "Removed slide {} from custom show {show:?}.",
                            index + 1
                        ));
                    }
                } else if opens {
                    path.push(known);
                }
            },
            Event::End(_) => {
                path.pop();
            },
            Event::Eof => break,
            _ => {},
        }
    }
    if splice.edits.is_empty() {
        Ok(None)
    } else {
        splice.apply(xml, xml.len()).map(Some)
    }
}

fn change_jumps(
    part: &mut dyn Part,
    ids: &BTreeSet<String>,
    [next, section]: [Option<&PackURI>; 2],
    frames: &[(std::ops::Range<usize>, &'static str)],
    (place, index): (&str, usize),
    limit: usize,
    warnings: &mut Vec<String>,
) -> Result<()> {
    let payload = part.blob_arc();
    let xml = payload.as_slice();
    let origin = ReaderOrigin::of(xml);
    let mut reader = NsReader::from_reader(xml);
    let mut edits = Splice::default();
    let mut retained = BTreeMap::new();
    let mut nodes = 0;
    let unsupported = || {
        Error::refused(
            litchi_core::edit::RefusalKind::UnsupportedContent,
            "slide_removal",
            "another feature shares a slide jump. Remove that reference in PowerPoint first",
        )
    };
    // The nonvisual name precedes both the click on the drawing and
    // actions in its text runs. Restore the parent when leaving a group.
    let mut depth = 0usize;
    let mut drawings = Vec::new();

    loop {
        let start = xml::position(&reader, origin)?;
        let event = crate::namespace::reader::identity_event(&mut reader)?;
        let opens = matches!(event, Event::Start(_));
        let e = match event {
            Event::Start(e) | Event::Empty(e) => e,
            Event::End(_) => {
                depth = depth
                    .checked_sub(1)
                    .ok_or_else(|| invalid("unbalanced slide drawing"))?;
                if drawings.last().is_some_and(|(at, _, _)| *at == depth) {
                    drawings.pop();
                }
                continue;
            },
            Event::Eof => break,
            _ => continue,
        };
        xml::bump(&mut nodes)?;
        let (ns, local) = reader.resolver().resolve_element(e.name());
        if xml::is_presentation_namespace(&ns) {
            match local.as_ref() {
                b"sp" | b"pic" | b"grpSp" | b"cxnSp" | b"graphicFrame" if opens => {
                    drawings.push((depth, false, None));
                },
                b"cNvPr" if !drawings.is_empty() => {
                    if let Some((_, _, name)) = drawings.last_mut() {
                        *name =
                            link::attribute(&reader, &e, b"name", false)?.filter(|s| !s.is_empty());
                        if name.is_none() {
                            *name = link::attribute(&reader, &e, b"id", false)?
                                .map(|id| format!("shape {id}"));
                        }
                    }
                },
                _ => {},
            }
        }
        depth += usize::from(opens);
        for attr in e.checked_attributes() {
            let attr = attr.map_err(|e| Error::Xml(e.to_string()))?;
            let (space, key) = reader.resolver().resolve_attribute(attr.key);
            if !link::relationship_namespace(&space) {
                continue;
            }
            let id = attr.decoded_and_normalized_value(
                quick_xml::XmlVersion::Implicit1_0,
                reader.decoder(),
            )?;
            let Some(id) = ids.get(id.as_ref()) else {
                continue;
            };
            let (ns, local) = reader.resolver().resolve_element(e.name());
            let drawing = matches!(
                ns,
                ResolveResult::Bound(Namespace(
                    b"http://schemas.openxmlformats.org/drawingml/2006/main"
                        | b"http://purl.oclc.org/ooxml/drawingml/main"
                ))
            );
            let frame = frames
                .get(frames.partition_point(|(span, _)| span.end <= start))
                .filter(|(span, _)| span.contains(&start));
            if !drawing
                || !matches!(
                    local.as_ref(),
                    b"hlinkClick" | b"hlinkHover" | b"hlinkMouseOver"
                )
                || key.as_ref() != b"id"
                || matches!(frame, Some((_, "slide")))
            {
                return Err(unsupported());
            }
            let (kind, destination) = match frame {
                Some((_, "removed")) => continue,
                Some((_, "summary")) => ("summary zoom", section),
                Some((_, "section")) => ("section zoom", section),
                _ => ("jump", next),
            };
            let tag = &xml[start..xml::position(&reader, origin)?];
            let span = unqualified_value(tag, attr.key.as_ref())
                .ok_or_else(|| invalid("missing slide link ID"))?;
            let action = if destination.is_some() {
                "Redirected"
            } else {
                "Disabled"
            };
            let (reported, name) = drawings
                .last_mut()
                .map_or((false, None), |(_, reported, name)| {
                    (std::mem::replace(reported, true), name.as_deref())
                });
            if !reported {
                let name = name.unwrap_or("unnamed drawing");
                warnings.push(format!(
                    "{action} {kind} from {name:?} on {place} after removing slide {}.",
                    index + 1
                ));
            }
            if let Some(target) = destination {
                // One relationship can serve both a section preview and a
                // regular jump. Split it only if their destinations diverge.
                if *retained.entry(id).or_insert(target) != target {
                    let reltype = part
                        .rels()
                        .get(id)
                        .ok_or_else(unsupported)?
                        .reltype()
                        .to_owned();
                    let path = target.relative_ref(part.partname().base_uri());
                    let new = part.relate_to(&path, &reltype);
                    edits.replace(
                        start + span.start..start + span.end,
                        super::links::escape_attribute(&new),
                    );
                }
            } else {
                edits.replace(start + span.start..start + span.end, "");
                if let Some(span) = unqualified_value(tag, b"action") {
                    edits.replace(start + span.start..start + span.end, "ppaction://noaction");
                }
            }
        }
    }
    if !edits.edits.is_empty() {
        part.set_blob(edits.apply(xml, limit)?);
    }
    for id in ids {
        if let Some(target) = retained.get(id) {
            let path = target.relative_ref(part.partname().base_uri());
            part.rels_mut().retarget(id, path)?;
        } else {
            part.rels_mut().remove(id);
        }
    }
    Ok(())
}
