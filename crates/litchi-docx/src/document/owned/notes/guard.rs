//! Resolve a note for mutation in the original part. The visible catalog may
//! have selected a compatibility branch or discarded ignorable markup.

use super::{Edit, Error, NoteKind, Package, Refusal, Result, not_found, part_scan};
use crate::namespace::{NamespaceBindings, NamespaceCapture};
use litchi_core::xml::ReaderOrigin;
use litchi_ooxml_common::xml::attributes::BytesStartExt as _;
use litchi_opc::PackURI;
use quick_xml::events::{BytesStart, Event};
use quick_xml::name::{Namespace, ResolveResult};
use quick_xml::reader::NsReader;
use std::ops::Range;
use std::sync::Arc;

pub(super) const fn complex() -> Error {
    Error::Refused {
        position: 0,
        reason: Refusal::ComplexContent,
    }
}

impl Edit<Package> {
    /// Only the main part may own this payload. Include the package root,
    /// other stories, and the relationships staged by the same edit.
    pub(super) fn note_target(&self, kind: NoteKind) -> Result<(String, Arc<Vec<u8>>)> {
        let (name, _) = self
            .related_part(kind.relationship(self.is_strict()?))?
            .ok_or_else(not_found)?;
        let xml = self.part_payload(&name)?.ok_or_else(not_found)?;
        let package = self.package.opc_package();
        let main = package.main_document_part().map_err(crate::Error::from)?;
        let mut incoming = 0;
        let mut owners = 0;
        let mut count = |owner: Option<&str>, ty: &str, target: &str| {
            if owner == Some(main.partname().as_str()) && kind.matches_relationship(ty) {
                owners += 1;
            }
            if target.eq_ignore_ascii_case(&name) {
                incoming += 1;
            }
        };
        let mut existing = |owner, rels: &litchi_opc::Relationships| -> Result<()> {
            for rel in rels.iter().filter(|rel| !rel.is_external()) {
                match rel.target_partname() {
                    Ok(target) => count(owner, rel.reltype(), target.as_str()),
                    // An invalid notes URI can still alias this part in
                    // a reader that decodes escaped path segments.
                    Err(_) if kind.matches_relationship(rel.reltype()) => return Err(complex()),
                    Err(_) => {},
                }
            }
            Ok(())
        };
        existing(None, package.rels())?;
        for part in package.iter_parts() {
            existing(Some(part.partname().as_str()), part.rels())?;
        }
        self.inner_ref(|edit| {
            let mut staged = |owner: &str, rel: &crate::document::TransferRelationship| {
                if !rel.external
                    && let Ok(uri) = PackURI::new(owner.to_owned())
                    && let Ok(target) = PackURI::from_rel_ref(uri.base_uri(), &rel.target)
                {
                    count(Some(owner), &rel.relationship_type, target.as_str());
                }
            };
            for (change, forward) in edit.staged_graph_changes() {
                if forward {
                    for rel in change.relationships.iter() {
                        staged(main.partname().as_str(), rel);
                    }
                    for owned in change.part_relationships.iter() {
                        staged(&owned.part, &owned.relationship);
                    }
                    for part in change.parts.iter() {
                        for rel in part.relationships.iter() {
                            staged(&part.name, rel);
                        }
                    }
                }
            }
        })?;
        if incoming != 1 || owners != 1 {
            return Err(complex());
        }
        Ok((name, xml))
    }
}

/// A physical run, including the namespace context for a property splice.
/// Text-only writes need no per-run namespace snapshots.
#[derive(Default)]
pub(super) struct TextRun {
    pub range: Range<usize>,
    pub open_end: usize,
    pub properties: Option<Range<usize>>,
    pub bindings: Option<NamespaceBindings>,
    pub characters: Range<usize>,
    pub paragraph_style: Option<Arc<str>>,
}

#[derive(Default)]
pub(super) struct Target {
    pub runs: Vec<TextRun>,
    pub text: String,
    pub note: Range<usize>,
    pub paragraph: Option<Range<usize>>,
    pub close: Option<usize>,
    pub rich: bool,
    pub lossy: bool,
}

fn formatting(name: &[u8]) -> bool {
    matches!(
        name,
        b"b" | b"i"
            | b"bCs"
            | b"iCs"
            | b"sz"
            | b"szCs"
            | b"color"
            | b"rFonts"
            | b"u"
            | b"rtl"
            | b"cs"
    )
}

#[derive(Default)]
struct Scan {
    target: Target,
    run: TextRun,
    scopes: NamespaceCapture,
    reference: bool,
    marker: bool,
    seen: Vec<Vec<u8>>,
    in_properties: bool,
    paragraph_properties: bool,
    paragraph_style: Option<Arc<str>>,
}

impl Scan {
    fn start(
        &mut self,
        kind: NoteKind,
        depth: usize,
        tag: &BytesStart<'_>,
        resolver: &quick_xml::name::NamespaceResolver,
        range: Range<usize>,
        empty: bool,
    ) -> Result<()> {
        let local = tag.local_name();
        let name = local.as_ref();
        if part_scan::FIELD_MARKUP.contains(&name)
            || matches!(
                name,
                b"ins"
                    | b"del"
                    | b"moveFrom"
                    | b"moveTo"
                    | b"sdt"
                    | b"rPrChange"
                    | b"pPrChange"
                    | b"delInstrText"
                    | b"delText"
                    | b"footnote"
                    | b"endnote"
            )
        {
            self.target.rich = true;
        }
        if self.paragraph_properties {
            if depth == 4 && name == b"pStyle" {
                self.paragraph_style =
                    crate::namespace::word_attribute_value(tag, b"val", tag.decoder(), resolver)?
                        .map(Arc::from);
                self.target.lossy |= self.paragraph_style.as_deref() != Some(kind.text_style());
            } else {
                self.target.lossy = true;
            }
            if matches!(name, b"r" | b"t") {
                self.target.rich = true;
            }
            return Ok(());
        }
        match (depth, name) {
            (2, b"p") => {
                self.paragraph_style = None;
                self.target.lossy |= self.target.paragraph.is_some();
                if self.target.paragraph.is_none() {
                    self.target.paragraph = Some(range);
                }
            },
            (3, b"r") => {
                self.run = TextRun {
                    range: range.clone(),
                    open_end: range.end,
                    ..TextRun::default()
                };
                self.marker = false;
                self.in_properties = false;
                self.seen.clear();
            },
            (3, b"pPr") => self.paragraph_properties = !empty,
            (
                3,
                b"proofErr" | b"bookmarkStart" | b"bookmarkEnd" | b"commentRangeStart"
                | b"commentRangeEnd",
            ) => self.target.lossy = true,
            (4, b"rPr") => {
                if self.run.properties.replace(range).is_some() {
                    return Err(complex());
                }
                self.in_properties = !empty;
            },
            (4, b"t" | b"tab" | b"lastRenderedPageBreak") => {},
            (4, b"br") => self.target.lossy |= tag.attributes().next().is_some(),
            (4, b"cr" | b"noBreakHyphen" | b"softHyphen") => self.target.lossy = true,
            (4, b"commentReference") => {
                self.marker = true;
                self.target.lossy = true;
            },
            (4, mark) if mark == kind.mark().as_bytes() => {
                self.marker = true;
                self.target.lossy |= self.reference || !self.target.runs.is_empty();
                self.reference = true;
            },
            (5, _) if self.in_properties && formatting(name) => {
                if self.seen.iter().any(|key| key == name) {
                    return Err(complex());
                }
                self.seen.push(name.to_vec());
            },

            (2..=4, _) => self.target.rich = true,
            (_, b"r" | b"t") => self.target.rich = true,
            _ => {},
        }
        Ok(())
    }

    fn finish_run(&mut self, xml: &[u8], end: usize) -> Result<()> {
        self.run.range.end = end;
        let bytes = &xml[self.run.range.clone()];
        if self.marker {
            // A tab that separates the mark from its text belongs to the
            // reference. A mark sharing a run with visible text is ambiguous.
            let visible = part_scan::run_text(bytes, &[])?;
            if !visible.is_empty() || bytes.windows(9).any(|s| s == b"<![CDATA[") {
                return Err(complex());
            }
            self.target.lossy |= bytes
                .windows(3)
                .any(|w| w == b"tab" || w == b":br" || w == b":cr");
        } else {
            let content = part_scan::note_text(bytes)?;
            if !content.is_empty() {
                let start = self.target.text.len();
                self.target.text.push_str(&content);
                self.run.characters = start..self.target.text.len();
                self.target.runs.push(std::mem::take(&mut self.run));
            }
        }
        Ok(())
    }
}

impl Target {
    /// Resolve and index only the selected direct note. Walk the rest of
    /// the part for duplicate identities (including hidden branches) and
    /// escaped namespace bindings, without retaining its elements.
    pub(super) fn resolve(xml: &[u8], kind: NoteKind, id: u32, details: bool) -> Result<Self> {
        let origin = ReaderOrigin::of(xml);
        let mut reader = NsReader::from_reader(xml);
        let mut scan = Scan::default();
        let mut selected = false;
        let mut depth = 0usize;
        let mut nodes = 0usize;
        let mut namespace = None;
        let offset = |position| origin.offset(position).ok_or_else(complex);
        loop {
            let start = offset(reader.buffer_position())?;
            let event = reader.read_event().map_err(|_| complex())?;
            let end = offset(reader.buffer_position())?;
            let empty = matches!(event, Event::Empty(_));
            match event {
                Event::Start(tag) | Event::Empty(tag) => {
                    nodes += 1;
                    if depth >= 256 || nodes > 1_000_000 {
                        return Err(complex());
                    }
                    let local = tag.local_name();
                    let name = local.as_ref();
                    let resolver = reader.resolver();
                    let resolved = resolver.resolve_element(tag.name()).0;
                    let word = crate::namespace::is_wordprocessing_namespace(&resolved);
                    if depth == 0 {
                        if namespace.is_some() || !word || name != kind.part_root().as_bytes() {
                            return Err(complex());
                        }
                        namespace = Some(
                            if matches!(resolved, ResolveResult::Bound(Namespace(uri)) if uri==super::WORD_NAMESPACE.as_bytes())
                            {
                                super::WORD_NAMESPACE.as_bytes()
                            } else {
                                super::STRICT_WORD_NAMESPACE.as_bytes()
                            },
                        );
                    }
                    let same = |binding: ResolveResult<'_>| matches!(binding,ResolveResult::Bound(Namespace(uri)) if Some(uri)==namespace);
                    if tag.attributes_raw().contains(&b'&') || (selected && formatting(name)) {
                        for attr in tag.checked_attributes() {
                            let attr = attr.map_err(|_| complex())?;
                            let key = attr.key.as_ref();
                            if key == b"xmlns" || key.starts_with(b"xmlns:") {
                                if attr.value.contains(&b'&') {
                                    return Err(complex());
                                }
                            } else if selected
                                && formatting(name)
                                && !same(resolver.resolve_attribute(attr.key).0)
                            {
                                return Err(complex());
                            }
                        }
                    }
                    if name == kind.local_name().as_bytes() && word {
                        let (identity, ty) = crate::footnote::note_metadata(&tag, |key| {
                            crate::namespace::is_wordprocessing_namespace(
                                &resolver.resolve_attribute(key).0,
                            )
                        })?;
                        if identity == Some(id) {
                            if depth != 1
                                || scan.target.note.end != 0
                                || !ty.is_normal()
                                || !same(resolved)
                            {
                                return Err(complex());
                            }
                            scan.target.note = start..end;
                            selected = !empty;
                        }
                    } else if selected {
                        if !same(resolved) {
                            return Err(complex());
                        }
                        // Once an unsupported wrapper is seen, its nested
                        // content cannot contribute direct replacement spans.
                        if !scan.target.rich {
                            scan.start(kind, depth, &tag, resolver, start..end, empty)?;
                            if details && depth == 3 && name == b"r" {
                                scan.run.bindings = Some(scan.scopes.capture(resolver)?);
                                scan.run.paragraph_style = scan.paragraph_style.clone();
                            }
                        }
                    }
                    if !empty {
                        depth += 1;
                    }
                },
                Event::End(tag) => {
                    depth = depth.checked_sub(1).ok_or_else(complex)?;
                    if !selected {
                        continue;
                    }
                    match (depth, tag.local_name().as_ref()) {
                        (1, _) => {
                            selected = false;
                            scan.target.note.end = end;
                        },
                        (2, b"p") => {
                            scan.target.close.get_or_insert(start);
                        },
                        (3, b"pPr") => scan.paragraph_properties = false,
                        (3, b"r") if !scan.target.rich => scan.finish_run(xml, end)?,
                        (4, b"rPr") => {
                            scan.in_properties = false;
                            if let Some(p) = &mut scan.run.properties {
                                p.end = end;
                            }
                        },
                        _ => {},
                    }
                },
                Event::DocType(_) => return Err(complex()),
                Event::Eof => break,
                _ => {},
            }
        }
        if depth != 0 || scan.target.note.end == 0 {
            return Err(not_found());
        }
        scan.target.lossy |= !scan.reference;
        Ok(scan.target)
    }
}
