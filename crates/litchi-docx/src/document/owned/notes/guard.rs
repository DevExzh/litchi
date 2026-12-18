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
        let leaf = name.rsplit('/').next().ok_or_else(complex)?;
        let mut existing = |owner, rels: &litchi_opc::Relationships| -> Result<()> {
            for rel in rels.iter().filter(|rel| !rel.is_external()) {
                // Resolving a relative directory cannot change a literal
                // final segment. Resolve escaped and indirect paths in full.
                if !kind.matches_relationship(rel.reltype())
                    && let Some(last) = rel.target_path().rsplit('/').next()
                    && !matches!(last, "" | "." | "..")
                    && !last.contains('%')
                    && !last.eq_ignore_ascii_case(leaf)
                {
                    continue;
                }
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
    pub character_style: Option<Arc<str>>,
    pub vanish: Option<bool>,
    pub web_hidden: Option<bool>,
}

#[derive(Default)]
pub(super) struct Target {
    pub runs: Vec<TextRun>,
    pub text: String,
    pub note: Range<usize>,
    pub paragraph: Option<Range<usize>>,
    pub close: Option<usize>,
    pub rich: bool,
    pub visibility: bool,
    pub other_controls: bool,
    pub first_style: Option<Arc<str>>,
}

fn property_bit(name: &[u8]) -> u16 {
    match name {
        b"b" => 1,
        b"i" => 2,
        b"bCs" => 4,
        b"iCs" => 8,
        b"sz" => 16,
        b"szCs" => 32,
        b"color" => 64,
        b"rFonts" => 128,
        b"u" => 256,
        b"rtl" => 512,
        b"cs" => 1024,
        b"vanish" => 2048,
        b"rStyle" => 4096,
        b"webHidden" => 8192,
        b"specVanish" => 16384,
        b"lang" => 32768,
        _ => 0,
    }
}

#[derive(Default)]
struct Scan {
    target: Target,
    run: TextRun,
    scopes: NamespaceCapture,
    marker: bool,
    seen: u16,
    content: part_scan::RunText,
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
            }
            if matches!(name, b"r" | b"t") {
                self.target.rich = true;
            }
            return Ok(());
        }
        match (depth, name) {
            (2, b"p") => {
                self.paragraph_style = None;
                if self.target.paragraph.is_none() {
                    self.target.paragraph = Some(range);
                }
            },
            (3, b"r") => {
                self.run = TextRun {
                    range: range.clone(),
                    open_end: range.end,
                    paragraph_style: self.paragraph_style.clone(),
                    ..TextRun::default()
                };
                self.marker = false;
                self.in_properties = false;
                self.seen = 0;
            },
            (3, b"pPr") => self.paragraph_properties = !empty,
            (
                3,
                b"proofErr" | b"bookmarkStart" | b"bookmarkEnd" | b"commentRangeStart"
                | b"commentRangeEnd" | b"permStart" | b"permEnd",
            ) => {},
            (4, b"rPr") => {
                if self.run.properties.replace(range).is_some() {
                    return Err(complex());
                }
                self.in_properties = !empty;
            },
            (4, b"t" | b"tab" | b"br" | b"lastRenderedPageBreak") => {},
            (4, b"ptab" | b"cr" | b"noBreakHyphen" | b"softHyphen") => {},
            (4, b"commentReference") => {
                self.marker = true;
            },
            (4, mark) if mark == kind.mark().as_bytes() => {
                self.marker = true;
            },
            (5, _) if self.in_properties => {
                let bit = property_bit(name);
                if self.seen & bit != 0 {
                    return Err(complex());
                }
                self.seen |= bit;
                if matches!(name, b"vanish" | b"webHidden" | b"rStyle") {
                    let value = crate::namespace::word_attribute_value(
                        tag,
                        b"val",
                        tag.decoder(),
                        resolver,
                    )?;
                    if name == b"rStyle" {
                        self.run.character_style = Some(Arc::from(value.ok_or_else(complex)?));
                    } else {
                        let on = Some(part_scan::on_off(value.as_deref()).ok_or_else(complex)?);
                        if name == b"vanish" {
                            self.run.vanish = on;
                        } else {
                            self.run.web_hidden = on;
                        }
                    }
                }
            },
            (2..=4, _) => self.target.rich = true,
            (_, b"r" | b"t") => self.target.rich = true,
            _ => {},
        }
        Ok(())
    }

    fn content(&mut self, event: &Event<'_>, end: usize) -> Result<()> {
        // Inspect the mark's own characters before excluding its run.
        let Some(text) = self.content.push::<true>(event, &[])? else {
            return Ok(());
        };
        if self.marker {
            if !text
                .chars()
                .all(|ch| matches!(ch, ' ' | '\t' | '\n' | '\u{a0}'))
            {
                return Err(complex());
            }
        } else if !text.is_empty() {
            self.run.range.end = end;
            let start = self.target.text.len();
            self.content.append_to(&mut self.target.text);
            self.target.other_controls |= self.content.other_controls;
            self.run.characters = start..self.target.text.len();
            self.target.runs.push(std::mem::take(&mut self.run));
        }
        Ok(())
    }
}

/// A line feed denotes an ordinary text-wrapping break, with no clearing.
/// Declarations affect name resolution but are never control properties.
fn plain_control(
    tag: &BytesStart<'_>,
    resolver: &quick_xml::name::NamespaceResolver,
) -> Result<bool> {
    let mut seen = 0u8;
    for attr in tag.checked_attributes() {
        let attr = attr.map_err(|_| complex())?;
        if attr.key.as_ref() == b"xmlns" || attr.key.as_ref().starts_with(b"xmlns:") {
            continue;
        }
        let (namespace, key) = resolver.resolve_attribute(attr.key);
        if !crate::namespace::is_wordprocessing_namespace(&namespace) {
            continue;
        }
        let (bit, default) = match (tag.local_name().as_ref(), key.as_ref()) {
            (b"br", b"type") => (1, "textWrapping"),
            (b"br", b"clear") => (2, "none"),
            _ => return Ok(false),
        };
        if seen & bit != 0 {
            return Err(complex());
        }
        seen |= bit;
        let value = attr
            .decoded_and_normalized_value(quick_xml::XmlVersion::Explicit1_0, tag.decoder())
            .map_err(|_| complex())?;
        if value != default {
            return Ok(false);
        }
    }
    Ok(true)
}

impl Scan {
    // Preserve property extensions as a unit. Never interpret a foreign
    // descendant as a Word property or allow it to supply run content.
    fn metadata(&self, depth: usize, uri: &[u8], name: &[u8], formatting: bool) -> bool {
        const W14: &[u8] = b"http://schemas.microsoft.com/office/word/2010/wordml";
        const W15: &[u8] = b"http://schemas.microsoft.com/office/word/2012/wordml";
        if uri == b"http://schemas.openxmlformats.org/markup-compatibility/2006"
            || matches!(
                name,
                b"r" | b"t"
                    | b"rPr"
                    | b"pPr"
                    | b"pStyle"
                    | b"tab"
                    | b"br"
                    | b"ptab"
                    | b"cr"
                    | b"noBreakHyphen"
                    | b"softHyphen"
            )
        {
            return false;
        }
        if self.paragraph_properties && depth == 4 {
            return !formatting || name == b"extLst" || (uri == W15 && name == b"collapsed");
        }
        self.in_properties
            && depth == 5
            && ((!formatting && property_bit(name) == 0)
                || (uri == W14 && matches!(name, b"ligatures" | b"glow" | b"shadow")))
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
        let mut opaque = None;
        let mut depth = 0usize;
        let mut nodes = 0usize;
        let mut namespace = None;
        let offset = |position| origin.offset(position).ok_or_else(complex);
        loop {
            let start = offset(reader.buffer_position())?;
            let event = reader.read_event().map_err(|_| complex())?;
            let end = offset(reader.buffer_position())?;
            if selected && !scan.target.rich && depth >= 3 && opaque.is_none() {
                scan.content(&event, end)?;
            }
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
                    if tag.attributes_raw().contains(&b'&')
                        || (selected && word && property_bit(name) != 0)
                    {
                        for attr in tag.checked_attributes() {
                            let attr = attr.map_err(|_| complex())?;
                            let key = attr.key.as_ref();
                            if key == b"xmlns" || key.starts_with(b"xmlns:") {
                                if attr.value.contains(&b'&') {
                                    return Err(complex());
                                }
                            } else if selected
                                && word
                                && property_bit(name) != 0
                                && !same(resolver.resolve_attribute(attr.key).0)
                            {
                                return Err(complex());
                            }
                        }
                    }
                    if opaque.is_some() {
                        if word
                            || !matches!(resolved, ResolveResult::Bound(_))
                            || matches!(
                                name,
                                b"AlternateContent"
                                    | b"r"
                                    | b"t"
                                    | b"tab"
                                    | b"br"
                                    | b"cr"
                                    | b"ptab"
                                    | b"noBreakHyphen"
                                    | b"softHyphen"
                            )
                        {
                            return Err(complex());
                        }
                    } else if name == kind.local_name().as_bytes() && word {
                        let (identity, ty) = crate::footnote::note_metadata(&tag, resolver)?;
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
                        if !same(resolved.clone()) {
                            let ResolveResult::Bound(Namespace(uri)) = resolved else {
                                return Err(complex());
                            };
                            if word || !scan.metadata(depth, uri, name, details) {
                                return Err(complex());
                            }
                            if !empty {
                                opaque = Some(depth);
                                depth += 1;
                            }
                            continue;
                        }
                        if matches!(name, b"vanish" | b"webHidden" | b"specVanish") {
                            scan.target.visibility = true;
                        }
                        if matches!(name, b"br" | b"tab") && !tag.attributes_raw().is_empty() {
                            // Tab stops in pPr and spacing inside the reference
                            // run do not contribute characters to note text.
                            if scan.target.rich {
                                scan.target.other_controls |= !plain_control(&tag, resolver)?;
                            } else if depth == 4 && !scan.paragraph_properties {
                                scan.content.other_controls |= !plain_control(&tag, resolver)?;
                            }
                        }
                        // Once an unsupported wrapper is seen, its nested
                        // content cannot contribute direct replacement spans.
                        if !scan.target.rich {
                            scan.start(kind, depth, &tag, resolver, start..end, empty)?;
                            if depth == 4
                                && scan.paragraph_properties
                                && name == b"pStyle"
                                && scan.target.close.is_none()
                            {
                                scan.target.first_style = scan.paragraph_style.clone();
                            }
                            if details && depth == 3 && name == b"r" {
                                scan.run.bindings = Some(scan.scopes.capture(resolver)?);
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
                    if let Some(root) = opaque {
                        if root == depth {
                            opaque = None;
                        }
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
        Ok(scan.target)
    }
}
