//! Resolve a note for mutation in the original part. The visible catalog may
//! have selected a compatibility branch or discarded ignorable markup.

use super::{Edit, Error, NoteKind, Package, Refusal, Result, Tree, not_found, part_scan};
use litchi_ooxml_common::xml::attributes::BytesStartExt as _;
use litchi_opc::PackURI;
use quick_xml::events::Event;
use quick_xml::name::{Namespace, ResolveResult};
use quick_xml::reader::NsReader;

pub(super) const fn complex() -> Error {
    Error::Refused {
        position: 0,
        reason: Refusal::ComplexContent,
    }
}

impl Edit<Package> {
    /// Only the main part may own this payload. Include the package root,
    /// other stories, and the relationships staged by the same edit.
    pub(super) fn note_target(&self, kind: NoteKind) -> Result<(String, Vec<u8>)> {
        let (name, xml) = self.notes_part(kind)?;
        let package = self.package.opc_package();
        let main = package.main_document_part().map_err(crate::Error::from)?;
        let mut incoming = 0;
        let mut owners = 0;
        let suffix = format!("/{}", kind.part_root());
        let mut count = |owner: Option<&str>, ty: &str, target: &str| {
            if owner == Some(main.partname().as_str()) && ty.ends_with(&suffix) {
                owners += 1;
            }
            if target.eq_ignore_ascii_case(&name) {
                incoming += 1;
            }
        };
        let mut existing = |owner, rels: &litchi_opc::Relationships| {
            for rel in rels.iter().filter(|rel| !rel.is_external()) {
                if let Ok(target) = rel.target_partname() {
                    count(owner, rel.reltype(), target.as_str());
                }
            }
        };
        existing(None, package.rels());
        for part in package.iter_parts() {
            existing(Some(part.partname().as_str()), part.rels());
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

pub(super) struct Target {
    pub tree: Tree,
    pub note: usize,
    pub runs: Vec<usize>,
}

impl Target {
    pub(super) fn resolve(xml: &[u8], kind: NoteKind, id: u32, strict: bool) -> Result<Self> {
        let tree = part_scan::scan(xml, 6).map_err(Error::Document)?;
        let note = {
            let mut matches = tree.children(0).filter(|&at| {
                tree.elements[at]
                    .attribute(b"id")
                    .and_then(|v| v.trim().parse::<i64>().ok())
                    == Some(i64::from(id))
            });
            let note = matches.next().ok_or_else(not_found)?;
            if matches.next().is_some()
                || id == 0
                || super::find_note(&tree, kind, id) != Some(note)
            {
                return Err(complex());
            }
            note
        };
        let owner = &tree.elements[note];
        let namespace = if strict {
            super::STRICT_WORD_NAMESPACE
        } else {
            super::WORD_NAMESPACE
        };
        let word = |binding: ResolveResult<'_>| matches!(binding, ResolveResult::Bound(Namespace(uri)) if uri == namespace.as_bytes());
        // The shallow splice index stores local names. Prove its interpretation
        // against expanded names before using any of its ranges.
        let mut reader = NsReader::from_reader(xml);
        let mut depth = 0;
        let mut selected = false;
        let mut child = 0;
        let ordinal = tree.children(0).take_while(|&i| i != note).count();
        loop {
            let event = reader.read_event().map_err(|_| complex())?;
            let empty = matches!(event, Event::Empty(_));
            match event {
                Event::Start(tag) | Event::Empty(tag) => {
                    let local = tag.local_name();
                    let name = local.as_ref();
                    if depth == 1 {
                        selected = child == ordinal;
                        child += 1;
                    }
                    if (depth <= 1 || selected)
                        && (!word(reader.resolver().resolve_element(tag.name()).0)
                            || (depth == 0 && name != kind.part_root().as_bytes())
                            || (depth == 1 && name != kind.local_name().as_bytes())
                            || (depth > 1
                                && matches!(
                                    name,
                                    b"ins"
                                        | b"del"
                                        | b"moveFrom"
                                        | b"moveTo"
                                        | b"sdt"
                                        | b"rPrChange"
                                        | b"pPrChange"
                                        | b"fldSimple"
                                        | b"fldChar"
                                        | b"instrText"
                                        | b"delInstrText"
                                        | b"delText"
                                        | b"footnote"
                                        | b"endnote"
                                ))
                            || (selected
                                && matches!(name, b"r" | b"t")
                                && depth != if name == b"r" { 3 } else { 4 }))
                    {
                        return Err(complex());
                    }
                    for attr in tag.checked_attributes() {
                        let attr = attr.map_err(|_| complex())?;
                        let key = attr.key.as_ref();
                        if key == b"xmlns" || key.starts_with(b"xmlns:") {
                            if attr.value.contains(&b'&')
                                || (depth == 1 && matches!(key, b"xmlns:id" | b"xmlns:type"))
                            {
                                return Err(complex());
                            }
                            continue;
                        }
                        if ((depth == 1
                            && matches!(attr.key.local_name().as_ref(), b"id" | b"type"))
                            || (selected
                                && matches!(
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
                                )))
                            && !word(reader.resolver().resolve_attribute(attr.key).0)
                        {
                            return Err(complex());
                        }
                    }
                    if !empty {
                        depth += 1;
                    }
                },
                Event::End(_) => {
                    depth -= 1;
                    if depth == 1 {
                        selected = false;
                    }
                },
                Event::CData(_) if selected => return Err(complex()),
                Event::Eof => break,
                _ => {},
            }
        }
        if owner
            .attributes
            .iter()
            .filter(|(key, _)| key.as_ref() == b"id")
            .count()
            != 1
            || owner
                .attributes
                .iter()
                .filter(|(key, _)| key.as_ref() == b"type")
                .count()
                > 1
        {
            return Err(complex());
        }
        let mut runs = Vec::new();
        for p in tree.children(note) {
            if !tree.elements[p].is(b"p") {
                return Err(complex());
            }
            for at in tree.children(p) {
                match tree.elements[at].local.as_ref() {
                    b"pPr" | b"proofErr" | b"bookmarkStart" | b"bookmarkEnd"
                    | b"commentRangeStart" | b"commentRangeEnd" => continue,
                    b"r" => {},
                    _ => return Err(complex()),
                }
                let mut marker = false;
                let mut content = false;
                for child in tree.children(at) {
                    match tree.elements[child].local.as_ref() {
                        b"rPr" => {},
                        b"t" | b"br" | b"tab" | b"cr" => content = true,
                        b"commentReference" => marker = true,
                        local if local == kind.mark().as_bytes() => marker = true,
                        _ => return Err(complex()),
                    }
                }
                if marker && content {
                    return Err(complex());
                }
                if !marker {
                    runs.push(at);
                }
            }
        }
        Ok(Self { tree, note, runs })
    }
}
