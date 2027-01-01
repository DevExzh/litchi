//! Reserve identifiers once for an uninterrupted sequence of copies. A
//! failed command drops its private cursor along with the unpublished edit.
use super::super::transfer;
use super::{Docx, Ids, Kind, Owner, Result, refusal};
use crate::format::docx::marks::source_or;
use litchi_docx::paragraph::extensions::WORD_2010_NAMESPACE;
use litchi_ooxml_common::{mce::InScopeNamespaces, xml::attributes::BytesStartExt as _};
use quick_xml::{
    events::Event,
    name::{Namespace, PrefixDeclaration, ResolveResult},
    reader::NsReader,
};
use std::{
    collections::{HashMap, HashSet},
    sync::Arc,
};

const WPS: &[u8] = b"http://schemas.microsoft.com/office/word/2010/wordprocessingShape";

#[cold]
fn incomplete() -> crate::Error {
    refusal("copy the entire linked text box chain together or unlink the boxes in Word")
}

fn next_box(style: &str) -> Option<&str> {
    for part in style.split(';') {
        if let Some((key, value)) = part.split_once(':')
            && key.trim().eq_ignore_ascii_case("mso-next-textbox")
            && let Some(id) = value.trim().trim_matches(['\'', '"']).strip_prefix('#')
        {
            return Some(id);
        }
    }
    None
}

fn chain_id(id: &str) -> Result<String> {
    let n = id.trim().parse::<u16>().map_err(|_| incomplete())?;
    Ok(format!("\0wps:{n}"))
}

const DRAWING: &[u8] = b"http://schemas.microsoft.com/office/word/2010/wordprocessingDrawing";
const VML: &[u8] = b"urn:schemas-microsoft-com:vml";
const OFFICE: &[u8] = b"urn:schemas-microsoft-com:office:office";
const REL: &[u8] = b"http://schemas.openxmlformats.org/officeDocument/2006/relationships";
const STRICT_REL: &[u8] = b"http://purl.oclc.org/ooxml/officeDocument/relationships";

#[derive(Clone, Default)]
pub(in crate::format::docx) struct Reserved {
    used: Arc<HashSet<u32>>,
    next: u32,
    // The expected number of members of a chain includes its first box.
    chains: Arc<HashMap<String, usize>>,
    box_id: u16,
}

impl Reserved {
    #[inline(never)]
    fn read(&mut self, xml: &[u8], main: bool) -> Result<()> {
        // The inventory is built before the first successor shares it.
        let used = Arc::get_mut(&mut self.used).expect("unpublished identifier inventory");
        let chains = Arc::get_mut(&mut self.chains).expect("unpublished text box inventory");
        let mut reader = NsReader::from_reader(xml);
        loop {
            let tag = match transfer::event(&mut reader)? {
                Event::Start(tag) | Event::Empty(tag) => tag,
                Event::Eof => return Ok(()),
                _ => continue,
            };
            let (ns, local) = reader.resolver().resolve_element(tag.name());
            let linked = main
                && local.as_ref() == b"linkedTxbx"
                && matches!(&ns, ResolveResult::Bound(n) if n.as_ref() == WPS);
            let vml = main && matches!(ns, ResolveResult::Bound(n) if n.as_ref() == VML);
            let mut attrs = tag.checked_attributes();
            while let Some(a) = transfer::attribute(&mut attrs)? {
                let key = a.key.local_name();
                let hex = match key.as_ref() {
                    b"paraId" | b"textId" | b"anchorId" | b"editId" | b"durableId" => true,
                    b"id" | b"ObjectID" | b"spid" | b"ShapeID" => false,
                    b"style" if vml => false,
                    _ => continue,
                };
                let value = transfer::value(&a, &reader)?;
                if key.as_ref() == b"style" {
                    if let Some(id) = next_box(&value) {
                        *chains.entry(id.to_owned()).or_insert(1) += 1;
                    }
                    continue;
                }
                if linked
                    && a.key.as_ref() == b"id"
                    && let Ok(id) = chain_id(&value)
                {
                    *chains.entry(id).or_insert(1) += 1;
                }
                let value = value
                    .trim()
                    .trim_start_matches("_x0000_i")
                    .trim_start_matches("_x0000_s")
                    .trim_start_matches('_');
                if let Ok(n) = u32::from_str_radix(value, if hex { 16 } else { 10 }) {
                    used.insert(n);
                }
            }
        }
    }

    pub(super) fn take(&mut self) -> Result<u32> {
        while self.next < i32::MAX as u32 {
            self.next += 1;
            if !self.used.contains(&self.next) {
                return Ok(self.next);
            }
        }
        Err(refusal("no available Word identifier"))
    }
}

/// What an attribute of the copied markup identifies.
#[derive(Clone, Copy)]
enum Role {
    Note,
    Shape,
    Chain,
    Style,
    Control,
    Paragraph,
    Text,
    Anchor,
    Edit,
    Drawing,
    Relationship,
}

pub(super) enum Action<'a> {
    Copy,
    Move,
    Tracked,
    NoteText,
    // Word can give a hyperlink two local IDs in the two box renderings.
    Compare(&'a litchi_opc::Relationships, HashMap<String, String>),
}

pub(super) struct Copy<'a> {
    donor: &'a Owner,
    receiver: &'a Owner,
    pub(super) action: Action<'a>,
    pub(super) ids: Option<Reserved>,
    pub(super) control: Option<i32>,
    pub(super) graph: Option<litchi_docx::opc::Edit>,
    pub(super) bytes: usize,
}

impl<'a> Copy<'a> {
    pub(super) fn new(donor: &'a Owner, receiver: &'a Owner) -> Self {
        Self {
            donor,
            receiver,
            action: Action::Copy,
            ids: None,
            control: None,
            graph: None,
            bytes: 0,
        }
    }
    #[inline(never)]
    pub(super) fn reserve(&mut self, doc: &Docx, xml: &[u8]) -> Result<&mut Reserved> {
        if self.ids.is_none() {
            let mut ids = Reserved::default();
            if let Some(known) = doc.parts().copy_ids.get() {
                ids = known.clone();
            } else {
                ids.read(xml, true)?;
                for part in source_or(doc, |p| p.story_parts(), |p| p.story_parts())? {
                    if let Some(bytes) = source_or(
                        doc,
                        |p| p.part_xml(part.name()),
                        |p| p.part_xml(part.name()),
                    )? {
                        ids.read(&bytes, false)?;
                    }
                }
            }
            self.ids = Some(ids);
        }
        self.ids
            .as_mut()
            .ok_or_else(|| refusal("missing identifier inventory"))
    }

    /// Read the exact block once with the bindings at its original position.
    /// Copies within the main story check those bindings at the paste slot.
    #[inline(never)]
    pub(super) fn fragment(
        &mut self,
        doc: &Docx,
        main: &[u8],
        source: &litchi_docx::document::Snapshot,
        path: &super::ElementPath,
        kind: Kind,
    ) -> Result<(Vec<u8>, Option<InScopeNamespaces>)> {
        let span = source.copy_range(path)?;
        let scope = super::scope_at(source, span.start)?;
        let mut selected = std::borrow::Cow::Borrowed(&source.xml_bytes()[span]);
        if matches!(self.action, Action::Move | Action::Tracked)
            && let Some(mark) = self.donor.note_label(source, path)?
        {
            selected.to_mut().drain(mark);
            if !matches!(self.action, Action::Tracked) {
                self.action = Action::NoteText;
            }
        }
        let raw = self.duplicate(doc, main, &selected, &scope, source.word_namespace(), kind)?;
        if matches!((self.donor, self.receiver), (Owner::Main, Owner::Main))
            || matches!(self.action, Action::Compare(..))
        {
            return Ok((raw, Some(scope)));
        }
        let fragment = match scope
            .make_self_contained(&raw, &Default::default())
            .map_err(litchi_docx::Error::from)?
        {
            std::borrow::Cow::Borrowed(_) => raw,
            std::borrow::Cow::Owned(bytes) => bytes,
        };
        Ok((fragment, None))
    }

    #[inline(never)]
    fn duplicate(
        &mut self,
        doc: &Docx,
        xml: &[u8],
        source: &[u8],
        scope: &InScopeNamespaces,
        word: &str,
        kind: Kind,
    ) -> Result<Vec<u8>> {
        let moving = !matches!(self.action, Action::Copy);
        let mut reader = NsReader::from_reader(source);
        for (prefix, uri) in scope.iter() {
            let p = if prefix.is_empty() {
                PrefixDeclaration::Default
            } else {
                PrefixDeclaration::Named(prefix)
            };
            reader
                .resolver_mut()
                .add(p, Namespace(uri))
                .map_err(|_| refusal("invalid namespace on the selected element"))?;
        }
        let mut copy = Vec::with_capacity(source.len());
        let mut from = 0;
        let mut shapes = HashMap::<String, String>::new();
        let mut members = HashMap::<String, usize>::new();
        // A choice and its fallback are representations of the same object.
        let mut alternate = 0;
        let mut paired = HashMap::<String, String>::new();
        let mut tables = 0;
        let mut notes = super::notes::Notes::default();
        loop {
            let start = reader.buffer_position() as usize;
            let event = transfer::event(&mut reader)?;
            let opening = matches!(event, Event::Start(_));
            let tag = match event {
                Event::Start(t) => {
                    if t.local_name().as_ref() == b"AlternateContent" {
                        alternate += 1;
                    }
                    if t.local_name().as_ref() == b"tbl" {
                        tables += 1;
                    }
                    t
                },
                Event::Empty(t) => t,
                Event::End(e) => {
                    if e.local_name().as_ref() == b"AlternateContent" {
                        alternate -= 1;
                        if alternate == 0 {
                            paired.clear();
                        }
                    }
                    if e.local_name().as_ref() == b"tbl" {
                        tables -= 1;
                    }
                    continue;
                },
                Event::Eof => break,
                _ => continue,
            };
            let (ns, local) = reader.resolver().resolve_element(tag.name());
            let uri = match ns {
                ResolveResult::Bound(n) => n.into_inner(),
                _ => b"",
            };
            let name = local.as_ref();
            let is_word = uri == word.as_bytes();
            if name == b"anchor"
                && uri.ends_with(b"/wordprocessingDrawing")
                && matches!(
                    self.receiver,
                    Owner::Box(_)
                        | Owner::Part(crate::format::docx::element::StoryKey::Note(..), _)
                )
            {
                return Err(refusal(
                    "change the floating drawing to an inline picture before placing it in a text box or note",
                ));
            }
            if is_word {
                match name {
                    b"bookmarkStart" | b"permStart" | b"sdt" | b"drawing" | b"pict" | b"object"
                    | b"txbxContent"
                        if matches!(self.action, Action::Tracked) =>
                    {
                        return Err(refusal(
                            "move the range, control or drawing with Track Changes off to preserve its identity",
                        ));
                    },
                    b"txbxContent" if matches!(self.receiver, Owner::Box(_)) => {
                        return Err(refusal("place the text box outside the other text box"));
                    },
                    b"footnoteReference" | b"endnoteReference"
                        if !matches!(self.receiver, Owner::Main) =>
                    {
                        return Err(refusal(
                            "keep footnote and endnote references in the main document",
                        ));
                    },
                    b"commentReference" | b"commentRangeStart" | b"commentRangeEnd"
                        if !matches!(self.receiver, Owner::Main) =>
                    {
                        return Err(refusal(if moving {
                            "Word drops comments outside the main story. Keep the comment in the body or a body table"
                        } else {
                            "copy the comment into the main document"
                        }));
                    },
                    // Word leaves bookmark names and both ends of every range
                    // on the original, even if the copy includes just one end.
                    b"bookmarkStart" | b"bookmarkEnd" if !moving => {
                        if opening {
                            reader
                                .read_to_end(tag.name())
                                .map_err(litchi_docx::Error::from)?;
                        }
                        copy.extend_from_slice(&source[from..start]);
                        from = reader.buffer_position() as usize;
                        continue;
                    },
                    b"footnoteRef" | b"endnoteRef" if moving => {
                        return Err(refusal(
                            "keep the note number in a separate run at the start of the note",
                        ));
                    },
                    b"moveFrom" | b"moveTo" | b"moveFromRangeStart" | b"moveToRangeStart"
                        if moving =>
                    {
                        return Err(refusal("accept or reject the tracked move in Word first"));
                    },
                    b"sectPr" | b"fldChar" | b"dataBinding" => {
                        return Err(refusal(
                            "choose content without section breaks, complex fields or data bindings",
                        ));
                    },
                    b"vMerge" if kind == Kind::Row && tables == 0 => {
                        return Err(refusal(
                            "copy the entire table to keep vertically merged rows together",
                        ));
                    },
                    _ => {},
                }
            }
            let mut attrs = tag.checked_attributes();
            while let Some(attr) = transfer::attribute(&mut attrs)? {
                let (ns, key) = reader.resolver().resolve_attribute(attr.key);
                let attr_uri = match ns {
                    ResolveResult::Bound(n) => n.into_inner(),
                    _ => b"",
                };
                let key = key.as_ref();
                let role = match (attr_uri, key) {
                    (REL | STRICT_REL, b"embed" | b"link") | (OFFICE, b"relid") => {
                        if self.donor.part() == self.receiver.part() {
                            continue;
                        }
                        Role::Relationship
                    },
                    (REL | STRICT_REL, b"id")
                        if name == b"imagedata" && self.donor.part() == self.receiver.part() =>
                    {
                        continue;
                    },
                    (REL | STRICT_REL, b"id") => Role::Relationship,
                    (REL | STRICT_REL, _) => {
                        return Err(refusal(
                            "transfer this content in Word to preserve its related parts",
                        ));
                    },
                    (b"", b"id") if uri == WPS && matches!(name, b"txbx" | b"linkedTxbx") => {
                        Role::Chain
                    },
                    (b"", b"style") if uri == VML => Role::Style,
                    (b"", b"id")
                        if name == b"docPr" && uri.ends_with(b"/wordprocessingDrawing") =>
                    {
                        Role::Drawing
                    },
                    (b"", b"id" | b"ShapeID" | b"ObjectID") | (OFFICE, b"spid")
                        if (uri == VML && name != b"shapetype")
                            || (uri == OFFICE && name == b"OLEObject") =>
                    {
                        Role::Shape
                    },
                    (ns, b"id") if is_word && ns == word.as_bytes() => Role::Note,
                    (ns, b"val") if is_word && name == b"id" && ns == word.as_bytes() => {
                        Role::Control
                    },
                    (ns, b"paraId" | b"textId")
                        if is_word
                            && matches!(name, b"p" | b"tr")
                            && ns == WORD_2010_NAMESPACE.as_bytes() =>
                    {
                        if key == b"textId" {
                            Role::Text
                        } else {
                            Role::Paragraph
                        }
                    },
                    (ns, b"anchorId" | b"editId")
                        if ns == DRAWING || ns == WORD_2010_NAMESPACE.as_bytes() =>
                    {
                        if key == b"editId" {
                            Role::Edit
                        } else {
                            Role::Anchor
                        }
                    },
                    _ => continue,
                };
                // A cut keeps every identity. Only a relationship leaving
                // its owning part needs a new local identifier.
                if moving {
                    match role {
                        Role::Relationship
                            if self.donor.part() != self.receiver.part()
                                || is_word
                                    && name == b"hyperlink"
                                    && matches!(self.action, Action::Compare(..)) => {},
                        // A numbered paragraph remains in the note.
                        Role::Paragraph | Role::Text
                            if matches!(self.action, Action::NoteText | Action::Tracked) => {},
                        _ => continue,
                    }
                }
                let value = transfer::value(&attr, &reader)?;
                let pair = (alternate != 0
                    && !matches!(role, Role::Note | Role::Shape | Role::Chain | Role::Style))
                .then(|| format!("{} {value}", role as u8));
                let text = if let Action::Compare(rels, names) = &mut self.action {
                    let rel = rels
                        .get(&value)
                        .filter(|rel| rel.is_external() && rel.reltype().ends_with("/hyperlink"))
                        .ok_or_else(|| refusal("repair the text box hyperlink in Word first"))?;
                    // XML values cannot contain a nul separator.
                    let key = format!("{}\0{}", rel.reltype(), rel.target_ref());
                    names
                        .entry(key)
                        .or_insert_with(|| rel.r_id().to_owned())
                        .clone()
                } else if let Some(previous) = pair.as_ref().and_then(|p| recalled(&paired, p)) {
                    previous
                } else {
                    let text = match role {
                        Role::Note => notes.reference(name, &value, self.reserve(doc, xml)?)?,
                        Role::Control => {
                            let id = Ids::after(doc, xml, self.control.unwrap_or_default())?;
                            self.control = Some(id);
                            id.to_string()
                        },
                        Role::Paragraph | Role::Text => {
                            format!("{:08x}", self.reserve(doc, xml)?.take()?)
                        },
                        Role::Anchor | Role::Edit => {
                            format!("{:08X}", self.reserve(doc, xml)?.take()?)
                        },
                        Role::Drawing => self.reserve(doc, xml)?.take()?.to_string(),
                        Role::Chain | Role::Shape | Role::Style => {
                            let target = if matches!(role, Role::Style) {
                                let Some(id) = next_box(&value) else {
                                    continue;
                                };
                                Some(id)
                            } else {
                                None
                            };
                            shape_id(
                                self.reserve(doc, xml)?,
                                &mut shapes,
                                &mut members,
                                role,
                                key,
                                &value,
                                target,
                            )?
                        },
                        Role::Relationship => {
                            let owner = doc.property_package()?;
                            let edit = self.graph.get_or_insert_with(|| owner.edit_opc());
                            owner.copy_relationship(
                                edit.package_mut(),
                                self.donor.part(),
                                self.receiver.part(),
                                &value,
                            )?
                        },
                    };
                    if let Some(pair) = pair {
                        paired.insert(pair, text.clone());
                    }
                    text
                };
                let start = (attr.value.as_ptr() as usize)
                    .checked_sub(source.as_ptr() as usize)
                    .filter(|p| (from..source.len()).contains(p))
                    .ok_or_else(|| refusal("cannot locate the selected identifier"))?;
                copy.extend_from_slice(&source[from..start]);
                copy.extend_from_slice(text.as_bytes());
                from = start + attr.value.len();
            }
        }
        copy.extend_from_slice(&source[from..]);
        if let Some(ids) = self.ids.as_mut() {
            for (id, count) in members {
                if count != ids.chains.get(&id).copied().unwrap_or(1) {
                    return Err(incomplete());
                }
                if count > 1 {
                    let new = recalled(&shapes, &id).ok_or_else(incomplete)?;
                    let key = if id.starts_with("\0wps:") {
                        chain_id(&new)?
                    } else {
                        new
                    };
                    Arc::make_mut(&mut ids.chains).insert(key, count);
                }
            }
        }
        notes.apply(doc, self)?;
        Ok(copy)
    }
}

#[inline(never)]
fn recalled(ids: &HashMap<String, String>, key: &str) -> Option<String> {
    ids.get(key).cloned()
}

// Shape IDs can appear first in a reference, before their declaration.
// WordprocessingShape and VML share the allocation pass across group members.
#[inline(never)]
fn shape_id(
    ids: &mut Reserved,
    shapes: &mut HashMap<String, String>,
    members: &mut HashMap<String, usize>,
    role: Role,
    key: &[u8],
    value: &str,
    target: Option<&str>,
) -> Result<String> {
    let chain = matches!(role, Role::Chain);
    let id = if chain {
        chain_id(value)?
    } else {
        target.unwrap_or(value).to_owned()
    };

    if chain || target.is_some() || (matches!(key, b"id" | b"spid") && ids.chains.contains_key(&id))
    {
        *members.entry(id.clone()).or_default() += 1;
    }
    let mapped = if let Some(v) = recalled(shapes, &id) {
        v
    } else {
        let fresh = if chain {
            loop {
                ids.box_id = ids.box_id.checked_add(1).ok_or_else(incomplete)?;
                if !ids.used.contains(&u32::from(ids.box_id)) {
                    break ids.box_id.to_string();
                }
            }
        } else {
            let prefix = if key == b"ObjectID" {
                "_"
            } else if id.starts_with("_x0000_s") {
                "_x0000_s"
            } else {
                "_x0000_i"
            };
            ids.next = ids.next.max(1024);
            format!("{prefix}{}", ids.take()?)
        };
        shapes.insert(id, fresh.clone());
        fresh
    };
    Ok(if let Some(target) = target {
        let at = target.as_ptr() as usize - value.as_ptr() as usize;
        let mut style = value.to_string();
        style.replace_range(at..at + target.len(), &mapped);
        litchi_core::xml::escape_xml(&style)
    } else {
        mapped
    })
}
