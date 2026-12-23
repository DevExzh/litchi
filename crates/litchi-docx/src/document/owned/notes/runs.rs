//! Admission of a note for direct formatting. Only a note of plain direct
//! runs, owned by the main document alone and identified without doubt, is
//! admitted; any other structure is refused rather than handled.

use super::{Edit, Error, NoteKind, Package, Refusal, Result, not_found};
use crate::namespace::{NamespaceBindings, NamespaceCapture, is_wordprocessing_namespace};
use litchi_core::xml::ReaderOrigin;
use litchi_ooxml_common::xml::attributes::BytesStartExt as _;
use litchi_opc::PackURI;
use quick_xml::events::{BytesStart, Event};
use quick_xml::name::{NamespaceResolver, ResolveResult};
use quick_xml::reader::NsReader;
use std::ops::Range;
use std::sync::Arc;

const fn refused(reason: Refusal) -> Error {
    Error::Refused {
        position: 0,
        reason,
    }
}

/// The note holds structure note formatting does not admit.
pub(super) const fn complex() -> Error {
    refused(Refusal::ComplexContent)
}

/// The note's identity is not unique or does not match the note catalog.
const fn ambiguous() -> Error {
    refused(Refusal::AmbiguousCompositeSelector)
}

const MARKUP_COMPATIBILITY: &[u8] = b"http://schemas.openxmlformats.org/markup-compatibility/2006";

/// The Word 2010 namespace, whose text fill and outline paint glyphs over
/// `w:color`.
pub(super) const WORD_2010: &[u8] = b"http://schemas.microsoft.com/office/word/2010/wordml";

/// The run properties a formatting change writes, counted per run so that a
/// repeated element can be refused.
pub(super) const PROPERTIES: [&[u8]; 9] = [
    b"b", b"bCs", b"i", b"iCs", b"sz", b"szCs", b"color", b"u", b"rFonts",
];

/// Markers that may stand between paragraphs or runs without content.
const INERT: [&[u8]; 7] = [
    b"bookmarkStart",
    b"bookmarkEnd",
    b"proofErr",
    b"permStart",
    b"permEnd",
    b"commentRangeStart",
    b"commentRangeEnd",
];

/// Run content that carries no formatting of its own.
const PLAIN: [&[u8]; 6] = [
    b"tab",
    b"br",
    b"cr",
    b"noBreakHyphen",
    b"softHyphen",
    b"lastRenderedPageBreak",
];

/// The children of run properties, including those of a paragraph mark.
const RUN_PROPERTIES: [&[u8]; 44] = [
    b"rStyle",
    b"rFonts",
    b"b",
    b"bCs",
    b"i",
    b"iCs",
    b"caps",
    b"smallCaps",
    b"strike",
    b"dstrike",
    b"outline",
    b"shadow",
    b"emboss",
    b"imprint",
    b"noProof",
    b"snapToGrid",
    b"vanish",
    b"webHidden",
    b"color",
    b"spacing",
    b"w",
    b"kern",
    b"position",
    b"sz",
    b"szCs",
    b"highlight",
    b"u",
    b"effect",
    b"bdr",
    b"shd",
    b"fitText",
    b"vertAlign",
    b"rtl",
    b"cs",
    b"em",
    b"lang",
    b"eastAsianLayout",
    b"specVanish",
    b"oMath",
    b"ins",
    b"del",
    b"moveFrom",
    b"moveTo",
    b"rPrChange",
];

/// The children of paragraph properties a note paragraph may carry.
const PARAGRAPH_PROPERTIES: [&[u8]; 35] = [
    b"pStyle",
    b"keepNext",
    b"keepLines",
    b"pageBreakBefore",
    b"framePr",
    b"widowControl",
    b"numPr",
    b"suppressLineNumbers",
    b"pBdr",
    b"shd",
    b"tabs",
    b"suppressAutoHyphens",
    b"kinsoku",
    b"wordWrap",
    b"overflowPunct",
    b"topLinePunct",
    b"autoSpaceDE",
    b"autoSpaceDN",
    b"bidi",
    b"adjustRightInd",
    b"snapToGrid",
    b"spacing",
    b"ind",
    b"contextualSpacing",
    b"mirrorIndents",
    b"suppressOverlap",
    b"jc",
    b"textDirection",
    b"textAlignment",
    b"textboxTightWrap",
    b"outlineLvl",
    b"divId",
    b"cnfStyle",
    b"rPr",
    b"pPrChange",
];

/// The property elements that hold further property elements, and the
/// children each admits.
fn nested(local: &[u8]) -> Option<&'static [&'static [u8]]> {
    Some(match local {
        b"numPr" => &[b"ilvl", b"numId", b"numberingChange", b"ins"],
        b"pBdr" => &[b"top", b"left", b"bottom", b"right", b"between", b"bar"],
        b"tabs" => &[b"tab"],
        _ => return None,
    })
}

/// A direct run of the note.
pub(super) struct Run {
    pub range: Range<usize>,
    pub bindings: NamespaceBindings,
    /// The run holding the reference mark.
    pub mark: bool,
    /// The run holds text, a tab or a break.
    content: bool,
    properties: bool,
    /// The run's properties paint its glyphs with a Word 2010 text fill or
    /// outline, which a reader shows in place of `w:color`.
    pub paint: bool,
    /// Occurrences of each of [`PROPERTIES`] in the run's `w:rPr`.
    pub counts: [u8; 9],
    /// The run's first `w:rStyle`, which the run property reader reads,
    /// and the style it names, if any.
    pub style: Option<Option<String>>,
    /// The index of the run's paragraph in [`Note::paragraphs`].
    pub paragraph: usize,
}

#[derive(Clone, Copy)]
enum Frame {
    Root,
    Other,
    Note,
    Paragraph,
    /// A paragraph's `w:pPr`, or one inside a property change.
    ParagraphProperties,
    Run(usize),
    /// A run's own `w:rPr`, whose properties are counted.
    RunProperties(usize),
    /// Run properties elsewhere: a paragraph mark's or a change snapshot's.
    OtherRunProperties,
    /// A property element holding the listed children.
    Group(&'static [&'static [u8]]),
    /// `w:rPrChange`, holding a snapshot `w:rPr`.
    RunChange,
    /// `w:pPrChange`, holding a snapshot `w:pPr`.
    ParagraphChange,
    /// A property extension in another namespace, holding only such
    /// elements.
    Extension,
    /// A property extension inside a run's own `w:rPr`.
    RunExtension(usize),
    /// A run's `w:t`, holding only text.
    Text,
    /// An element that holds no elements and no text.
    Leaf,
}

pub(super) struct Paragraph {
    pub range: Range<usize>,
    pub bindings: NamespaceBindings,
    pub style: Option<Option<String>>,
}

/// The admitted note: its direct runs.
pub(super) struct Note {
    pub runs: Vec<Run>,
    /// Each paragraph's first own `w:pStyle`, which the paragraph property
    /// reader reads, and the style it names, if any.
    pub paragraphs: Vec<Paragraph>,
}

struct Scan {
    kind: NoteKind,
    target: u32,
    frames: Vec<Frame>,
    scopes: NamespaceCapture,
    /// Decoded identifiers of every note element of the kind.
    ids: Vec<i64>,
    /// Decoded identifiers of the normal notes, in part order.
    normal: Vec<u32>,
    /// Start offsets of the normal note elements carrying the target
    /// identifier.
    found: Vec<usize>,
    runs: Vec<Run>,
    paragraphs: Vec<Paragraph>,
}

/// Whether a raw attribute value holds a character or entity reference.
fn escaped(value: &[u8]) -> bool {
    value.contains(&b'&')
}

impl Scan {
    /// The decoded Word `id` and `type` of a note start tag, read as the
    /// Word readers read attributes.
    fn identity(
        tag: &BytesStart<'_>,
        resolver: &NamespaceResolver,
    ) -> Result<(Option<i64>, Option<String>)> {
        let value = |name: &[u8]| {
            crate::namespace::word_attribute_value(tag, name, tag.decoder(), resolver)
                .map_err(|_| ambiguous())
        };
        let id = value(b"id")?
            .map(|value| value.parse::<i64>().map_err(|_| ambiguous()))
            .transpose()?;
        Ok((id, value(b"type")?))
    }

    /// Refuse namespace declarations written with references, whose decoded
    /// names other readers may resolve differently, and declarations on note
    /// elements, which readers matching attributes by local name mistake for
    /// the note's identity.
    fn declarations(&self, tag: &BytesStart<'_>) -> Result<()> {
        let note = tag.local_name().as_ref() == self.kind.local_name().as_bytes();
        for attribute in tag.checked_attributes() {
            let attribute = attribute.map_err(|_| complex())?;
            let key = attribute.key.as_ref();
            if key == b"xmlns" || key.starts_with(b"xmlns:") {
                if escaped(&attribute.value) {
                    return Err(complex());
                }
                if note && key != b"xmlns" {
                    return Err(ambiguous());
                }
            }
        }
        Ok(())
    }

    fn open(
        &mut self,
        tag: &BytesStart<'_>,
        resolver: &NamespaceResolver,
        range: Range<usize>,
    ) -> Result<Frame> {
        self.declarations(tag)?;
        let local = tag.local_name();
        let local = local.as_ref();
        let resolved = resolver.resolve_element(tag.name()).0;
        let is_word = is_wordprocessing_namespace(&resolved);
        // Compatibility markup anywhere in the part lets readers disagree on
        // which element is which note.
        if matches!(
            resolved,
            ResolveResult::Bound(namespace) if namespace.as_ref() == MARKUP_COMPATIBILITY
        ) {
            return Err(complex());
        }
        let foreign = matches!(resolved, ResolveResult::Bound(_)) && !is_word;
        // The note catalog finds notes by name at any depth and reads their
        // attributes by local name; only notes both readers see alike, as
        // Word children of the root with Word identity attributes, keep the
        // two in step.
        if local == self.kind.local_name().as_bytes() {
            if !(is_word && matches!(self.frames.last(), Some(Frame::Root))) {
                return Err(ambiguous());
            }
            for attribute in tag.checked_attributes() {
                let attribute = attribute.map_err(|_| complex())?;
                if matches!(attribute.key.local_name().as_ref(), b"id" | b"type") {
                    match resolver.resolve_attribute(attribute.key).0 {
                        ResolveResult::Unbound => {},
                        namespace if is_wordprocessing_namespace(&namespace) => {},
                        _ => return Err(ambiguous()),
                    }
                }
            }
        }
        Ok(match self.frames.last().copied() {
            None => {
                if !(is_word && local == self.kind.part_root().as_bytes()) {
                    return Err(complex());
                }
                Frame::Root
            },
            Some(Frame::Root) if is_word && local == self.kind.local_name().as_bytes() => {
                let (id, kind) = Self::identity(tag, resolver)?;
                if let Some(id) = id {
                    self.ids.push(id);
                }
                let normal = kind.as_deref().is_none_or(|kind| kind == "normal");
                if let Some(id) = id.and_then(|id| u32::try_from(id).ok())
                    && id > 0
                    && normal
                {
                    self.normal.push(id);
                    if id == self.target {
                        self.found.push(range.start);
                        return Ok(Frame::Note);
                    }
                }
                Frame::Other
            },
            Some(Frame::Root | Frame::Other) => Frame::Other,
            Some(Frame::Note) if is_word && local == b"p" => {
                self.paragraphs.push(Paragraph {
                    range,
                    bindings: self.scopes.capture(resolver)?,
                    style: None,
                });
                Frame::Paragraph
            },
            Some(Frame::Note | Frame::Paragraph) if is_word && INERT.contains(&local) => {
                Frame::Leaf
            },
            Some(Frame::Paragraph) if is_word && local == b"pPr" => Frame::ParagraphProperties,
            Some(Frame::Paragraph) if is_word && local == b"r" => {
                self.runs.push(Run {
                    range,
                    bindings: self.scopes.capture(resolver)?,
                    mark: false,
                    content: false,
                    properties: false,
                    paint: false,
                    counts: [0; 9],
                    style: None,
                    paragraph: self.paragraphs.len().saturating_sub(1),
                });
                Frame::Run(self.runs.len() - 1)
            },
            Some(Frame::Run(at)) if is_word => {
                let run = &mut self.runs[at];
                let frame = if local == b"rPr" && !run.properties {
                    run.properties = true;
                    Frame::RunProperties(at)
                } else if local == b"t" {
                    run.content = true;
                    Frame::Text
                } else if PLAIN.contains(&local) {
                    run.content = true;
                    Frame::Leaf
                } else if local == self.kind.mark().as_bytes() && !run.mark {
                    run.mark = true;
                    Frame::Leaf
                } else {
                    return Err(complex());
                };
                // The reference mark's run holds nothing but the mark.
                if run.mark && run.content {
                    return Err(complex());
                }
                frame
            },
            Some(Frame::RunProperties(at) | Frame::RunExtension(at)) if foreign => {
                if matches!(
                    resolved,
                    ResolveResult::Bound(namespace) if namespace.as_ref() == WORD_2010
                ) && matches!(local, b"textFill" | b"textOutline")
                {
                    self.runs[at].paint = true;
                }
                Frame::RunExtension(at)
            },
            Some(Frame::OtherRunProperties) if foreign => Frame::Extension,
            Some(Frame::RunProperties(at)) if is_word && RUN_PROPERTIES.contains(&local) => {
                if let Some(slot) = PROPERTIES.iter().position(|name| *name == local) {
                    let count = &mut self.runs[at].counts[slot];
                    *count = count.saturating_add(1);
                }
                if local == b"rStyle" && self.runs[at].style.is_none() {
                    self.runs[at].style = Some(Self::style(tag, resolver)?);
                }
                Self::property(local)
            },
            Some(Frame::OtherRunProperties) if is_word && RUN_PROPERTIES.contains(&local) => {
                Self::property(local)
            },
            Some(Frame::ParagraphProperties) if foreign => Frame::Extension,
            Some(Frame::ParagraphProperties)
                if is_word && PARAGRAPH_PROPERTIES.contains(&local) =>
            {
                // Only the paragraph's own properties name its style; a
                // change snapshot's do not.
                if local == b"pStyle"
                    && matches!(self.frames.iter().rev().nth(1), Some(Frame::Paragraph))
                    && let Some(p) = self.paragraphs.last_mut()
                    && p.style.is_none()
                {
                    p.style = Some(Self::style(tag, resolver)?);
                }
                match local {
                    b"rPr" => Frame::OtherRunProperties,
                    b"pPrChange" => Frame::ParagraphChange,
                    _ => nested(local).map_or(Frame::Leaf, Frame::Group),
                }
            },
            Some(Frame::Group(children)) if is_word && children.contains(&local) => Frame::Leaf,
            Some(Frame::RunChange) if is_word && local == b"rPr" => Frame::OtherRunProperties,
            Some(Frame::ParagraphChange) if is_word && local == b"pPr" => {
                Frame::ParagraphProperties
            },
            Some(Frame::Extension) if foreign => Frame::Extension,
            Some(_) => return Err(complex()),
        })
    }

    /// The style a `w:rStyle` or `w:pStyle` names, read as the Word readers
    /// read attributes.
    fn style(tag: &BytesStart<'_>, resolver: &NamespaceResolver) -> Result<Option<String>> {
        crate::namespace::word_attribute_value(tag, b"val", tag.decoder(), resolver)
            .map_err(|_| complex())
    }

    /// The frame of a run property element.
    fn property(local: &[u8]) -> Frame {
        if local == b"rPrChange" {
            Frame::RunChange
        } else {
            Frame::Leaf
        }
    }

    /// Text is admitted only inside `w:t`; elsewhere in the note only
    /// whitespace between elements is.
    fn text(&self, event: &Event<'_>) -> Result<()> {
        match self.frames.last() {
            None | Some(Frame::Root | Frame::Other | Frame::Text) => Ok(()),
            Some(_) => match event {
                Event::Text(text) if text.iter().all(u8::is_ascii_whitespace) => Ok(()),
                _ => Err(complex()),
            },
        }
    }
}

impl Note {
    /// Admit note `id` of the notes part `xml`, returning its direct runs.
    /// The note catalog must list the note, the scanned note element must be
    /// the very element the catalog selected, its decoded identifier must be
    /// unique in the part, and the part's normal notes must be the ones the
    /// catalog lists.
    pub(super) fn admit(xml: &Arc<Vec<u8>>, kind: NoteKind, id: u32) -> Result<Self> {
        let catalog = match kind {
            NoteKind::Footnote => crate::footnote::Note::footnotes_from_xml(Arc::clone(xml)),
            NoteKind::Endnote => crate::footnote::Note::endnotes_from_xml(Arc::clone(xml)),
        }
        .map_err(|_| ambiguous())?;
        let mut selected = catalog.iter().filter(|note| note.id() == id);
        let Some(selected) = selected.next() else {
            return Err(not_found());
        };
        let origin = ReaderOrigin::of(xml);
        let offset = |position| origin.offset(position).ok_or_else(complex);
        let mut reader = NsReader::from_reader(xml.as_slice());
        let mut scan = Scan {
            kind,
            target: id,
            frames: Vec::new(),
            scopes: NamespaceCapture::default(),
            ids: Vec::new(),
            normal: Vec::new(),
            found: Vec::new(),
            runs: Vec::new(),
            paragraphs: Vec::new(),
        };
        loop {
            let begin = offset(reader.buffer_position())?;
            let event = reader.read_event().map_err(|_| complex())?;
            let end = offset(reader.buffer_position())?;
            match &event {
                Event::Start(tag) | Event::Empty(tag) => {
                    if scan.frames.len() >= 256 {
                        return Err(complex());
                    }
                    let frame = scan.open(tag, reader.resolver(), begin..end)?;
                    if matches!(event, Event::Start(_)) {
                        scan.frames.push(frame);
                    }
                },
                Event::End(_) => match scan.frames.pop() {
                    Some(Frame::Run(at)) => scan.runs[at].range.end = end,
                    Some(Frame::Paragraph) => {
                        scan.paragraphs.last_mut().ok_or_else(complex)?.range.end = end
                    },
                    _ => {},
                },
                Event::Text(_) | Event::CData(_) | Event::GeneralRef(_) => scan.text(&event)?,
                Event::DocType(_) => return Err(complex()),
                Event::Eof => break,
                _ => {},
            }
        }
        let mut ids = scan.ids.clone();
        ids.sort_unstable();
        if ids.windows(2).any(|pair| pair[0] == pair[1]) {
            return Err(ambiguous());
        }
        // The catalog read in place gives the selected element's offset;
        // a catalog read from a copy rewritten by markup compatibility
        // processing is matched by occurrence, which the checks above make
        // the same element.
        let physical = selected.offset_in(xml).map(|start| start as usize);
        if scan.found.len() != 1
            || physical.is_some_and(|start| Some(start) != scan.found.first().copied())
            || !catalog
                .iter()
                .map(crate::footnote::Note::id)
                .eq(scan.normal.iter().copied())
        {
            return Err(ambiguous());
        }
        Ok(Self {
            runs: scan.runs,
            paragraphs: scan.paragraphs,
        })
    }
}

impl Edit<Package> {
    /// The notes part of `kind` and its payload, when the main document is
    /// its only owner. Relationships of every part, of the package and those
    /// staged by this edit count, with their targets resolved.
    pub(super) fn note_target(&self, kind: NoteKind) -> Result<(String, Arc<Vec<u8>>)> {
        let strict = self.is_strict()?;
        let (name, _) = self
            .related_part(kind.relationship(strict))?
            .ok_or_else(not_found)?;
        let xml = self.part_payload(&name)?.ok_or_else(not_found)?;
        let shared = || refused(Refusal::StoryReference);
        let package = self.package.opc_package();
        let main = package
            .main_document_part()
            .map_err(crate::Error::from)?
            .partname()
            .as_str()
            .to_owned();
        let mut incoming = 0usize;
        let mut count = |target: &str| {
            if target.eq_ignore_ascii_case(&name) {
                incoming += 1;
            }
        };
        let mut existing = |rels: &litchi_opc::Relationships| -> Result<()> {
            for rel in rels.iter().filter(|rel| !rel.is_external()) {
                match rel.target_partname() {
                    Ok(target) => count(target.as_str()),
                    // An unresolvable target could still alias the part.
                    Err(_) => return Err(shared()),
                }
            }
            Ok(())
        };
        existing(package.rels())?;
        for part in package.iter_parts() {
            existing(part.rels())?;
        }
        self.inner_ref(|edit| {
            let mut staged = |owner: &str, rel: &crate::document::TransferRelationship| {
                if !rel.external {
                    match PackURI::new(owner.to_owned())
                        .ok()
                        .and_then(|uri| PackURI::from_rel_ref(uri.base_uri(), &rel.target).ok())
                    {
                        Some(target) => count(target.as_str()),
                        None => count(&name),
                    }
                }
            };
            for (change, forward) in edit.staged_graph_changes() {
                if forward {
                    for rel in change.relationships.iter() {
                        staged(&main, rel);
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
        // The main document's own relationship is the one reference allowed.
        if incoming != 1 {
            return Err(shared());
        }
        Ok((name, xml))
    }
}
