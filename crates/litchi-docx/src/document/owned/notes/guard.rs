//! Resolve a note for mutation in the original notes part and describe its
//! runs: which a text replacement rewrites, removes or leaves in place, the
//! text they show and the direct properties that decide their visibility.

use super::{Edit, Error, NoteKind, Package, Refusal, Result, not_found, part_scan};
use crate::namespace::{NamespaceBindings, NamespaceCapture, is_wordprocessing_namespace};
use litchi_core::xml::ReaderOrigin;
use litchi_ooxml_common::xml::attributes::BytesStartExt as _;
use litchi_opc::PackURI;
use quick_xml::events::{BytesStart, Event};
use quick_xml::name::{Namespace, NamespaceResolver, ResolveResult};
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

pub(super) const MARKUP_COMPATIBILITY: &[u8] =
    b"http://schemas.openxmlformats.org/markup-compatibility/2006";

/// The direct run properties that decide visibility. Properties holding a
/// compatibility block have one variant per branch a consumer may select.
#[derive(Clone, Default, PartialEq, Eq)]
pub(super) struct Direct {
    pub vanish: Option<bool>,
    pub web_hidden: Option<bool>,
    pub style: Option<Arc<str>>,
}

impl Direct {
    /// Apply a visibility property; `None` for a value that is not on/off.
    fn set(&mut self, local: &[u8], value: Option<String>) -> Option<()> {
        match local {
            b"rStyle" => self.style = Some(Arc::from(value?)),
            b"vanish" => self.vanish = Some(part_scan::on_off(value.as_deref())?),
            b"webHidden" => self.web_hidden = Some(part_scan::on_off(value.as_deref())?),
            _ => {},
        }
        Some(())
    }

    fn merge(&self, delta: &Self) -> Self {
        Self {
            vanish: delta.vanish.or(self.vanish),
            web_hidden: delta.web_hidden.or(self.web_hidden),
            style: delta.style.clone().or_else(|| self.style.clone()),
        }
    }
}

/// A run inside the note: a direct run of a direct paragraph, or a run
/// nested in a wrapper that a replacement would leave in place.
pub(super) struct Run {
    pub range: Range<usize>,
    pub open_end: usize,
    pub prefix: Box<[u8]>,
    pub properties: Option<Range<usize>>,
    /// Whether the run's start tag declares namespaces.
    pub declares: bool,
    pub paragraph: usize,
    /// A direct run of a direct paragraph, which the replacement rewrites.
    pub direct: bool,
    /// A run inside content the text projection cannot represent.
    pub opaque: bool,
    pub mark: bool,
    pub comment: bool,
    /// A tracked property change.
    pub revision: bool,
    /// The characters the run shows, as the note text reads them.
    pub text: String,
    /// Whether `text` is exactly what a text set would write for the run.
    pub plain: bool,
    /// A child that is neither text, a control nor a mark.
    pub other: bool,
    /// Visibility variants; empty when a value cannot be resolved.
    pub visibility: Vec<Direct>,
    pub bindings: Option<NamespaceBindings>,
    properties_seen: u8,
}

impl Run {
    /// Whether the run shows anything beyond its properties and marks.
    pub(super) fn content(&self) -> bool {
        !self.text.is_empty() || self.other
    }

    /// A run a replacement keeps in place: the reference mark's run, and a
    /// run holding only a comment reference.
    pub(super) fn kept(&self) -> bool {
        self.mark || (self.comment && !self.content())
    }
}

/// A direct paragraph of the note.
pub(super) struct Paragraph {
    pub start: usize,
    pub tag_end: usize,
    pub close: usize,
    pub empty: bool,
    pub prefix: Box<[u8]>,
    pub style: Option<Arc<str>>,
}

#[derive(Default)]
pub(super) struct Note {
    pub range: Range<usize>,
    pub paragraphs: Vec<Paragraph>,
    pub runs: Vec<Run>,
    /// Field markup anywhere in the note.
    pub field: bool,
    /// Content whose display the projection cannot tell: text in a field
    /// instruction, or a field without a stored result.
    unprojected: bool,
    /// Open complex fields, each with whether its result has begun.
    fields: Vec<bool>,
}

impl Note {
    /// The text the note shows when every run with content is plain and the
    /// content sits in one paragraph; `None` otherwise. Marks and their
    /// spacing, field instructions and deleted text are not note text; a
    /// field shows its stored result.
    pub(super) fn projection(&self) -> Option<String> {
        if self.unprojected || self.residual_marks() {
            return None;
        }
        let mut text = String::new();
        let mut paragraph = None;
        for run in self.runs.iter().filter(|run| !run.mark) {
            if run.content() && (!run.plain || run.other || run.opaque) {
                return None;
            }
            if run.text.is_empty() {
                continue;
            }
            if paragraph.is_some_and(|at| at != run.paragraph) {
                return None;
            }
            paragraph = Some(run.paragraph);
            text.push_str(&run.text);
        }
        Some(text)
    }

    /// Whether every run but the reference mark's resolves its visibility
    /// the same way: none names a style or sets hiding, in any branch, and
    /// all sit in paragraphs naming the same style or none.
    pub(super) fn uniform(&self) -> bool {
        let mut runs = self.runs.iter().filter(|run| !run.mark);
        let style = |run: &Run| {
            self.paragraphs
                .get(run.paragraph)
                .and_then(|paragraph| paragraph.style.as_deref())
        };
        let first = runs.clone().next().map(style);
        runs.all(|run| {
            style(run) == first.flatten()
                && !run.visibility.is_empty()
                && run
                    .visibility
                    .iter()
                    .all(|variant| *variant == Direct::default())
        })
    }

    fn residual_marks(&self) -> bool {
        self.runs
            .iter()
            .any(|run| run.mark && (run.other || !run.text.chars().all(char::is_whitespace)))
    }

    /// Content a replacement keeps beside the new text: anything shown
    /// outside the direct runs, and a mark run's characters other than
    /// spacing.
    pub(super) fn keeps_content(&self) -> bool {
        self.residual_marks() || self.runs.iter().any(|run| !run.direct && run.content())
    }
}

enum Frame {
    Note,
    Paragraph(usize),
    ParagraphProperties(usize),
    /// A wrapper whose runs keep their place in the paragraph.
    Wrapper,
    /// Content the replacement neither rewrites nor projects.
    Opaque,
    Run(usize),
    RunProperties(usize),
    Alternate(usize, Vec<Direct>),
    Branch(usize),
    Text(usize),
    Skip,
}

/// Wrappers whose runs show in line with the paragraph's own runs: inline
/// containers, inserted and moved-in revisions, content controls and the
/// stored result of a simple field.
const WRAPPERS: &[&[u8]] = &[
    b"hyperlink",
    b"smartTag",
    b"customXml",
    b"bdo",
    b"dir",
    b"ins",
    b"moveTo",
    b"sdt",
    b"sdtContent",
    b"fldSimple",
];
/// Paragraph children that mark a position and show nothing.
const MARKERS: &[&[u8]] = &[
    b"bookmarkStart",
    b"bookmarkEnd",
    b"commentRangeStart",
    b"commentRangeEnd",
    b"permStart",
    b"permEnd",
    b"proofErr",
    b"moveFromRangeStart",
    b"moveFromRangeEnd",
    b"moveToRangeStart",
    b"moveToRangeEnd",
    b"customXmlInsRangeStart",
    b"customXmlInsRangeEnd",
    b"customXmlDelRangeStart",
    b"customXmlDelRangeEnd",
    b"customXmlMoveFromRangeStart",
    b"customXmlMoveFromRangeEnd",
    b"customXmlMoveToRangeStart",
    b"customXmlMoveToRangeEnd",
];

/// A tab, or a break that is an ordinary text-wrapping line break: the
/// controls a text set writes for a tab and a line feed. Namespace
/// declarations are not control attributes.
fn plain_control(tag: &BytesStart<'_>, resolver: &NamespaceResolver) -> Result<bool> {
    let mut seen = 0u8;
    for attr in tag.checked_attributes() {
        let attr = attr.map_err(|_| complex())?;
        if attr.key.as_ref() == b"xmlns" || attr.key.as_ref().starts_with(b"xmlns:") {
            continue;
        }
        let (namespace, key) = resolver.resolve_attribute(attr.key);
        if !is_wordprocessing_namespace(&namespace) {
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

/// The identifiers a note element carries, read as the note catalog reads
/// them: unprefixed or WordprocessingML attributes with the local name `id`.
fn identities(
    tag: &BytesStart<'_>,
    resolver: &NamespaceResolver,
) -> Result<(Vec<i64>, Option<String>)> {
    let mut ids = Vec::new();
    let mut kind = None;
    for attr in tag.checked_attributes() {
        let attr = attr.map_err(|_| complex())?;
        if attr.key.as_ref() == b"xmlns" || attr.key.as_ref().starts_with(b"xmlns:") {
            continue;
        }
        let local = attr.key.local_name();
        if !matches!(local.as_ref(), b"id" | b"type")
            || (attr.key.prefix().is_some()
                && !is_wordprocessing_namespace(&resolver.resolve_attribute(attr.key).0))
        {
            continue;
        }
        let value = attr
            .decoded_and_normalized_value(quick_xml::XmlVersion::Implicit1_0, tag.decoder())
            .map_err(|_| complex())?;
        if local.as_ref() == b"id" {
            ids.push(value.trim().parse().unwrap_or(i64::MIN));
        } else {
            kind.get_or_insert_with(|| value.into_owned());
        }
    }
    Ok((ids, kind))
}

fn prefix_of(tag: &BytesStart<'_>) -> Box<[u8]> {
    tag.name()
        .prefix()
        .map_or_else(Box::default, |prefix| prefix.into_inner().into())
}

/// The innermost open frame, copied so that a handler may update the scan.
#[derive(Clone, Copy)]
enum Parent {
    Outside,
    Note,
    Paragraph(bool),
    ParagraphProperties(usize),
    Opaque,
    Run(usize),
    RunProperties(usize),
    Alternate(usize),
    Branch(usize),
    Text(usize),
}

struct Scan {
    kind: NoteKind,
    details: bool,
    note: Note,
    frames: Vec<Frame>,
    scopes: NamespaceCapture,
}

impl Scan {
    fn parent(&self) -> Parent {
        match self.frames.last() {
            None | Some(Frame::Skip) => Parent::Outside,
            Some(Frame::Note) => Parent::Note,
            Some(Frame::Paragraph(_)) => Parent::Paragraph(true),
            Some(Frame::Wrapper) => Parent::Paragraph(false),
            Some(Frame::ParagraphProperties(at)) => Parent::ParagraphProperties(*at),
            Some(Frame::Opaque) => Parent::Opaque,
            Some(Frame::Run(at)) => Parent::Run(*at),
            Some(Frame::RunProperties(at)) => Parent::RunProperties(*at),
            Some(Frame::Alternate(at, _)) => Parent::Alternate(*at),
            Some(Frame::Branch(at)) => Parent::Branch(*at),
            Some(Frame::Text(at)) => Parent::Text(*at),
        }
    }

    fn open(
        &mut self,
        tag: &BytesStart<'_>,
        resolver: &NamespaceResolver,
        range: Range<usize>,
        empty: bool,
    ) -> Result<()> {
        let local = tag.local_name();
        let local = local.as_ref();
        let resolved = resolver.resolve_element(tag.name()).0;
        let word = is_wordprocessing_namespace(&resolved);
        let compatibility = matches!(
            resolved,
            ResolveResult::Bound(Namespace(uri)) if uri == MARKUP_COMPATIBILITY
        );
        if part_scan::FIELD_MARKUP.contains(&local) {
            self.note.field = true;
        }
        let visibility = word && matches!(local, b"vanish" | b"webHidden" | b"rStyle");
        let frame = match self.parent() {
            Parent::Outside => Frame::Skip,
            Parent::Text(run) => {
                self.note.runs[run].plain = false;
                Frame::Skip
            },
            Parent::Note if word && local == b"p" => {
                self.note.paragraphs.push(Paragraph {
                    start: range.start,
                    tag_end: range.end,
                    close: range.end,
                    empty,
                    prefix: prefix_of(tag),
                    style: None,
                });
                Frame::Paragraph(self.note.paragraphs.len() - 1)
            },
            Parent::Note | Parent::Opaque if local != b"r" => Frame::Opaque,
            Parent::Note | Parent::Opaque => self.run(tag, resolver, range, false, true)?,
            Parent::Paragraph(direct) => {
                if word && local == b"r" {
                    self.run(tag, resolver, range, direct, false)?
                } else if word && direct && local == b"pPr" {
                    Frame::ParagraphProperties(self.paragraph())
                } else if word && WRAPPERS.contains(&local) {
                    Frame::Wrapper
                } else if word && MARKERS.contains(&local) {
                    Frame::Skip
                } else {
                    Frame::Opaque
                }
            },
            Parent::ParagraphProperties(paragraph) => {
                if word && local == b"pStyle" {
                    self.note.paragraphs[paragraph].style = crate::namespace::word_attribute_value(
                        tag,
                        b"val",
                        tag.decoder(),
                        resolver,
                    )
                    .map_err(|_| complex())?
                    .map(Arc::from);
                }
                Frame::Skip
            },
            Parent::Run(run) => self.run_child(tag, resolver, run, local, word, range)?,
            Parent::RunProperties(run) => {
                if word && local == b"rPrChange" {
                    self.note.runs[run].revision = true;
                } else if visibility {
                    let value = val(tag, resolver)?;
                    let variants = &mut self.note.runs[run].visibility;
                    if variants
                        .iter_mut()
                        .any(|variant| variant.set(local, value.clone()).is_none())
                    {
                        variants.clear();
                    }
                } else if compatibility && local == b"AlternateContent" {
                    return self.push(Frame::Alternate(run, Vec::new()), empty);
                }
                Frame::Skip
            },
            Parent::Alternate(run) => {
                if compatibility && matches!(local, b"Choice" | b"Fallback") {
                    if let Some(Frame::Alternate(_, branches)) = self.frames.last_mut() {
                        branches.push(Direct::default());
                    }
                    Frame::Branch(run)
                } else {
                    self.note.runs[run].visibility.clear();
                    Frame::Skip
                }
            },
            Parent::Branch(run) => {
                let mut known = !compatibility;
                if visibility {
                    let value = val(tag, resolver)?;
                    let at = self.frames.len() - 2;
                    if let Some(Frame::Alternate(_, branches)) = self.frames.get_mut(at)
                        && let Some(branch) = branches.last_mut()
                    {
                        known = branch.set(local, value).is_some();
                    }
                }
                if !known {
                    // A nested block or an invalid value has no single reading.
                    self.note.runs[run].visibility.clear();
                }
                Frame::Skip
            },
        };
        self.push(frame, empty)
    }

    fn paragraph(&self) -> usize {
        self.note.paragraphs.len().saturating_sub(1)
    }

    fn run(
        &mut self,
        tag: &BytesStart<'_>,
        resolver: &NamespaceResolver,
        range: Range<usize>,
        direct: bool,
        opaque: bool,
    ) -> Result<Frame> {
        let mut declares = false;
        for attr in tag.checked_attributes() {
            let key = attr.map_err(|_| complex())?.key;
            declares |= key.as_ref() == b"xmlns" || key.as_ref().starts_with(b"xmlns:");
        }
        let bindings = if self.details && direct {
            Some(self.scopes.capture(resolver)?)
        } else {
            None
        };
        self.note.runs.push(Run {
            range: range.clone(),
            open_end: range.end,
            prefix: prefix_of(tag),
            properties: None,
            declares,
            paragraph: self.paragraph(),
            direct,
            opaque,
            mark: false,
            comment: false,
            revision: false,
            text: String::new(),
            plain: true,
            other: false,
            visibility: vec![Direct::default()],
            bindings,
            properties_seen: 0,
        });
        Ok(Frame::Run(self.note.runs.len() - 1))
    }

    fn run_child(
        &mut self,
        tag: &BytesStart<'_>,
        resolver: &NamespaceResolver,
        index: usize,
        local: &[u8],
        word: bool,
        range: Range<usize>,
    ) -> Result<Frame> {
        let run = &mut self.note.runs[index];
        // The replacement recognizes the mark and the properties by their
        // local names, as the note catalog does.
        if local == self.kind.mark().as_bytes() {
            run.mark = true;
            return Ok(Frame::Skip);
        }
        if local == b"rPr" {
            run.properties_seen = run.properties_seen.saturating_add(1);
            if run.properties_seen > 1 {
                // Consumers disagree about which container applies.
                run.visibility.clear();
                return Ok(Frame::Skip);
            }
            run.properties = Some(range);
            return Ok(Frame::RunProperties(index));
        }
        if !word {
            run.other = true;
            run.plain = false;
            return Ok(Frame::Skip);
        }
        match local {
            b"t" => return Ok(Frame::Text(index)),
            b"tab" | b"br" => {
                run.plain &= plain_control(tag, resolver)?;
                run.text.push(if local == b"tab" { '\t' } else { '\n' });
            },
            // The hyphen controls show the characters they stand for.
            b"softHyphen" => run.text.push('\u{ad}'),
            b"noBreakHyphen" => run.text.push('\u{2011}'),
            // Field instructions and deleted text show nothing.
            b"lastRenderedPageBreak" | b"instrText" | b"delInstrText" | b"delText" => {},
            b"fldChar" => {
                let kind = crate::namespace::word_attribute_value(
                    tag,
                    b"fldCharType",
                    tag.decoder(),
                    resolver,
                )
                .map_err(|_| complex())?;
                let fields = &mut self.note.fields;
                match kind.as_deref() {
                    Some("begin") => fields.push(false),
                    Some("separate") if fields.last() == Some(&false) => {
                        fields.pop();
                        fields.push(true);
                    },
                    Some("end") if fields.pop() == Some(true) => {},
                    _ => self.note.unprojected = true,
                }
            },
            b"commentReference" => run.comment = true,
            _ => {
                run.plain = false;
                match part_scan::control_character(local) {
                    Some(character) => run.text.push(character),
                    None => run.other = true,
                }
            },
        }
        Ok(Frame::Skip)
    }

    fn push(&mut self, frame: Frame, empty: bool) -> Result<()> {
        self.frames.push(frame);
        if empty { self.close(None) } else { Ok(()) }
    }

    fn close(&mut self, end: Option<Range<usize>>) -> Result<()> {
        match self.frames.pop().ok_or_else(complex)? {
            Frame::Run(run) => {
                if let Some(end) = end {
                    self.note.runs[run].range.end = end.end;
                }
                if self.note.fields.last() == Some(&false) && self.note.runs[run].content() {
                    self.note.unprojected = true;
                }
            },
            Frame::RunProperties(run) => {
                if let (Some(end), Some(properties)) = (end, &mut self.note.runs[run].properties) {
                    properties.end = end.end;
                }
            },
            Frame::Alternate(run, mut branches) => {
                // The reader's property scan skips the block, and a consumer
                // that understands no branch and finds no fallback selects
                // nothing.
                branches.push(Direct::default());
                let visibility = &mut self.note.runs[run].visibility;
                let mut variants: Vec<Direct> = Vec::new();
                for variant in visibility.iter() {
                    for branch in &branches {
                        let merged = variant.merge(branch);
                        if !variants.contains(&merged) {
                            variants.push(merged);
                        }
                    }
                }
                *visibility = variants;
            },
            Frame::Paragraph(paragraph) => {
                if let Some(end) = end {
                    self.note.paragraphs[paragraph].close = end.start;
                }
            },
            _ => {},
        }
        Ok(())
    }

    fn text(&mut self, event: &Event<'_>) -> Result<()> {
        let Some(Frame::Text(index)) = self.frames.last() else {
            return Ok(());
        };
        let run = &mut self.note.runs[*index];
        let before = run.text.len();
        match event {
            Event::Text(content) => {
                run.text
                    .push_str(&content.xml10_content().map_err(|_| complex())?);
            },
            Event::CData(data) => {
                run.text
                    .push_str(&data.xml10_content().map_err(|_| complex())?);
            },
            Event::GeneralRef(reference) => {
                if let Ok(Some(character)) = reference.resolve_char_ref() {
                    run.text.push(character);
                } else {
                    let name = reference.decode().map_err(|_| complex())?;
                    match name.as_ref() {
                        "amp" => run.text.push('&'),
                        "lt" => run.text.push('<'),
                        "gt" => run.text.push('>'),
                        "quot" => run.text.push('"'),
                        "apos" => run.text.push('\''),
                        _ => run.plain = false,
                    }
                }
            },
            _ => return Ok(()),
        }
        // Literal tabs and line breaks in text are not the controls a text
        // set writes for them.
        if run.text[before..].contains(['\t', '\n', '\r']) {
            run.plain = false;
        }
        Ok(())
    }
}

fn val(tag: &BytesStart<'_>, resolver: &NamespaceResolver) -> Result<Option<String>> {
    crate::namespace::word_attribute_value(tag, b"val", tag.decoder(), resolver)
        .map_err(|_| complex())
}

impl Note {
    /// Scan the notes part for normal note `id` of `kind`. An identity
    /// carried by more than one element, a note outside the part's root and
    /// namespace declarations written with character references are
    /// refused. `details` captures each direct run's namespace scope for a
    /// property splice.
    pub(super) fn scan(xml: &[u8], kind: NoteKind, id: u32, details: bool) -> Result<Self> {
        let origin = ReaderOrigin::of(xml);
        let offset = |position| origin.offset(position).ok_or_else(complex);
        let mut reader = NsReader::from_reader(xml);
        let mut scan = Scan {
            kind,
            details,
            note: Note::default(),
            frames: Vec::new(),
            scopes: NamespaceCapture::default(),
        };
        let wanted = i64::from(id);
        let mut depth = 0usize;
        let mut nodes = 0usize;
        let mut matches = 0usize;
        let mut selected = false;
        let mut found = false;
        loop {
            let start = offset(reader.buffer_position())?;
            let event = reader.read_event().map_err(|_| complex())?;
            let end = offset(reader.buffer_position())?;
            match &event {
                Event::Start(tag) | Event::Empty(tag) => {
                    let empty = matches!(event, Event::Empty(_));
                    nodes += 1;
                    if depth >= 256 || nodes > 1_000_000 {
                        return Err(complex());
                    }
                    if tag.attributes_raw().contains(&b'&') {
                        for attr in tag.checked_attributes() {
                            let attr = attr.map_err(|_| complex())?;
                            let key = attr.key.as_ref();
                            if (key == b"xmlns" || key.starts_with(b"xmlns:"))
                                && attr.value.contains(&b'&')
                            {
                                return Err(complex());
                            }
                        }
                    }
                    let resolver = reader.resolver();
                    let local = tag.local_name();
                    if depth == 0
                        && (local.as_ref() != kind.part_root().as_bytes()
                            || !is_wordprocessing_namespace(
                                &resolver.resolve_element(tag.name()).0,
                            ))
                    {
                        return Err(complex());
                    }
                    if local.as_ref() == kind.local_name().as_bytes() {
                        let (ids, note_type) = identities(tag, resolver)?;
                        if ids.contains(&wanted) {
                            matches += 1;
                            if ids.len() > 1 || matches > 1 {
                                return Err(complex());
                            }
                            if depth == 1 && note_type.as_deref().is_none_or(|ty| ty == "normal") {
                                found = true;
                                scan.note.range = start..end;
                                if !empty {
                                    selected = true;
                                    scan.frames.push(Frame::Note);
                                    depth += 1;
                                }
                                continue;
                            }
                        }
                    }
                    if selected {
                        scan.open(tag, resolver, start..end, empty)?;
                    }
                    if !empty {
                        depth += 1;
                    }
                },
                Event::End(_) => {
                    depth = depth.checked_sub(1).ok_or_else(complex)?;
                    if selected {
                        scan.close(Some(start..end))?;
                        if depth == 1 {
                            selected = false;
                            scan.note.range.end = end;
                        }
                    }
                },
                Event::Text(_) | Event::CData(_) | Event::GeneralRef(_) if selected => {
                    scan.text(&event)?;
                },
                Event::DocType(_) => return Err(complex()),
                Event::Eof => break,
                _ => {},
            }
        }
        if depth != 0 || (matches > 0 && !found) {
            return Err(complex());
        }
        if !found {
            return Err(not_found());
        }
        scan.note.unprojected |= !scan.note.fields.is_empty();
        Ok(scan.note)
    }
}
