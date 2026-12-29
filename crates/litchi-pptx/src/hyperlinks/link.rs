//! Click actions on shapes and text runs, read and written in place.
//!
//! [`Click`] is a click action as authored (`a:hlinkClick`): an optional
//! relationship, an action URI and a tooltip. A slide resolves it to a
//! [`Link`] through its relationships: an external URL, a slide of the
//! presentation, or a relationship-free action such as the next-slide jump.
//! The writer side ([`ShapeLinks`]) locates the shape-level click
//! (`p:cNvPr`) and each text run's (`a:rPr`) of one shape fragment so the
//! editor can replace or remove them byte-exactly.

use litchi_ooxml_common::xml::attributes::BytesStartExt as _;
use std::ops::Range;

use litchi_core::Position;
use quick_xml::events::{BytesStart, Event};
use quick_xml::name::{Namespace, ResolveResult};
use quick_xml::reader::NsReader;

use crate::{Error, Result};

const DML: &[u8] = b"http://schemas.openxmlformats.org/drawingml/2006/main";
const STRICT_DML: &[u8] = b"http://purl.oclc.org/ooxml/drawingml/main";
const PML: &[u8] = b"http://schemas.openxmlformats.org/presentationml/2006/main";
const STRICT_PML: &[u8] = b"http://purl.oclc.org/ooxml/presentationml/main";
pub(crate) const REL: &str = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
pub(crate) const STRICT_REL: &str = "http://purl.oclc.org/ooxml/officeDocument/relationships";
const MAX_DEPTH: usize = 256;
pub(crate) const MAX_TEXT_BYTES: usize = 1 << 20;

/// A click action as authored (`a:hlinkClick`), not yet resolved.
#[derive(Clone, Default, PartialEq, Eq)]
pub struct Click {
    pub(crate) relationship_id: Option<String>,
    action: Option<String>,
    tooltip: Option<String>,
}

impl std::fmt::Debug for Click {
    fn fmt(&self, formatter: &mut std::fmt::Formatter<'_>) -> std::fmt::Result {
        formatter
            .debug_struct("Click")
            .field("has_relationship", &self.relationship_id.is_some())
            .finish_non_exhaustive()
    }
}

impl Click {
    /// The click action of a text run.
    #[must_use]
    pub fn from_text(link: &litchi_drawingml::text::body::Hyperlink) -> Self {
        Self {
            relationship_id: litchi_drawingml::text::body::raw::hyperlink_relationship_id(link)
                .filter(|id| !id.is_empty())
                .map(str::to_owned),
            action: link.action.clone(),
            tooltip: link.tooltip.clone(),
        }
    }

    /// The shape-level click action of a shape (`p:cNvPr/a:hlinkClick`),
    /// if it has one.
    ///
    /// # Errors
    ///
    /// Returns an error for a malformed shape fragment.
    pub fn of_shape(shape: crate::shape::Shape<'_>) -> Result<Option<Self>> {
        // Most shapes carry no click at all: skip the standalone parse.
        if !mentions_click(shape.xml()?) {
            return Ok(None);
        }
        let fragment = shape.self_contained_xml()?;
        Ok(ShapeLinks::scan(&fragment)?.shape_click)
    }

    /// The action URI (`action`), such as `ppaction://hlinksldjump`.
    #[must_use]
    pub fn action(&self) -> Option<&str> {
        self.action.as_deref()
    }

    /// The tooltip (`tooltip`).
    #[must_use]
    pub fn tooltip(&self) -> Option<&str> {
        self.tooltip.as_deref()
    }
}

/// Where a click action leads.
#[derive(Debug, Clone, PartialEq, Eq)]
pub enum Target {
    /// An external target (`TargetMode="External"`): a URL, an e-mail
    /// address or a file, verbatim.
    Url(String),
    /// A slide of this presentation, by zero-based position.
    Slide(Position),
    /// A relationship-free action, such as
    /// `ppaction://hlinkshowjump?jump=nextslide`.
    Action(String),
}

/// A resolved click action.
#[derive(Debug, Clone, PartialEq, Eq)]
pub struct Link {
    /// Where the click leads.
    pub target: Target,
    /// The tooltip.
    pub tooltip: Option<String>,
}

impl Link {
    /// Resolve `click` with its owner's relationship lookup: `relationship`
    /// answers a relationship ID with `(external, target)`, the target
    /// being the URL of an external relationship or the part name of an
    /// internal one; `slide` answers a part name with its slide position.
    ///
    /// # Errors
    ///
    /// Propagates the lookups' errors.
    pub(crate) fn resolve(
        click: &Click,
        relationship: impl FnOnce(&str) -> Result<Option<(bool, String)>>,
        slide: impl FnOnce(&str) -> Result<Option<Position>>,
    ) -> Result<Option<Self>> {
        let tooltip = click.tooltip.clone().filter(|tooltip| !tooltip.is_empty());
        let target = match click.relationship_id.as_deref() {
            None => match click.action.as_deref() {
                Some(action) if !action.is_empty() => Target::Action(action.to_owned()),
                _ => return Ok(None),
            },
            Some(id) => match relationship(id)? {
                None => return Ok(None),
                Some((true, url)) => Target::Url(url),
                Some((false, part)) => match slide(&part)? {
                    Some(position) => Target::Slide(position),
                    None => return Ok(None),
                },
            },
        };
        Ok(Some(Self { target, tooltip }))
    }
}

/// One element of a shape fragment the writer edits.
#[derive(Debug, Clone, Default)]
pub(crate) struct Element {
    /// The start tag (the whole element when it is empty).
    pub(crate) tag: Range<usize>,
    pub(crate) empty: bool,
    /// The start of the end tag, when the element is not empty.
    pub(crate) end: Option<usize>,
    /// The qualified name's prefix (`a`), empty for a default namespace.
    pub(crate) prefix: Vec<u8>,
    /// The local name.
    pub(crate) local: Vec<u8>,
    /// The spans of the element's direct `a:hlinkClick` children.
    pub(crate) clicks: Vec<Range<usize>>,
    /// Where a new `a:hlinkClick` goes: before the first direct child that
    /// must follow it, else before the end tag.
    pub(crate) insert: Option<usize>,
    /// The first direct `a:hlinkClick`'s action, as authored.
    pub(crate) click: Option<Click>,
    /// The spans of the element's direct hover actions: `a:hlinkHover` in
    /// `p:cNvPr`, `a:hlinkMouseOver` in `a:rPr`.
    pub(crate) hovers: Vec<Range<usize>>,
    /// Where a new hover action goes: before the first direct child that
    /// must follow it, else before the end tag.
    pub(crate) hover_insert: Option<usize>,
    /// The first direct hover action, as authored.
    pub(crate) hover: Option<Click>,
}

impl Element {
    /// Where a new click goes in a non-empty element.
    pub(crate) fn insertion(&self) -> Option<usize> {
        self.insert.or(self.end)
    }

    /// Where a new hover action goes in a non-empty element.
    pub(crate) fn hover_insertion(&self) -> Option<usize> {
        self.hover_insert.or(self.end)
    }
}

/// A run-like child of a paragraph (`a:r`, `a:br`, `a:fld`), as the text
/// reader counts them.
#[derive(Debug, Clone)]
pub(crate) struct RunSlot {
    /// Whether it is a text run (`a:r`).
    pub(crate) text: bool,
    /// The end of the run's start tag (where a new `a:rPr` goes).
    pub(crate) open_end: usize,
    /// The run's prefix.
    pub(crate) prefix: Vec<u8>,
    /// Its character properties.
    pub(crate) properties: Option<Element>,
}

/// The click-action slots of one shape fragment.
#[derive(Debug, Clone, Default)]
pub(crate) struct ShapeLinks {
    /// The shape's `p:cNvPr`.
    pub(crate) non_visual: Option<Element>,
    /// The shape-level click action.
    pub(crate) shape_click: Option<Click>,
    /// The run-like children of each paragraph of the shape's text body.
    pub(crate) paragraphs: Vec<Vec<RunSlot>>,
    /// The DrawingML prefix the fragment binds, if any element used one.
    pub(crate) drawing_prefix: Option<Vec<u8>>,
    /// Whether the fragment uses Strict namespaces.
    pub(crate) strict: bool,
    /// The end of the fragment root's start tag.
    pub(crate) root_open_end: usize,
    /// Elements that place a link whose binding only decodes to DrawingML
    /// or PresentationML, recorded by an edit scan.
    decoded: Vec<Decoded>,
    /// The paragraphs of the text body as a reader that decodes every
    /// binding counts them, recorded by an edit scan.
    view: Vec<ViewParagraph>,
    /// Where each click element (`hlinkClick` bound to DrawingML or
    /// PresentationML, as spelled or through a character reference) sits,
    /// recorded by an edit scan.
    clicks: Vec<ClickSite>,
    /// Whether a hover action element is bound to DrawingML only through a
    /// character reference, recorded by an edit scan.
    pub(crate) decoded_hover: bool,
}

/// Where a click element sits in a shape fragment.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
enum ClickSite {
    /// In the shape's non-visual properties.
    NonVisual,
    /// In the text body, after this many listed paragraphs had begun and
    /// this many run-like children of the last of them.
    Body { paragraphs: usize, runs: usize },
    /// Elsewhere.
    Other,
}

/// A paragraph a reader that decodes every binding sees: a listed one or
/// one bound only through a character reference, with the run-like
/// children and text runs that reader finds in it.
#[derive(Debug, Clone, Copy, Default)]
struct ViewParagraph {
    listed: bool,
    runs: usize,
    text_runs: usize,
}

/// Where an element bound only through a character reference sits, when a
/// reader that decodes the binding would place or read a link differently.
/// Decoded elements elsewhere, such as an extension list of the geometry or
/// of the body properties, place no link and are not recorded; neither is
/// a decoded child that a new click precedes (`a:rtl`, `a:extLst`, a
/// mouse-over or hover action), whose position this scan records.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
enum Decoded {
    /// The shape's non-visual properties or a click in them: it can shadow
    /// the shape's own click.
    NonVisual,
    /// The text body: every paragraph in it is hidden from this scan.
    Body,
    /// A paragraph at this index, which shifts every later paragraph and
    /// hides its runs.
    Paragraph(usize),
    /// A text run, in any namespace, inside the hidden paragraph at this
    /// index: a shape-wide link would miss its properties.
    ParagraphText(usize),
    /// A run at (paragraph, run), which shifts the later runs of its
    /// paragraph; `text` when it is a text run, whose properties a
    /// shape-wide link would write.
    Run {
        paragraph: usize,
        run: usize,
        text: bool,
    },
    /// A property block or click inside the listed run at (paragraph, run),
    /// competing with the one the edit writes.
    Within(usize, usize),
}

fn is_run_name(local: &[u8]) -> bool {
    matches!(local, b"r" | b"br" | b"fld")
}

fn is(namespace: &ResolveResult<'_>, wanted: [&[u8]; 2]) -> bool {
    matches!(namespace, ResolveResult::Bound(Namespace(value)) if wanted.contains(value))
}

fn invalid(message: &str) -> Error {
    Error::Invalid(format!("shape hyperlink: {message}"))
}

/// The children of `a:rPr` that follow `a:hlinkClick` (CT_TextCharacterProperties).
const AFTER_RUN_CLICK: [&[u8]; 3] = [b"hlinkMouseOver", b"rtl", b"extLst"];
/// The children of `p:cNvPr` that follow `a:hlinkClick` (CT_NonVisualDrawingProps).
const AFTER_SHAPE_CLICK: [&[u8]; 2] = [b"hlinkHover", b"extLst"];
/// The children of `a:rPr` that follow `a:hlinkMouseOver`.
const AFTER_RUN_HOVER: [&[u8]; 2] = [b"rtl", b"extLst"];
/// The children of `p:cNvPr` that follow `a:hlinkHover`.
const AFTER_SHAPE_HOVER: [&[u8]; 1] = [b"extLst"];

/// The hover action element of a click slot: `a:hlinkHover` in `p:cNvPr`
/// (CT_NonVisualDrawingProps), `a:hlinkMouseOver` in `a:rPr`
/// (CT_TextCharacterProperties).
fn hover_name(slot: Slot) -> &'static [u8] {
    match slot {
        Slot::NonVisual => b"hlinkHover",
        Slot::Properties(..) => b"hlinkMouseOver",
    }
}

/// Elements whose identity places a hyperlink: a shape's non-visual
/// properties, its text body, paragraphs, runs, run properties and clicks,
/// and the children a new click must precede.
const PLACING: [&[u8]; 13] = [
    b"nvSpPr",
    b"cNvPr",
    b"txBody",
    b"p",
    b"r",
    b"br",
    b"fld",
    b"rPr",
    b"hlinkClick",
    b"hlinkMouseOver",
    b"hlinkHover",
    b"rtl",
    b"extLst",
];

/// Whether a binding that reads as another namespace decodes to
/// DrawingML or PresentationML.
fn decodes_to_markup(
    namespace: &ResolveResult<'_>,
    decoder: quick_xml::encoding::Decoder,
) -> Result<bool> {
    let ResolveResult::Bound(Namespace(uri)) = namespace else {
        return Ok(false);
    };
    if !uri.contains(&b'&') {
        return Ok(false);
    }
    let decoded = litchi_opc::xml_namespace::decoded_uri(uri, decoder)
        .map_err(|error| Error::Xml(error.to_string()))?;
    let decoded = ResolveResult::Bound(Namespace(decoded.as_bytes()));
    Ok(is(&decoded, [DML, STRICT_DML]) || is(&decoded, [PML, STRICT_PML]))
}

pub(crate) fn relationship_namespace(namespace: &ResolveResult<'_>) -> bool {
    is(namespace, [REL.as_bytes(), STRICT_REL.as_bytes()])
}

pub(crate) fn attribute(
    reader: &NsReader<&[u8]>,
    element: &BytesStart<'_>,
    local: &[u8],
    relationship: bool,
) -> Result<Option<String>> {
    for attribute in element.checked_attributes() {
        let attribute = attribute.map_err(|error| Error::Xml(error.to_string()))?;
        let (namespace, name) = reader.resolver().resolve_attribute(attribute.key);
        let wanted = if relationship {
            relationship_namespace(&namespace)
        } else {
            matches!(namespace, ResolveResult::Unbound)
        };
        if wanted && name.as_ref() == local {
            let value = attribute
                .decoded_and_normalized_value(quick_xml::XmlVersion::Implicit1_0, reader.decoder())
                .map_err(|error| Error::Xml(error.to_string()))?;
            if value.len() > MAX_TEXT_BYTES {
                return Err(Error::Limit {
                    kind: crate::opened::LimitKind::Codec(
                        crate::opened::CodecLimitKind::XmlAttributeBytes,
                    ),
                    observed: value.len(),
                    maximum: MAX_TEXT_BYTES,
                });
            }
            return Ok(Some(value.into_owned()));
        }
    }
    Ok(None)
}

impl ShapeLinks {
    /// Scan a standalone shape fragment (its root is the shape element).
    pub(crate) fn scan(fragment: &[u8]) -> Result<Self> {
        Self::scan_with(fragment, false)
    }

    /// [`Self::scan`] for a hyperlink edit of the run at `target`
    /// (paragraph, run), or of the shape when `target` is `None`. The edit
    /// is refused when an element that places the link has a binding that
    /// reads as another namespace but decodes to DrawingML or
    /// PresentationML, and that element could shift or shadow the target: a
    /// reader that decodes the binding would see a different run, property
    /// block or click than this scan, so a written link could repeat or miss
    /// one.
    ///
    /// A removal changes nothing any reader sees, and is not refused, when
    /// no click element sits where either reading could address the
    /// target: text, comments and elements of other namespaces that spell
    /// `hlinkClick` are not clicks.
    pub(crate) fn scan_for_edit(
        fragment: &[u8],
        target: Option<(usize, usize)>,
        removal: bool,
    ) -> Result<Self> {
        let links = Self::scan_with(fragment, true)?;
        if !removal || links.click_competes(target) {
            links.refuse_shadowed(target, false)?;
        }
        Ok(links)
    }

    /// [`Self::scan_for_edit`] for the run that is the `text_run`th text run
    /// (`a:r`) of `paragraph`, returning its position among the run-like
    /// children. Line breaks and fields do not count towards the position,
    /// so a break or field bound only through a character reference shifts
    /// nothing a decoding reader would select differently.
    pub(crate) fn scan_for_text_run_edit(
        fragment: &[u8],
        paragraph: usize,
        text_run: usize,
        removal: bool,
    ) -> Result<(Self, usize)> {
        let links = Self::scan_with(fragment, true)?;
        let run = links
            .paragraphs
            .get(paragraph)
            .and_then(|runs| {
                runs.iter()
                    .enumerate()
                    .filter(|(_, run)| run.text)
                    .nth(text_run)
            })
            .map(|(index, _)| index)
            .ok_or_else(|| invalid("the run position is past the last text run"))?;
        if !removal || links.click_competes(Some((paragraph, run))) {
            links.refuse_shadowed(Some((paragraph, run)), true)?;
        }
        Ok((links, run))
    }

    /// Whether a click element sits where a reader, decoding every binding
    /// or not, could find it at `target` (paragraph, run-like child), or
    /// anywhere a shape-wide edit (`None`) reaches. A reader that decodes
    /// every binding sees the listed paragraphs and runs and possibly more
    /// before them, so what it addresses at `target` lies no later than
    /// the listed target run.
    fn click_competes(&self, target: Option<(usize, usize)>) -> bool {
        let Some((paragraph, run)) = target else {
            return !self.clicks.is_empty();
        };
        self.clicks.iter().any(|site| match *site {
            ClickSite::NonVisual => false,
            ClickSite::Other => true,
            ClickSite::Body { paragraphs, runs } => {
                paragraphs <= paragraph || (paragraphs == paragraph + 1 && runs <= run + 1)
            },
        })
    }

    /// Refuse the edit when a decoded element could shift or shadow
    /// `target`. With `text_only`, the target was selected among text runs.
    fn refuse_shadowed(&self, target: Option<(usize, usize)>, text_only: bool) -> Result<()> {
        let text_run = |paragraph: usize, run: usize| {
            self.paragraphs
                .get(paragraph)
                .and_then(|runs| runs.get(run))
                .is_some_and(|run| run.text)
        };
        let shadowed = self.decoded.iter().any(|mark| match (target, *mark) {
            (_, Decoded::Body) => true,
            (None, Decoded::NonVisual | Decoded::ParagraphText(_)) => true,
            // A hidden paragraph without a text run holds nothing a
            // shape-wide link writes.
            (None, Decoded::Paragraph(_)) => false,
            // A shape-wide link writes every text run, wherever it sits.
            (None, Decoded::Run { text, .. }) => text,
            (None, Decoded::Within(p, r)) => text_run(p, r),
            (Some(_), Decoded::NonVisual) => false,
            // Hidden paragraphs are checked below, as a whole.
            (Some(_), Decoded::Paragraph(_) | Decoded::ParagraphText(_)) => false,
            (
                Some((paragraph, run)),
                Decoded::Run {
                    paragraph: p,
                    run: at,
                    text,
                },
            ) => p == paragraph && at <= run && (text || !text_only),
            (Some(target), Decoded::Within(p, r)) => target == (p, r),
        });
        let shadowed = shadowed
            || target
                .is_some_and(|(paragraph, run)| self.paragraph_competes(paragraph, run, text_only));
        if shadowed {
            return Err(Error::refused(
                litchi_core::edit::RefusalKind::UnsupportedContent,
                "set_hyperlink",
                "a hyperlink cannot be placed when a run, paragraph or property element before it is bound to its namespace only through a character reference",
            ));
        }
        Ok(())
    }

    /// Whether a reader that decodes every binding finds another run at
    /// the target's address: the paragraph at the target's index in that
    /// reader's list is a different one, holding a run at the target's
    /// position. The address counts text runs with `text_only`, run-like
    /// children otherwise. A target past the listed paragraphs or runs
    /// competes with nothing; the edit reports it missing.
    fn paragraph_competes(&self, paragraph: usize, run: usize, text_only: bool) -> bool {
        let Some(runs) = self.paragraphs.get(paragraph) else {
            return false;
        };
        let Some(seen) = self.view.get(paragraph) else {
            return false;
        };
        // The view holds every listed paragraph in order, so the target's
        // own paragraph is at its index only when no hidden one precedes.
        if seen.listed && self.view[..paragraph].iter().all(|view| view.listed) {
            return false;
        }
        if text_only {
            let position = runs[..run.min(runs.len())]
                .iter()
                .filter(|slot| slot.text)
                .count();
            seen.text_runs > position
        } else {
            seen.runs > run
        }
    }

    fn scan_with(fragment: &[u8], edit: bool) -> Result<Self> {
        let origin = litchi_core::xml::ReaderOrigin::of(fragment);
        let mut reader = NsReader::from_reader(fragment);
        reader.config_mut().check_end_names = true;
        let mut out = Self::default();
        // (local name, is DrawingML, is PresentationML, element index into
        // `open` when it is one the writer tracks).
        let mut stack: Vec<(Vec<u8>, bool, bool, Option<Slot>)> = Vec::new();
        let mut in_body = false;
        // Whether the open child of the current paragraph is a listed run:
        // a run under a paragraph in another namespace is not one, and its
        // properties must not be attributed to the previous run.
        let mut listed_run = false;
        // Whether the open child of the text body is a paragraph in the
        // view of a reader that decodes every binding.
        let mut view_open = false;
        loop {
            let before = origin
                .offset(reader.buffer_position())
                .ok_or_else(|| invalid("offset overflow"))?;
            let decoder = reader.decoder();
            let (namespace, event) = reader
                .read_resolved_event()
                .map_err(|error| Error::Xml(error.to_string()))?;
            let dml = is(&namespace, [DML, STRICT_DML]);
            let pml = is(&namespace, [PML, STRICT_PML]);
            let strict = is(&namespace, [STRICT_DML, STRICT_PML]);
            let decoded = edit && !dml && !pml && decodes_to_markup(&namespace, decoder)?;
            let after = origin
                .offset(reader.buffer_position())
                .ok_or_else(|| invalid("offset overflow"))?;
            match event {
                Event::Start(ref element) | Event::Empty(ref element) => {
                    let empty = matches!(event, Event::Empty(_));
                    let local = element.local_name().as_ref().to_vec();
                    if edit && in_body && stack.len() == 2 {
                        view_open = false;
                        let listed = dml
                            && stack
                                .last()
                                .is_some_and(|(name, _, pml, _)| *pml && name == b"txBody");
                        if local == b"p" && (listed || decoded) {
                            out.view.push(ViewParagraph {
                                listed,
                                ..ViewParagraph::default()
                            });
                            view_open = true;
                        }
                    }
                    if edit
                        && in_body
                        && view_open
                        && stack.len() == 3
                        && (dml || decoded)
                        && is_run_name(&local)
                        && let Some(seen) = out.view.last_mut()
                    {
                        seen.runs += 1;
                        seen.text_runs += usize::from(local == b"r");
                    }
                    if edit
                        && in_body
                        && stack.len() == 3
                        && local == b"r"
                        && stack
                            .last()
                            .is_some_and(|(name, dml, pml, _)| name == b"p" && !dml && !pml)
                        && out
                            .decoded
                            .contains(&Decoded::Paragraph(out.paragraphs.len()))
                    {
                        out.decoded
                            .push(Decoded::ParagraphText(out.paragraphs.len()));
                    }
                    if decoded && matches!(local.as_slice(), b"hlinkHover" | b"hlinkMouseOver") {
                        out.decoded_hover = true;
                    }
                    if edit && local == b"hlinkClick" && (dml || pml || decoded) {
                        let non_visual = stack.get(1).is_some_and(|(name, ..)| {
                            matches!(
                                name.as_slice(),
                                b"nvSpPr"
                                    | b"nvPicPr"
                                    | b"nvGrpSpPr"
                                    | b"nvCxnSpPr"
                                    | b"nvGraphicFramePr"
                            )
                        });
                        out.clicks.push(if non_visual {
                            ClickSite::NonVisual
                        } else if in_body {
                            ClickSite::Body {
                                paragraphs: out.paragraphs.len(),
                                runs: out.paragraphs.last().map_or(0, Vec::len),
                            }
                        } else {
                            ClickSite::Other
                        });
                    }
                    if decoded && PLACING.contains(&local.as_slice()) {
                        let depth = stack.len();
                        let paragraphs = out.paragraphs.len();
                        let runs = out.paragraphs.last().map_or(0, Vec::len);
                        let parent = stack
                            .last()
                            .map(|(name, _, _, slot)| (name.as_slice(), *slot));
                        let mark = match (depth, local.as_slice(), parent) {
                            (1, b"nvSpPr", _) => Some(Decoded::NonVisual),
                            (1, b"txBody", _) => Some(Decoded::Body),
                            (2, b"cNvPr", _) => Some(Decoded::NonVisual),
                            (3, b"hlinkClick", Some((_, Some(Slot::NonVisual)))) => {
                                Some(Decoded::NonVisual)
                            },
                            (2, b"p", _) if in_body => Some(Decoded::Paragraph(paragraphs)),
                            (3, name, Some((b"p", _))) if in_body && is_run_name(name) => {
                                Some(Decoded::Run {
                                    paragraph: paragraphs.saturating_sub(1),
                                    run: runs,
                                    text: name == b"r",
                                })
                            },
                            (4, b"rPr", _) if in_body && listed_run => Some(Decoded::Within(
                                paragraphs.saturating_sub(1),
                                runs.saturating_sub(1),
                            )),
                            (5, b"hlinkClick", Some((_, Some(Slot::Properties(p, r))))) => {
                                Some(Decoded::Within(p, r))
                            },
                            _ => None,
                        };
                        out.decoded.extend(mark);
                    }
                    let prefix = element
                        .name()
                        .prefix()
                        .map(|prefix| prefix.into_inner().to_vec())
                        .unwrap_or_default();
                    if stack.is_empty() {
                        out.root_open_end = after;
                        out.strict = strict;
                    }
                    if dml && out.drawing_prefix.is_none() {
                        out.drawing_prefix = Some(prefix.clone());
                    }
                    let depth = stack.len();
                    let parent = stack
                        .last()
                        .map(|(name, dml, pml, slot)| (name.clone(), *dml, *pml, *slot));
                    let mut slot = None;
                    // A direct child that must follow a new click.
                    if let Some((_, _, _, Some(parent_slot))) = &parent {
                        let target = out.element_mut(*parent_slot);
                        let (follows, follows_hover) = match parent_slot {
                            Slot::NonVisual => (
                                AFTER_SHAPE_CLICK.contains(&local.as_slice()),
                                AFTER_SHAPE_HOVER.contains(&local.as_slice()),
                            ),
                            Slot::Properties(..) => (
                                AFTER_RUN_CLICK.contains(&local.as_slice()),
                                AFTER_RUN_HOVER.contains(&local.as_slice()),
                            ),
                        };
                        let hovering = dml && local == hover_name(*parent_slot);
                        // A hover's attributes are read by edits alone, so a
                        // read finds what it found before hovers were tracked.
                        let click = if dml && (local == b"hlinkClick" || (hovering && edit)) {
                            Some(Click {
                                relationship_id: attribute(&reader, element, b"id", true)?
                                    .filter(|id| !id.is_empty()),
                                action: attribute(&reader, element, b"action", false)?,
                                tooltip: attribute(&reader, element, b"tooltip", false)?,
                            })
                        } else {
                            None
                        };
                        if let Some(target) = target {
                            match &click {
                                Some(click) if !hovering => {
                                    // Spans are completed at the end event.
                                    target.clicks.push(before..after);
                                    if target.click.is_none() {
                                        target.click = Some(click.clone());
                                    }
                                },
                                _ => {
                                    if hovering {
                                        target.hovers.push(before..after);
                                        if target.hover.is_none() {
                                            target.hover.clone_from(&click);
                                        }
                                    }
                                    if follows && target.insert.is_none() {
                                        target.insert = Some(before);
                                    }
                                    if follows_hover && target.hover_insert.is_none() {
                                        target.hover_insert = Some(before);
                                    }
                                },
                            }
                        }
                        if *parent_slot == Slot::NonVisual
                            && out.shape_click.is_none()
                            && !hovering
                            && let Some(click) = click
                        {
                            out.shape_click = Some(click);
                        }
                    }
                    if pml && local == b"cNvPr" && out.non_visual.is_none() && depth == 2 {
                        out.non_visual = Some(Element {
                            tag: before..after,
                            empty,
                            prefix: prefix.clone(),
                            local: local.clone(),
                            ..Element::default()
                        });
                        slot = Some(Slot::NonVisual);
                    }
                    if pml && local == b"txBody" && depth == 1 {
                        in_body = true;
                    }
                    if depth == 3 {
                        listed_run = false;
                    }
                    if in_body && dml {
                        match (local.as_slice(), &parent) {
                            (b"p", Some((name, _, true, _))) if name.as_slice() == b"txBody" => {
                                out.paragraphs.push(Vec::new());
                            },
                            (b"r" | b"br" | b"fld", Some((name, true, _, _)))
                                if name.as_slice() == b"p" && depth == 3 =>
                            {
                                if let Some(runs) = out.paragraphs.last_mut() {
                                    runs.push(RunSlot {
                                        text: local == b"r",
                                        open_end: after,
                                        prefix: prefix.clone(),
                                        properties: None,
                                    });
                                    listed_run = true;
                                }
                            },
                            (b"rPr", Some((name, true, _, _)))
                                if depth == 4
                                    && listed_run
                                    && matches!(name.as_slice(), b"r" | b"br" | b"fld") =>
                            {
                                let paragraph = out.paragraphs.len().saturating_sub(1);
                                let run = out
                                    .paragraphs
                                    .last()
                                    .map_or(0, |runs| runs.len().saturating_sub(1));
                                if let Some(slot_run) =
                                    out.paragraphs.last_mut().and_then(|runs| runs.last_mut())
                                {
                                    slot_run.properties = Some(Element {
                                        tag: before..after,
                                        empty,
                                        prefix: prefix.clone(),
                                        local: local.clone(),
                                        ..Element::default()
                                    });
                                    slot = Some(Slot::Properties(paragraph, run));
                                }
                            },
                            _ => {},
                        }
                    }
                    if !empty {
                        if stack.len() >= MAX_DEPTH {
                            return Err(invalid("the shape is nested too deeply"));
                        }
                        stack.push((local, dml, pml, slot));
                    }
                },
                Event::End(_) => {
                    let Some((local, dml, pml, slot)) = stack.pop() else {
                        return Err(invalid("unbalanced shape fragment"));
                    };
                    if let Some(slot) = slot
                        && let Some(element) = out.element_mut(slot)
                    {
                        element.end = Some(before);
                    }
                    if dml
                        && let Some((_, _, _, Some(parent))) = stack.last()
                        && (local == b"hlinkClick" || local == hover_name(*parent))
                        && let Some(element) = out.element_mut(*parent)
                        && let Some(span) = if local == b"hlinkClick" {
                            element.clicks.last_mut()
                        } else {
                            element.hovers.last_mut()
                        }
                    {
                        span.end = after;
                    }
                    if pml && local == b"txBody" && stack.len() == 1 {
                        in_body = false;
                    }
                    if stack.is_empty() {
                        break;
                    }
                },
                Event::Eof => break,
                _ => {},
            }
        }
        Ok(out)
    }

    fn element_mut(&mut self, slot: Slot) -> Option<&mut Element> {
        match slot {
            Slot::NonVisual => self.non_visual.as_mut(),
            Slot::Properties(paragraph, run) => self
                .paragraphs
                .get_mut(paragraph)?
                .get_mut(run)?
                .properties
                .as_mut(),
        }
    }
}

#[derive(Debug, Clone, Copy, PartialEq, Eq)]
enum Slot {
    NonVisual,
    Properties(usize, usize),
}

/// Whether shape markup names a click action anywhere (`hlinkClick`); a
/// shape without one has no click to read.
#[must_use]
pub fn mentions_click(xml: &[u8]) -> bool {
    const NEEDLE: &[u8] = b"hlinkClick";
    xml.windows(NEEDLE.len()).any(|window| window == NEEDLE)
}

#[cfg(test)]
mod tests {
    use super::*;

    const SHAPE: &str = concat!(
        r#"<p:sp xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" "#,
        r#"xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" "#,
        r#"xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">"#,
        r#"<p:nvSpPr><p:cNvPr id="2" name="Box"><a:hlinkClick r:id="rId4" tooltip="Go"/></p:cNvPr>"#,
        r#"<p:cNvSpPr/><p:nvPr/></p:nvSpPr><p:spPr/>"#,
        r#"<p:txBody><a:bodyPr/><a:p><a:r><a:rPr lang="en-US"><a:latin typeface="X"/><a:rtl val="0"/></a:rPr><a:t>a</a:t></a:r>"#,
        r#"<a:br/><a:r><a:t>b</a:t></a:r></a:p></p:txBody></p:sp>"#
    );

    #[test]
    fn scan_finds_click_slots_in_schema_order() {
        let links = ShapeLinks::scan(SHAPE.as_bytes()).unwrap();
        let click = links.shape_click.clone().unwrap();
        assert_eq!(click.relationship_id.as_deref(), Some("rId4"));
        assert_eq!(click.tooltip(), Some("Go"));
        let non_visual = links.non_visual.clone().unwrap();
        assert_eq!(non_visual.clicks.len(), 1);
        assert_eq!(
            &SHAPE[non_visual.clicks[0].clone()],
            r#"<a:hlinkClick r:id="rId4" tooltip="Go"/>"#
        );
        assert_eq!(links.paragraphs.len(), 1);
        let runs = &links.paragraphs[0];
        assert_eq!(runs.len(), 3);
        assert!(runs[0].text && !runs[1].text && runs[2].text);
        let properties = runs[0].properties.clone().unwrap();
        assert_eq!(
            &SHAPE[properties.insertion().unwrap()..properties.insertion().unwrap() + 6],
            "<a:rtl"
        );
        assert!(runs[2].properties.is_none());
        assert_eq!(links.drawing_prefix.as_deref(), Some(&b"a"[..]));
    }

    #[test]
    fn a_removal_is_refused_only_for_a_click_either_reading_could_address() {
        const ENCODED: &str = "http://schemas.openxmlformats.org/drawingml/2&#48;06/main";
        let shape = |rest: &str, hidden: &str| {
            SHAPE
                .replace(r#"<a:hlinkClick r:id="rId4" tooltip="Go"/>"#, "")
                .replace(
                    r#"<a:p><a:r><a:rPr lang="en-US"><a:latin typeface="X"/><a:rtl val="0"/></a:rPr><a:t>a</a:t></a:r><a:br/><a:r><a:t>b</a:t></a:r></a:p>"#,
                    &format!(
                        r#"<a:p><g:r xmlns:g="{ENCODED}"><a:rPr lang="en-US">{hidden}</a:rPr><a:t>Hidden</a:t></g:r><a:r><a:rPr lang="en-US"></a:rPr><a:t>One</a:t></a:r>{rest}</a:p>"#
                    ),
                )
        };
        let refused = |xml: &str| {
            let run = ShapeLinks::scan_for_edit(xml.as_bytes(), Some((0, 0)), true);
            let text = ShapeLinks::scan_for_text_run_edit(xml.as_bytes(), 0, 0, true);
            assert_eq!(run.is_err(), text.is_err(), "{xml}");
            matches!(run, Err(Error::Refused(_)))
        };
        let click = r#"<a:hlinkClick action="ppaction://noaction" tooltip="old"></a:hlinkClick>"#;
        // Text, a comment, a vendor element and a click on a later run
        // place no click either reading addresses at the first run.
        for rest in [
            r#"<a:r><a:rPr lang="en-US"></a:rPr><a:t>hlinkClick</a:t></a:r>"#.to_owned(),
            r#"<!--hlinkClick--><a:r><a:rPr lang="en-US"></a:rPr><a:t>Two</a:t></a:r>"#.to_owned(),
            r#"<a:r><a:rPr lang="en-US"><a:extLst><a:ext uri="urn:ext"><v:hlinkClick xmlns:v="urn:vendor"/></a:ext></a:extLst></a:rPr><a:t>Other</a:t></a:r>"#.to_owned(),
            format!(r#"<a:r><a:rPr lang="en-US">{click}</a:rPr><a:t>Other</a:t></a:r>"#),
        ] {
            assert!(!refused(&shape(&rest, "")), "{rest}");
        }
        // A click on the run a decoding reader addresses is one the removal
        // would miss.
        assert!(refused(&shape("", click)));
        assert!(refused(&shape("", &click.replace("a:", "g:"))));
        // A shape-wide removal reaches every click.
        let later = shape(
            &format!(r#"<a:r><a:rPr lang="en-US">{click}</a:rPr><a:t>Other</a:t></a:r>"#),
            "",
        );
        assert!(ShapeLinks::scan_for_edit(later.as_bytes(), None, true).is_err());
    }

    #[test]
    fn an_edit_refuses_link_owners_bound_only_through_a_reference() {
        const ENCODED: &str = "http://schemas.openxmlformats.org/drawingml/2006/mai&#x6e;";
        let shape = |paragraphs: &str| {
            SHAPE.replace(
                r#"<a:p><a:r><a:rPr lang="en-US"><a:latin typeface="X"/><a:rtl val="0"/></a:rPr><a:t>a</a:t></a:r><a:br/><a:r><a:t>b</a:t></a:r></a:p>"#,
                paragraphs,
            )
        };
        let refused = |xml: &str, target| {
            matches!(
                ShapeLinks::scan_for_edit(xml.as_bytes(), target, false),
                Err(Error::Refused(_))
            )
        };
        // A property block the scan cannot see would be repeated by a new one.
        let properties = shape(&format!(
            r#"<a:p><a:r><g:rPr xmlns:g="{ENCODED}" lang="fr-CA"/><a:t>a</a:t></a:r></a:p>"#
        ));
        assert!(refused(&properties, Some((0, 0))));
        assert!(refused(&properties, None));
        // A paragraph or run before the target shifts it for a decoding
        // reader; one after it does not.
        let paragraph = format!(r#"<g:p xmlns:g="{ENCODED}"><a:r><a:t>x</a:t></a:r></g:p>"#);
        let plain = r#"<a:p><a:r><a:rPr lang="en-US"/><a:t>a</a:t></a:r></a:p>"#;
        assert!(refused(
            &shape(&format!("{paragraph}{plain}")),
            Some((0, 0))
        ));
        let later = shape(&format!("{plain}{paragraph}"));
        assert!(!refused(&later, Some((0, 0))));
        assert!(refused(&later, None));
        let run = format!(r#"<g:r xmlns:g="{ENCODED}"><a:t>x</a:t></g:r>"#);
        let before = shape(&format!(r#"<a:p>{run}<a:r><a:t>a</a:t></a:r></a:p>"#));
        assert!(refused(&before, Some((0, 0))));
        let after = shape(&format!(r#"<a:p><a:r><a:t>a</a:t></a:r>{run}</a:p>"#));
        assert!(!refused(&after, Some((0, 0))));
        // A foreign namespace is no owner, and reads ignore the bindings.
        let foreign = shape(
            r#"<a:p><a:r><g:rPr xmlns:g="urn:non-drawing" lang="fr-CA"/><a:t>a</a:t></a:r></a:p>"#,
        );
        assert!(!refused(&foreign, Some((0, 0))));
        assert!(ShapeLinks::scan(properties.as_bytes()).is_ok());
    }

    #[test]
    fn an_edit_admits_decoded_elements_that_place_no_competing_link() {
        const ENCODED: &str = "http://schemas.openxmlformats.org/drawingml/2006/mai&#x6e;";
        let refused = |xml: &str, target| {
            matches!(
                ShapeLinks::scan_for_edit(xml.as_bytes(), target, false),
                Err(Error::Refused(_))
            )
        };
        let decoded = |local: &str| format!(r#"<g:{local} xmlns:g="{ENCODED}"/>"#);
        // The geometry's and the body properties' extension lists hold no
        // link, and a run's ordering landmarks follow the click it gets.
        let geometry = SHAPE.replace(
            "<p:spPr/>",
            &format!("<p:spPr>{}</p:spPr>", decoded("extLst")),
        );
        let body = SHAPE.replace(
            "<a:bodyPr/>",
            &format!("<a:bodyPr>{}</a:bodyPr>", decoded("extLst")),
        );
        for xml in [&geometry, &body] {
            assert!(!refused(xml, Some((0, 0))));
            assert!(!refused(xml, None));
        }
        for landmark in ["extLst", "rtl", "hlinkMouseOver"] {
            let xml = SHAPE.replace(r#"<a:rtl val="0"/>"#, &decoded(landmark));
            assert!(!refused(&xml, Some((0, 0))), "{landmark}");
            let links = ShapeLinks::scan_for_edit(xml.as_bytes(), Some((0, 0)), false).unwrap();
            let properties = links.paragraphs[0][0].properties.clone().unwrap();
            let at = properties.insertion().unwrap();
            assert!(xml[at..].starts_with("<g:"), "{landmark}");
        }
        // A decoded click in the run's properties competes with the new one.
        let click = SHAPE.replace(r#"<a:rtl val="0"/>"#, &decoded("hlinkClick"));
        assert!(refused(&click, Some((0, 0))));
        assert!(refused(&click, None));
        // A click in the non-visual properties belongs to the shape: a run's
        // link is placed as before.
        let shape_click = SHAPE.replace(
            r#"<a:hlinkClick r:id="rId4" tooltip="Go"/>"#,
            &decoded("hlinkClick"),
        );
        assert!(!refused(&shape_click, Some((0, 0))));
        assert!(refused(&shape_click, None));
        // A shape-wide link writes text runs only: a decoded line break does
        // not hide one, while it still shifts a later run.
        let line_break = SHAPE.replace("<a:br/>", &decoded("br"));
        assert!(!refused(&line_break, None));
        assert!(refused(&line_break, Some((0, 1))));
        assert!(!refused(&line_break, Some((0, 0))));
        let text = SHAPE.replace(
            "<a:br/>",
            &format!(r#"<g:r xmlns:g="{ENCODED}"><g:t>x</g:t></g:r>"#),
        );
        assert!(refused(&text, None));
        // A hidden paragraph places links only through the text runs it
        // holds, in either namespace; an empty one still shifts later ones.
        let empty = SHAPE.replace(
            "<a:bodyPr/>",
            &format!(r#"<a:bodyPr/><g:p xmlns:g="{ENCODED}"><g:endParaRPr lang="en-US"/></g:p>"#),
        );
        assert!(!refused(&empty, None));
        // A reader that sees the empty paragraph finds no run at the first
        // paragraph's address, but finds the first listed paragraph's runs
        // at the second's.
        assert!(!refused(&empty, Some((0, 0))));
        let two = empty.replace(
            "</a:p></p:txBody>",
            "</a:p><a:p><a:r><a:t>c</a:t></a:r></a:p></p:txBody>",
        );
        assert!(!refused(&two, Some((0, 0))));
        assert!(refused(&two, Some((1, 0))));
        for run in [
            "<a:r><a:t>x</a:t></a:r>".to_owned(),
            format!(r#"<g:r xmlns:g="{ENCODED}"><g:t>x</g:t></g:r>"#),
        ] {
            let holding = SHAPE.replace(
                "<a:bodyPr/>",
                &format!(r#"<a:bodyPr/><g:p xmlns:g="{ENCODED}">{run}</g:p>"#),
            );
            assert!(refused(&holding, None), "{run}");
        }
    }

    #[test]
    fn a_run_link_refuses_a_run_a_decoding_reader_finds_at_its_address() {
        const ENCODED: &str = "http://schemas.openxmlformats.org/drawingml/2006/ma&#x69;n";
        // An empty hidden paragraph moves the listed paragraph holding only
        // an encoded run to the address of the next listed paragraph.
        let xml = SHAPE.replace(
            "<a:bodyPr/>",
            &format!(
                r#"<a:bodyPr/><g:p xmlns:g="{ENCODED}"><g:endParaRPr/></g:p><a:p><g:r xmlns:g="{ENCODED}"><g:t>Competitor</g:t></g:r></a:p>"#
            ),
        );
        let refused = |result: Result<()>| matches!(result, Err(Error::Refused(_)));
        let links = ShapeLinks::scan_with(xml.as_bytes(), true).unwrap();
        assert_eq!(links.paragraphs.len(), 2);
        assert!(refused(
            ShapeLinks::scan_for_text_run_edit(xml.as_bytes(), 1, 0, false).map(drop)
        ));
        assert!(refused(
            ShapeLinks::scan_for_edit(xml.as_bytes(), Some((1, 0)), false).map(drop)
        ));
        // A run the decoding reader finds nowhere competes with nothing.
        let past = SHAPE.replace(
            "<a:bodyPr/>",
            &format!(r#"<a:bodyPr/><g:p xmlns:g="{ENCODED}"><g:endParaRPr/></g:p>"#),
        );
        assert!(ShapeLinks::scan_for_text_run_edit(past.as_bytes(), 0, 0, false).is_ok());
    }

    #[test]
    fn a_run_link_past_the_last_paragraph_is_checked_in_constant_time() {
        const ENCODED: &str = "http://schemas.openxmlformats.org/drawingml/2006/ma&#x69;n";
        let xml = SHAPE.replace(
            "<a:bodyPr/>",
            &format!(r#"<a:bodyPr/><g:p xmlns:g="{ENCODED}"><g:endParaRPr/></g:p>"#),
        );
        let started = std::time::Instant::now();
        for target in [(usize::MAX, 0), (usize::MAX, usize::MAX), (0, usize::MAX)] {
            assert!(ShapeLinks::scan_for_edit(xml.as_bytes(), Some(target), false).is_ok());
        }
        assert!(ShapeLinks::scan_for_text_run_edit(xml.as_bytes(), usize::MAX, 0, false).is_err());
        assert!(started.elapsed() < std::time::Duration::from_secs(5));
    }

    #[test]
    fn resolve_maps_relationships_and_actions() {
        let click = Click {
            relationship_id: Some("rId1".into()),
            action: Some("ppaction://hlinksldjump".into()),
            tooltip: None,
        };
        let link = Link::resolve(
            &click,
            |_| Ok(Some((false, "/ppt/slides/slide2.xml".into()))),
            |_| Ok(Some(Position::new(1))),
        )
        .unwrap()
        .unwrap();
        assert_eq!(link.target, Target::Slide(Position::new(1)));
        let action = Click {
            relationship_id: None,
            action: Some("ppaction://hlinkshowjump?jump=nextslide".into()),
            tooltip: Some("Next".into()),
        };
        let link = Link::resolve(&action, |_| unreachable!(), |_| unreachable!())
            .unwrap()
            .unwrap();
        assert_eq!(
            link.target,
            Target::Action("ppaction://hlinkshowjump?jump=nextslide".into())
        );
        assert_eq!(link.tooltip.as_deref(), Some("Next"));
    }
}
