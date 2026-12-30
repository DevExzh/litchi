//! Independently retained shape scenes.
//!
//! A [`Scene`] owns the processed XML and its index behind one shared allocation.
//! Its [`Handle`]s outlive the reader and do not retain a presentation or package.
//! Lookup uses exact, case-sensitive producer names or checked positions; missing
//! selections are `None` and duplicate names are typed errors.
//!
//! ```
//! use litchi_pptx::shape::owned::Scene;
//! let xml = br#"<p:spTree xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main">
//!   <p:sp><p:nvSpPr><p:cNvPr id="2" name="Title"/></p:nvSpPr></p:sp>
//! </p:spTree>"#;
//! let scene = Scene::read(xml.to_vec(), litchi_pptx::shape::Limits::DEFAULT)?;
//! let title = scene.shape("Title")?.expect("title");
//! drop(scene);
//! assert_eq!(title.view().name(), Some("Title"));
//! assert_eq!(title.position().get(), 0);
//! # Ok::<(), Box<dyn std::error::Error>>(())
//! ```

use super::model::{Common, Record};
use super::{Limits, Shape};
use crate::leniency::ToleranceReport;
use litchi_core::Position;
use litchi_ooxml_common::xml::attributes::BytesStartExt as _;
use quick_xml::name::NamespaceResolver;
use std::collections::BTreeMap;
use std::sync::{Arc, OnceLock};
use std::{borrow::Cow, fmt, iter::FusedIterator};

/// Semantic name or zero-based pre-order position within a scene.
#[derive(Clone, PartialEq, Eq)]
pub enum Selector<'a> {
    /// Exact, case-sensitive producer name.
    Name(Cow<'a, str>),
    /// Checked positional vocabulary shared with other format owners.
    Position(Position),
}
impl<'a> From<&'a str> for Selector<'a> {
    fn from(value: &'a str) -> Self {
        Self::Name(Cow::Borrowed(value))
    }
}
impl From<String> for Selector<'_> {
    fn from(value: String) -> Self {
        Self::Name(Cow::Owned(value))
    }
}
impl From<Position> for Selector<'_> {
    fn from(value: Position) -> Self {
        Self::Position(value)
    }
}
impl From<usize> for Selector<'_> {
    fn from(value: usize) -> Self {
        Self::Position(Position::new(value))
    }
}
impl fmt::Debug for Selector<'_> {
    fn fmt(&self, f: &mut fmt::Formatter<'_>) -> fmt::Result {
        match self {
            Self::Name(_) => f.write_str("Name(..)"),
            Self::Position(position) => f.debug_tuple("Position").field(position).finish(),
        }
    }
}

/// Whether `value`, a namespace binding as spelled, holds a character
/// reference and decodes to a DrawingML namespace. A value that does not
/// decode answers `true`.
fn decodes_to_drawing(value: &[u8]) -> bool {
    if memchr::memchr(b'&', value).is_none() {
        return false;
    }
    let Ok(decoded) = litchi_opc::xml_namespace::decoded_uri(
        value,
        quick_xml::Reader::from_reader(value).decoder(),
    ) else {
        return true;
    };
    let decoded = decoded.as_bytes();
    decoded == b"http://schemas.openxmlformats.org/drawingml/2006/main"
        || decoded == b"http://purl.oclc.org/ooxml/drawingml/main"
}

/// Whether an element named one of `names` in the text structure of a
/// text body of the self-contained shape `xml` is bound to DrawingML only
/// through a binding spelled with a character reference. The text
/// structure is the body's paragraphs, their property blocks and runs, and
/// the runs' property blocks, each bound to DrawingML as spelled or
/// through such a reference; markup inside an extension or another
/// element is not part of it. Markup that does not parse answers `true`.
/// Whether `xml` may hold a namespace declaration whose value is spelled
/// with a reference: a value after `xmlns` that holds `&`. Text that merely
/// resembles a declaration also counts, which only costs the full check.
fn declares_through_references(xml: &[u8]) -> bool {
    memchr::memmem::find_iter(xml, b"xmlns").any(|at| {
        let rest = &xml[at + b"xmlns".len()..];
        let Some(equals) = memchr::memchr(b'=', rest) else {
            return false;
        };
        let value = rest[equals + 1..].trim_ascii_start();
        let Some((&quote, value)) = value.split_first() else {
            return false;
        };
        if quote != b'"' && quote != b'\'' {
            return true;
        }
        memchr::memchr(quote, value)
            .map_or(value, |end| &value[..end])
            .contains(&b'&')
    })
}

fn decoded_text_elements(xml: &[u8], names: &[&[u8]]) -> bool {
    use quick_xml::events::Event;
    use quick_xml::name::{Namespace, ResolveResult};
    const DRAWING: [&[u8]; 2] = [
        b"http://schemas.openxmlformats.org/drawingml/2006/main",
        b"http://purl.oclc.org/ooxml/drawingml/main",
    ];
    /// Whether `local` is a text-structure element under `path`, the
    /// structural elements between the body and it.
    fn structural(path: &[Vec<u8>], local: &[u8]) -> bool {
        match path {
            [] => local == b"p",
            [p] if p == b"p" => matches!(local, b"pPr" | b"r" | b"br" | b"fld" | b"endParaRPr"),
            [p, run] if p == b"p" && matches!(run.as_slice(), b"r" | b"br" | b"fld") => {
                local == b"rPr"
            },
            _ => false,
        }
    }
    if memchr::memchr(b'&', xml).is_none() {
        return false;
    }
    let mut reader = quick_xml::NsReader::from_reader(xml);
    // Inside a text body: for each open element below the body, its local
    // name when it is part of the text structure.
    let mut body: Option<Vec<Option<Vec<u8>>>> = None;
    loop {
        let Ok((namespace, event)) = reader.read_resolved_event() else {
            return true;
        };
        let (element, opens) = match &event {
            Event::Start(element) => (element, true),
            Event::Empty(element) => (element, false),
            Event::End(_) => {
                if let Some(stack) = &mut body {
                    if stack.pop().is_none() {
                        body = None;
                    }
                }
                continue;
            },
            Event::Eof => return false,
            _ => continue,
        };
        let local = element.local_name().as_ref().to_vec();
        let Some(stack) = &mut body else {
            if opens && local == b"txBody" {
                body = Some(Vec::new());
            }
            continue;
        };
        let path: Option<Vec<Vec<u8>>> = stack.iter().cloned().collect();
        let (drawing, decoded) = match &namespace {
            ResolveResult::Bound(Namespace(value)) => {
                (DRAWING.contains(value), decodes_to_drawing(value))
            },
            _ => (false, false),
        };
        let part =
            path.as_deref().is_some_and(|path| structural(path, &local)) && (drawing || decoded);
        if part && decoded && names.contains(&local.as_slice()) {
            return true;
        }
        if opens {
            stack.push(part.then_some(local));
        }
    }
}

/// `xml` with every namespace declaration that holds a character
/// reference and decodes to DrawingML or PresentationML spelled plainly.
fn plain_markup_declarations(xml: &[u8]) -> crate::Result<Vec<u8>> {
    use quick_xml::events::Event;
    const MARKUP: [&str; 4] = [
        "http://schemas.openxmlformats.org/drawingml/2006/main",
        "http://purl.oclc.org/ooxml/drawingml/main",
        "http://schemas.openxmlformats.org/presentationml/2006/main",
        "http://purl.oclc.org/ooxml/presentationml/main",
    ];
    if memchr::memchr(b'&', xml).is_none() {
        return Ok(xml.to_vec());
    }
    let mut reader = quick_xml::Reader::from_reader(xml);
    let decoder = reader.decoder();
    let mut out = Vec::with_capacity(xml.len());
    let mut cursor = 0;
    loop {
        let start = usize::try_from(reader.buffer_position())
            .map_err(|_| crate::Error::Invalid("shape XML is too long".into()))?;
        let event = reader
            .read_event()
            .map_err(|error| crate::Error::Xml(error.to_string()))?;
        let end = usize::try_from(reader.buffer_position())
            .map_err(|_| crate::Error::Invalid("shape XML is too long".into()))?;
        let (tag, empty) = match &event {
            Event::Start(tag) => (tag, false),
            Event::Empty(tag) => (tag, true),
            Event::Eof => break,
            _ => continue,
        };
        let raw = &xml[start..end];
        if memchr::memchr(b'&', raw).is_none() {
            continue;
        }
        let mut rebuilt = b"<".to_vec();
        rebuilt.extend_from_slice(tag.name().as_ref());
        let mut changed = false;
        for attribute in tag.checked_attributes() {
            let attribute = attribute.map_err(|error| crate::Error::Xml(error.to_string()))?;
            let key = attribute.key.as_ref();
            let mut value = attribute.value.as_ref().to_vec();
            if (key == b"xmlns" || key.starts_with(b"xmlns:")) && value.contains(&b'&') {
                let decoded = litchi_opc::xml_namespace::decoded_uri(&value, decoder)
                    .map_err(|error| crate::Error::Xml(error.to_string()))?;
                if MARKUP.contains(&decoded.as_ref()) {
                    value = decoded.as_bytes().to_vec();
                    changed = true;
                }
            }
            let quote = if value.contains(&b'"') { b'\'' } else { b'"' };
            rebuilt.push(b' ');
            rebuilt.extend_from_slice(key);
            rebuilt.push(b'=');
            rebuilt.push(quote);
            rebuilt.extend_from_slice(&value);
            rebuilt.push(quote);
        }
        if changed {
            rebuilt.extend_from_slice(if empty { b"/>" } else { b">" });
            out.extend_from_slice(&xml[cursor..start]);
            out.extend_from_slice(&rebuilt);
            cursor = end;
        }
    }
    out.extend_from_slice(&xml[cursor..]);
    Ok(out)
}

/// Content-free scene selection error.
#[derive(Debug, Clone, Copy, PartialEq, Eq, thiserror::Error)]
#[non_exhaustive]
pub enum Error {
    /// More than one shape has the requested exact name.
    #[error("shape name is ambiguous ({matches} matches)")]
    Ambiguous { matches: usize },
}

/// A cheap shared snapshot of one parsed shape tree.
///
/// Cloning retains the same immutable index. The original allocation is retained
/// when markup compatibility leaves it unchanged or hides zoom frames.
/// This value has no live source owner or cache.
#[derive(Clone)]
pub struct Scene {
    data: Arc<Data>,
}
struct Data {
    _reservation: Option<Arc<litchi_core::Reservation>>,
    _scene_reservation: Option<Arc<litchi_core::Reservation>>,
    xml: Xml,
    source_math: Option<bool>,
    zooms: Option<Box<Zooms>>,
    records: Vec<Record>,
    strings: String,
    limits: Limits,
    tolerance: ToleranceReport,
    table_scope: OnceLock<NamespaceResolver>,
    /// How the slide plays its media pictures, read at the first request.
    playback: OnceLock<BTreeMap<u32, crate::opened::MediaPlayback>>,
}
// Keep the shared source only on slides with zoom markup. A query for
// other drawings does not need to parse any unselected choice.
struct Zooms {
    source: Xml,
    frames: OnceLock<Box<[super::zoom::frame::Located]>>,
}

enum Xml {
    Source(litchi_opc::PartData),
    Input(Arc<Vec<u8>>),
    Processed(Vec<u8>),
}
impl Xml {
    fn bytes(&self) -> &[u8] {
        match self {
            Self::Source(data) => data.as_bytes(),
            Self::Input(bytes) => bytes,
            Self::Processed(bytes) => bytes,
        }
    }
}
fn equation_markup(xml: &[u8]) -> bool {
    use quick_xml::events::Event;
    if memchr::memmem::find(xml, b"oMath").is_none()
        && memchr::memmem::find(xml, b"oleObj").is_none()
    {
        return false;
    }
    let mut reader = quick_xml::Reader::from_reader(xml);
    loop {
        match reader.read_event() {
            Ok(Event::Start(tag) | Event::Empty(tag)) => match tag.local_name().as_ref() {
                b"oMath" | b"oMathPara" => return true,
                b"oleObj"
                    if tag.checked_attributes().flatten().any(|a| {
                        a.key.as_ref() == b"progId"
                            && std::str::from_utf8(&a.value)
                                .is_ok_and(super::math::is_equation_prog_id)
                    }) =>
                {
                    return true;
                },
                _ => {},
            },
            Ok(Event::Eof) | Err(_) => return false,
            _ => {},
        }
    }
}

impl Scene {
    /// Whether the original XML contains markers of Office Math or an OLE
    /// equation, even if this scene displays only the fallback picture.
    /// This is a presence hint and does not decode or validate equations.
    #[must_use]
    pub fn has_equation_markup(&self) -> bool {
        self.data
            .source_math
            .unwrap_or_else(|| equation_markup(self.data.xml.bytes()))
    }

    /// How the slide plays the audio or video picture with the identifier
    /// `shape`. The timing tree is read once for all pictures of the scene;
    /// one this crate cannot edit counts as none.
    #[must_use]
    pub fn media_playback(&self, shape: u32) -> crate::opened::MediaPlayback {
        let read = || crate::opened::MediaPlayback::read_slide(self.data.xml.bytes());
        let slide = self.data.playback.get_or_init(read);
        slide.get(&shape).copied().unwrap_or_default()
    }

    /// Index owned XML with caller-selected finite limits.
    ///
    /// # Errors
    /// Returns the same parse and limit failures as [`super::Scene::read`].
    pub fn read(xml: impl Into<Arc<Vec<u8>>>, limits: Limits) -> crate::Result<Self> {
        let input = xml.into();
        let parsed = super::Scene::read(input.as_slice(), limits)?;
        Self::from_parsed(parsed, Arc::clone(&input))
    }
    pub(crate) fn from_parsed(
        parsed: super::Scene<'_>,
        input: Arc<Vec<u8>>,
    ) -> crate::Result<Self> {
        Self::retain(parsed, Xml::Input(input), None)
    }
    pub(crate) fn from_source(
        parsed: super::Scene<'_>,
        input: litchi_opc::PartData,
    ) -> crate::Result<Self> {
        Self::retain(parsed, Xml::Source(input), None)
    }
    pub(crate) fn from_reserved(
        parsed: super::Scene<'_>,
        input: Arc<Vec<u8>>,
        reservation: Arc<litchi_core::Reservation>,
    ) -> crate::Result<Self> {
        Self::retain(parsed, Xml::Input(input), Some(reservation))
    }
    fn retain(
        parsed: super::Scene<'_>,
        input: Xml,
        reservation: Option<Arc<litchi_core::Reservation>>,
    ) -> crate::Result<Self> {
        let (xml, records, strings, limits, tolerance) = parsed.into_parts();
        let processed = match xml {
            Cow::Owned(xml) => Some(xml),
            Cow::Borrowed(bytes) if std::ptr::eq(bytes, input.bytes()) => None,
            Cow::Borrowed(bytes) => {
                let mut copied = Vec::new();
                copied.try_reserve_exact(bytes.len()).map_err(|source| {
                    crate::Error::Allocation {
                        resource: "owned shape scene XML",
                        source,
                    }
                })?;
                copied.extend_from_slice(bytes);
                Some(copied)
            },
        };
        // Compatibility processing replaces Office Math with its fallback.
        // Remember just the presence flag before discarding the source XML.
        let source_math = processed.as_ref().map(|_| equation_markup(input.bytes()));
        let mut zooms = None;
        let xml = if let Some(processed) = processed {
            if memchr::memmem::find(input.bytes(), b"Zm").is_some()
                || memchr::memmem::find(input.bytes(), b"model3d").is_some()
            {
                zooms = Some(Box::new(Zooms {
                    source: input,
                    frames: OnceLock::new(),
                }));
            }
            Xml::Processed(processed)
        } else {
            input
        };
        Ok(Self {
            data: Arc::new(Data {
                _reservation: reservation,
                _scene_reservation: None,
                xml,
                source_math,
                zooms,
                records,
                strings,
                limits,
                tolerance,
                table_scope: OnceLock::new(),
                playback: OnceLock::new(),
            }),
        })
    }
    /// Attach a read-admission charge before a newly built scene is shared.
    pub(crate) fn with_scene_reservation(
        mut self,
        reservation: Arc<litchi_core::Reservation>,
    ) -> crate::Result<Self> {
        let data = Arc::get_mut(&mut self.data).ok_or_else(|| {
            crate::Error::Invalid("scene admission requires an unpublished owner".into())
        })?;
        data._scene_reservation = Some(reservation);
        Ok(self)
    }

    pub(crate) fn retained_bytes(&self) -> usize {
        let xml = match &self.data.xml {
            Xml::Input(bytes) => bytes.capacity(),
            Xml::Source(data) => data.as_bytes().len(),
            Xml::Processed(bytes) => bytes.capacity(),
        };
        size_of::<Data>()
            .saturating_add(xml)
            .saturating_add(
                self.data
                    .records
                    .capacity()
                    .saturating_mul(size_of::<Record>()),
            )
            .saturating_add(self.data.zooms.as_ref().map_or(0, |z| {
                z.source.bytes().len().saturating_add(size_of::<Zooms>())
            }))
            .saturating_add(self.data.strings.capacity())
            .saturating_add(self.data.tolerance.heap_bytes())
    }
    /// Release the unused capacity of the scene's records and retained text
    /// when no other handle shares the scene, so its retained weight
    /// follows what it holds. Returns whether the scene was trimmed.
    pub(crate) fn trim_capacity(&mut self) -> bool {
        let Some(data) = Arc::get_mut(&mut self.data) else {
            return false;
        };
        data.records.shrink_to_fit();
        data.strings.shrink_to_fit();
        true
    }
    pub(crate) fn is_unshared(&self) -> bool {
        Arc::strong_count(&self.data) == 1
    }
    pub(crate) fn ptr_eq(left: &Self, right: &Self) -> bool {
        Arc::ptr_eq(&left.data, &right.data)
    }
    /// Number of shapes in depth-first pre-order.
    #[must_use]
    pub fn len(&self) -> usize {
        self.data.records.len()
    }
    /// Whether the tree contains no shapes.
    #[must_use]
    pub fn is_empty(&self) -> bool {
        self.data.records.is_empty()
    }
    /// Limits used when constructing the immutable scene.
    #[must_use]
    pub fn limits(&self) -> Limits {
        self.data.limits
    }
    /// Whether markup compatibility changed the owner bytes.
    #[must_use]
    pub fn is_rewritten(&self) -> bool {
        matches!(self.data.xml, Xml::Processed(_))
    }
    /// Explicit tolerance report from the existing leaf reader.
    #[must_use]
    pub fn tolerance_report(&self) -> &ToleranceReport {
        &self.data.tolerance
    }
    /// Select a shape by exact producer name or pre-order position.
    /// Missing names and positions, including `usize::MAX`, return `None`.
    ///
    /// # Errors
    /// Returns [`Error::Ambiguous`] when multiple shapes have the requested name.
    pub fn shape<'a>(&self, selector: impl Into<Selector<'a>>) -> Result<Option<Handle>, Error> {
        let position = match selector.into() {
            Selector::Position(position) => {
                let index = position.get();
                (index < self.len()).then_some(index)
            },
            Selector::Name(name) => {
                let mut found = None;
                let mut matches = 0;
                for (position, record) in self.data.records.iter().enumerate() {
                    if record.name.and_then(|span| span.get(&self.data.strings))
                        == Some(name.as_ref())
                    {
                        found = Some(position);
                        matches += 1;
                    }
                }
                if matches > 1 {
                    return Err(Error::Ambiguous { matches });
                }
                found
            },
        };
        Ok(position.map(|index| self.handle(index)))
    }
    fn handle(&self, index: usize) -> Handle {
        Handle {
            scene: self.clone(),
            index,
        }
    }
    /// Iterate all shapes in depth-first pre-order; the iterator owns its scene.
    #[must_use]
    pub fn iter(&self) -> Handles {
        Handles {
            scene: self.clone(),
            cursor: 0,
            end: self.len(),
            parent: None,
            preorder: true,
        }
    }
    /// Borrow every shape's typed leaf view in depth-first pre-order, as
    /// [`Handle::view`] would for each item of [`Self::iter`], without
    /// retaining the scene per shape.
    ///
    /// ```
    /// use litchi_pptx::shape::owned::Scene;
    ///
    /// let xml = br#"<p:spTree xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main"><p:sp><p:nvSpPr><p:cNvPr id="2" name="Title"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr><p:spPr/></p:sp></p:spTree>"#;
    /// let scene = Scene::read(xml.to_vec(), litchi_pptx::shape::Limits::DEFAULT)?;
    /// assert_eq!(scene.views().count(), scene.iter().count());
    /// # Ok::<(), litchi_pptx::Error>(())
    /// ```
    pub fn views(&self) -> impl ExactSizeIterator<Item = Shape<'_>> + '_ {
        let data = &*self.data;
        (0..data.records.len()).map(move |index| {
            Shape::from_common(Common {
                xml: data.xml.bytes(),
                records: &data.records,
                strings: &data.strings,
                limits: data.limits,
                record: &data.records[index],
                index,
            })
        })
    }
    /// Iterate only direct children of the owner shape tree.
    #[must_use]
    pub fn roots(&self) -> Handles {
        Handles {
            preorder: false,
            ..self.iter()
        }
    }
}
impl fmt::Debug for Scene {
    fn fmt(&self, f: &mut fmt::Formatter<'_>) -> fmt::Result {
        f.debug_struct("Scene")
            .field("shapes", &self.len())
            .field("rewritten", &self.is_rewritten())
            .finish_non_exhaustive()
    }
}

/// A checked position retaining its immutable scene, without an owner borrow.
#[derive(Clone)]
pub struct Handle {
    scene: Scene,
    index: usize,
}
impl Handle {
    /// The PowerPoint zoom represented by this fallback picture or group.
    #[must_use]
    pub fn zoom(&self) -> Option<&super::zoom::Frame> {
        let (frame, model) = self.compatibility_frame()?;
        model.is_none().then_some(frame)
    }

    /// PowerPoint frame and model metadata of a fallback picture. No media is read.
    #[must_use]
    pub fn model3d(&self) -> Option<(&super::zoom::Frame, &crate::model3d::Frame)> {
        let (frame, model) = self.compatibility_frame()?;
        Some((frame, model.as_ref()?))
    }

    /// Whether a replay of the model's geometry reproduces its scene markup.
    /// Unrecognized or extended scenes need a warning on export.
    #[must_use]
    pub fn model3d_scene_matches(&self, fit: crate::model3d::Fit) -> bool {
        let Some((frame, m)) = self.model3d() else {
            return false;
        };
        let Some(source) = self.scene.data.zooms.as_ref() else {
            return false;
        };
        let xml = source.source.bytes();
        let [Some(x), Some(y), Some(z)] = m.rotation else {
            return false;
        };
        let (transform, lighting) = fit.scene(
            [x, y, z],
            m.viewport
                .unwrap_or_else(|| frame.bounds[2].min(frame.bounds[3])),
        );
        xml.get(m.transform.clone()) == Some(transform.as_bytes())
            && xml.get(m.lighting.clone()) == Some(lighting.as_bytes())
    }

    fn compatibility_frame(&self) -> Option<&super::zoom::frame::Located> {
        let source = self.scene.data.zooms.as_ref()?;
        let id = self.view().id()?;
        let frames = source
            .frames
            .get_or_init(|| super::zoom::frame::list(source.source.bytes()));
        frames.get(frames.binary_search_by_key(&id, |f| f.0.id).ok()?)
    }

    /// Zero-based depth-first pre-order position in the owning scene.
    #[must_use]
    pub fn position(&self) -> Position {
        Position::new(self.index)
    }
    /// Borrow the existing typed leaf shape view.
    #[must_use]
    pub fn view(&self) -> Shape<'_> {
        Shape::from_common(Common {
            xml: self.scene.data.xml.bytes(),
            records: &self.scene.data.records,
            strings: &self.scene.data.strings,
            limits: self.scene.data.limits,
            record: &self.scene.data.records[self.index],
            index: self.index,
        })
    }

    /// Whether an element inside a text body of this shape whose local name
    /// is one of `names`, such as `p`, `r` or `pPr`, is bound to DrawingML
    /// only through a namespace declaration spelled with a character
    /// reference, such as `&#x69;`. A reader that decodes the reference
    /// sees those elements and lexical navigation does not, so a text value
    /// read through navigation does not cover them. Markup that cannot be
    /// read answers `true`.
    #[must_use]
    pub fn binds_text_through_references(&self, names: &[&[u8]]) -> bool {
        let common = self.view().common();
        // Only a declaration spelled with a reference can bind that way, and
        // most owners hold none: they need no standalone copy of the shape.
        if !declares_through_references(common.xml) {
            return false;
        }
        match common.self_contained_xml() {
            Ok(xml) => decoded_text_elements(&xml, names),
            Err(_) => true,
        }
    }

    /// The text body of this shape as a reader that decodes character
    /// references in namespace declarations reads it: a declaration that
    /// decodes to DrawingML or PresentationML binds its prefix as that
    /// namespace spelled plainly. `None` without a text body.
    ///
    /// # Errors
    ///
    /// Returns an error when the shape's markup cannot be read.
    pub fn decoded_text_body(&self) -> crate::Result<Option<litchi_drawingml::text::body::Body>> {
        let xml = self.view().common().self_contained_xml()?;
        let respelled = plain_markup_declarations(&xml)?;
        let mut tree =
            br#"<p:spTree xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main">"#
                .to_vec();
        tree.extend_from_slice(&respelled);
        tree.extend_from_slice(b"</p:spTree>");
        let scene = Scene::read(tree, self.scene.data.limits)?;
        match scene.views().next() {
            Some(shape) => shape.text_body(),
            None => Ok(None),
        }
    }

    /// All direct drawings inherit the same scope from the one shape tree.
    /// Group members may inherit additional bindings from their ancestors.
    pub(crate) fn table_scope(&self) -> crate::Result<NamespaceResolver> {
        let data = &self.scene.data;
        let record = &data.records[self.index];
        let xml = data.xml.bytes();
        if record.parent.is_some() {
            return crate::table::shape::navigation_scope(
                xml,
                self.view().common().namespace_offset(),
            );
        }
        if let Some(scope) = data.table_scope.get() {
            return Ok(scope.clone());
        }
        let scope =
            crate::table::shape::navigation_scope(xml, data.records[0].span.start() as usize)?;
        Ok(data.table_scope.get_or_init(|| scope).clone())
    }

    /// Borrow the table projection from this graphic-frame shape.
    ///
    /// The projection is indexed against the retained owner XML, so DrawingML
    /// prefixes declared by an ancestor remain resolvable even when the
    /// graphic-frame span itself does not repeat those declarations.
    ///
    /// # Errors
    ///
    /// Returns the table reader's errors when the selected shape does not hold
    /// a readable table or its owner span is invalid.
    pub fn table(&self) -> crate::Result<crate::table::Table<'_>> {
        let owner = self.scene.data.xml.bytes();
        let range = self.scene.data.records[self.index]
            .span
            .range(owner.len())?;
        let xml = owner
            .get(range.clone())
            .ok_or_else(|| crate::Error::Invalid("shape XML span became invalid".into()))?;
        crate::table::Table::from_graphic_frame_with_context(xml, owner, range.start)
    }

    /// The paragraphs and text runs of the cells of the table this
    /// graphic frame holds, as [`crate::table::Table::cell_text_index`]
    /// gives them, from one pass over the frame when it can.
    ///
    /// # Errors
    ///
    /// As [`Self::table`] and [`crate::table::Table::cell_text_index`].
    pub fn cell_text_index(&self) -> crate::Result<crate::table::CellTextIndex> {
        let owner = self.scene.data.xml.bytes();
        let range = self.scene.data.records[self.index]
            .span
            .range(owner.len())?;
        let xml = owner
            .get(range.clone())
            .ok_or_else(|| crate::Error::Invalid("shape XML span became invalid".into()))?;
        if let Some(index) =
            crate::table::shape::scan_frame_cell_text_index(xml, owner, range.start)?
        {
            return Ok(index);
        }
        self.table()?.cell_text_index()
    }

    /// Clone the detached scene retained by this handle.
    ///
    /// The returned scene shares the same immutable allocation and carries no
    /// presentation or package owner. This is useful to adapters that need to
    /// enumerate sibling roots for a derived property such as z-order.
    #[must_use]
    pub fn scene(&self) -> Scene {
        self.scene.clone()
    }
    /// Parent group, or `None` for a root shape.
    #[must_use]
    pub fn parent(&self) -> Option<Self> {
        self.scene.data.records[self.index]
            .parent
            .map(|index| self.scene.handle(index as usize))
    }
    /// Direct child shapes, in source order; empty for non-group shapes.
    #[must_use]
    pub fn children(&self) -> Handles {
        let record = &self.scene.data.records[self.index];
        Handles {
            scene: self.scene.clone(),
            cursor: self.index + 1,
            end: (record.subtree_end as usize).min(self.scene.len()),
            parent: u32::try_from(self.index).ok(),
            preorder: false,
        }
    }
}
impl fmt::Debug for Handle {
    fn fmt(&self, f: &mut fmt::Formatter<'_>) -> fmt::Result {
        f.debug_struct("Handle")
            .field("position", &self.position())
            .finish_non_exhaustive()
    }
}

/// Owning, fused iteration over checked scene positions.
#[derive(Clone)]
pub struct Handles {
    scene: Scene,
    cursor: usize,
    end: usize,
    parent: Option<u32>,
    preorder: bool,
}
impl Iterator for Handles {
    type Item = Handle;
    fn next(&mut self) -> Option<Handle> {
        while self.cursor < self.end {
            let index = self.cursor;
            let record = &self.scene.data.records[index];
            self.cursor = if self.preorder {
                index + 1
            } else {
                (record.subtree_end as usize).max(index + 1)
            };
            if self.preorder || record.parent == self.parent {
                return Some(self.scene.handle(index));
            }
        }
        None
    }
    fn size_hint(&self) -> (usize, Option<usize>) {
        let remaining = self.end.saturating_sub(self.cursor);
        (if self.preorder { remaining } else { 0 }, Some(remaining))
    }
}
impl FusedIterator for Handles {}
impl fmt::Debug for Handles {
    fn fmt(&self, f: &mut fmt::Formatter<'_>) -> fmt::Result {
        f.debug_struct("Handles")
            .field("remaining_upper_bound", &self.size_hint().1)
            .finish_non_exhaustive()
    }
}

/// Explicit access to the physical scene representation.
pub mod raw {
    /// The processed XML against which borrowed shape spans are defined.
    #[must_use]
    pub fn xml(scene: &super::Scene) -> &[u8] {
        scene.data.xml.bytes()
    }
}

#[cfg(test)]
mod tests;
