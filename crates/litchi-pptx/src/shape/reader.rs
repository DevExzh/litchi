//! Bounded, namespace-aware scene indexing.

use std::{borrow::Cow, ops::Range, str};

use litchi_core::xml::ReaderOrigin;
use litchi_ooxml_common::mce::{Capabilities, process_markup_compatibility};
use litchi_ooxml_common::relationships::{
    STRICT_NAMESPACE as STRICT_RELATIONSHIPS, TRANSITIONAL_NAMESPACE as RELATIONSHIPS,
};
use litchi_ooxml_common::xml::{
    DRAWINGML_CHART_NAMESPACE, DRAWINGML_NAMESPACE, STRICT_DRAWINGML_CHART_NAMESPACE,
    STRICT_DRAWINGML_NAMESPACE, decode_xml_reference, unqualified_attribute_value,
};
use quick_xml::{
    XmlVersion,
    events::{BytesStart, Event},
    name::{Namespace, NamespaceResolver, ResolveResult},
    reader::NsReader,
};
use thiserror::Error as ThisError;

use crate::leniency::{MarkupDefect, ShapeDefect, ToleranceReport};
use crate::{Error, Result};

use super::model::{
    Bounds, Common, Kind, PLACEHOLDER_TYPE_EXTENSION_URI, PayloadAttribute, PayloadRecord,
    PlaceholderRecord, PlaceholderTypeExtension, Record, Shape, Shapes, Span, TextSpan,
};
use litchi_ooxml_common::xml::attributes::BytesStartExt as _;

const PML: &[u8] = b"http://schemas.openxmlformats.org/presentationml/2006/main";
const STRICT_PML: &[u8] = b"http://purl.oclc.org/ooxml/presentationml/main";
const DIAGRAM: &[u8] = b"http://schemas.openxmlformats.org/drawingml/2006/diagram";
const STRICT_DIAGRAM: &[u8] = b"http://purl.oclc.org/ooxml/drawingml/diagram";
const P14: &str = "http://schemas.microsoft.com/office/powerpoint/2010/main";
const P15: &str = "http://schemas.microsoft.com/office/powerpoint/2012/main";
const P232: &str = "http://schemas.microsoft.com/office/powerpoint/2023/02/main";

const TABLE: u8 = 1;
const CHART: u8 = 1 << 1;
const DIAGRAM_MARKER: u8 = 1 << 2;
const OLE: u8 = 1 << 3;

/// Primary safe selector for a shape scene.
///
/// Exact semantic names are the convenient entry point. Numeric pre-order
/// positions remain available for source-order and repair workflows.
#[derive(Clone, Copy, PartialEq, Eq, Hash)]
pub enum Key<'a> {
    Name(&'a str),
    Index(usize),
}

impl<'a> From<&'a str> for Key<'a> {
    fn from(value: &'a str) -> Self {
        Self::Name(value)
    }
}

impl From<usize> for Key<'_> {
    fn from(value: usize) -> Self {
        Self::Index(value)
    }
}

/// Typed, non-panicking shape selection failures.
#[derive(Clone, PartialEq, Eq, ThisError)]
#[non_exhaustive]
pub enum LookupError {
    #[error("shape name was not found")]
    NameNotFound { name: String },
    #[error("shape name is ambiguous ({matches} exact matches)")]
    AmbiguousName { name: String, matches: usize },
    #[error("shape index {index} is outside a scene of length {len}")]
    IndexOutOfBounds { index: usize, len: usize },
}

/// Finite resources used to preprocess and index one slide-like XML owner.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub struct Limits {
    input_bytes: usize,
    output_bytes: usize,
    depth: usize,
    nodes: usize,
    shapes: usize,
    retained_text_bytes: usize,
}

impl Limits {
    /// Conservative defaults for a slide, layout, master, or notes owner.
    pub const DEFAULT: Self = Self {
        input_bytes: 64 * 1024 * 1024,
        output_bytes: 64 * 1024 * 1024,
        depth: 256,
        nodes: 1_000_000,
        shapes: 100_000,
        retained_text_bytes: 16 * 1024 * 1024,
    };

    /// Construct a finite, nonzero limit set.
    #[must_use]
    pub const fn new(
        input_bytes: usize,
        output_bytes: usize,
        depth: usize,
        nodes: usize,
        shapes: usize,
        retained_text_bytes: usize,
    ) -> Option<Self> {
        if input_bytes == 0
            || output_bytes == 0
            || depth == 0
            || nodes == 0
            || shapes == 0
            || retained_text_bytes == 0
        {
            None
        } else {
            Some(Self {
                input_bytes,
                output_bytes,
                depth,
                nodes,
                shapes,
                retained_text_bytes,
            })
        }
    }

    #[inline]
    #[must_use]
    pub const fn input_bytes(self) -> usize {
        self.input_bytes
    }

    #[inline]
    #[must_use]
    pub const fn output_bytes(self) -> usize {
        self.output_bytes
    }

    #[inline]
    #[must_use]
    pub const fn depth(self) -> usize {
        self.depth
    }

    #[inline]
    #[must_use]
    pub const fn nodes(self) -> usize {
        self.nodes
    }

    #[inline]
    #[must_use]
    pub const fn shapes(self) -> usize {
        self.shapes
    }

    #[inline]
    #[must_use]
    pub const fn retained_text_bytes(self) -> usize {
        self.retained_text_bytes
    }
}

impl Default for Limits {
    fn default() -> Self {
        Self::DEFAULT
    }
}

/// A bounded, borrowed-by-default index over one `PresentationML` shape tree.
///
/// MCE-free input remains borrowed. If markup-compatibility processing must
/// select or unwrap a branch, the scene owns exactly that processed owner XML;
/// individual shape elements are never copied.
pub struct Scene<'a> {
    xml: Cow<'a, [u8]>,
    records: Vec<Record>,
    strings: String,
    limits: Limits,
    tolerance: ToleranceReport,
}

impl std::fmt::Debug for Scene<'_> {
    fn fmt(&self, f: &mut std::fmt::Formatter<'_>) -> std::fmt::Result {
        f.debug_struct("Scene")
            .field("shapes", &self.records.len())
            .finish_non_exhaustive()
    }
}

impl std::fmt::Debug for Key<'_> {
    fn fmt(&self, f: &mut std::fmt::Formatter<'_>) -> std::fmt::Result {
        match self {
            Self::Name(_) => f.write_str("Name([redacted])"),
            Self::Index(index) => f.debug_tuple("Index").field(index).finish(),
        }
    }
}

impl std::fmt::Debug for LookupError {
    fn fmt(&self, f: &mut std::fmt::Formatter<'_>) -> std::fmt::Result {
        match self {
            Self::NameNotFound { .. } => f.write_str("NameNotFound"),
            Self::AmbiguousName { matches, .. } => f
                .debug_struct("AmbiguousName")
                .field("matches", matches)
                .finish(),
            Self::IndexOutOfBounds { index, len } => f
                .debug_struct("IndexOutOfBounds")
                .field("index", index)
                .field("len", len)
                .finish(),
        }
    }
}

impl<'a> Scene<'a> {
    /// Index a scene with caller-selected finite limits.
    ///
    /// # Errors
    ///
    /// Returns an error if the input cannot be read or is malformed.
    pub fn read(xml: &'a [u8], limits: Limits) -> Result<Self> {
        Ok(Self::read_with_text_usage(xml, limits)?.0)
    }

    pub(crate) fn read_with_text_usage(xml: &'a [u8], limits: Limits) -> Result<(Self, usize)> {
        if xml.len() > limits.input_bytes {
            return Err(Error::Limit {
                kind: crate::opened::LimitKind::Codec(crate::opened::CodecLimitKind::InputBytes),
                observed: xml.len(),
                maximum: limits.input_bytes,
            });
        }
        if limits.output_bytes > u32::MAX as usize {
            return Err(Error::Invalid(
                "shape output limit exceeds the compact u32 span domain".into(),
            ));
        }

        let mut capabilities = Capabilities::ooxml_baseline();
        capabilities.understand_namespace(P14);
        capabilities.understand_namespace(P15);
        capabilities.understand_namespace(P232);
        litchi_drawingml::chart::chartex::frame::enable(&mut capabilities);
        let mce_limits = litchi_ooxml_common::mce::Limits {
            max_input_bytes: limits.input_bytes,
            max_output_bytes: limits.output_bytes,
            max_depth: limits.depth,
            ..litchi_ooxml_common::mce::Limits::default()
        };
        let output = process_markup_compatibility(xml, &capabilities, &mce_limits)?.xml;
        if output.len() > limits.output_bytes || output.len() > u32::MAX as usize {
            return Err(Error::Limit {
                kind: crate::opened::LimitKind::Codec(crate::opened::CodecLimitKind::XmlBytes),
                observed: output.len(),
                maximum: limits.output_bytes.min(u32::MAX as usize),
            });
        }

        // Markup compatibility that only follows the shape tree's `cSld`
        // owner (a slide transition's `mc:AlternateContent`) cannot change the
        // scene: keep the source bytes, so spans stay source offsets and
        // byte-splicing editors remain exact.
        let output = match output {
            Cow::Owned(processed) if scene_prefix_unchanged(xml, &processed) => Cow::Borrowed(xml),
            other => other,
        };
        let mut retained_text = 0;
        let (records, strings, tolerance) =
            Scanner::new(output.as_ref(), limits).scan(&mut retained_text, None)?;
        let text_usage = strings.len().max(retained_text);
        Ok((
            Self {
                xml: output,
                records,
                strings,
                limits,
                tolerance,
            },
            text_usage,
        ))
    }

    /// Index direct drawings on the original bytes after semantic admission.
    pub(crate) fn physical_shapes<'s>(
        &self,
        xml: &'s [u8],
        alternates: &mut Vec<usize>,
    ) -> Result<Scene<'s>> {
        let (records, strings, tolerance) =
            Scanner::new(xml, self.limits).scan(&mut 0, Some(alternates))?;
        Ok(Scene {
            xml: Cow::Borrowed(xml),
            records,
            strings,
            limits: self.limits,
            tolerance,
        })
    }

    /// The finite limits this scene was read under. A successful read proves
    /// the owner XML is within them.
    pub(crate) const fn limits(&self) -> Limits {
        self.limits
    }

    /// Transfer the parsed owner and index into an independently retained scene.
    pub(super) fn into_parts(
        self,
    ) -> (Cow<'a, [u8]>, Vec<Record>, String, Limits, ToleranceReport) {
        (
            self.xml,
            self.records,
            self.strings,
            self.limits,
            self.tolerance,
        )
    }

    /// The repairs this read applied, in discovery order.
    ///
    /// A shape whose transform is malformed keeps its
    /// place in the scene with no [`Bounds`] and is recorded here as
    /// [`ShapeDefect::MalformedTransform`] with its shape ID. Scenes built
    /// through a part view ([`crate::Slide::shapes`] and the layout/master
    /// equivalents) name the part; a bare [`Self::read`] leaves it `None`.
    /// An empty report means every shape conformed.
    #[inline]
    #[must_use]
    pub const fn tolerance_report(&self) -> &ToleranceReport {
        &self.tolerance
    }

    /// Stamp the owner part name on every recorded repair.
    pub(crate) fn locate_in_part(mut self, part: &str) -> Self {
        self.tolerance.locate_in_part(part);
        self
    }

    /// Processed owner XML against which every [`Span`] is defined.
    #[inline]
    #[must_use]
    pub fn xml(&self) -> &[u8] {
        self.xml.as_ref()
    }

    /// Whether MCE preprocessing produced a replacement owner buffer.
    #[inline]
    #[must_use]
    pub const fn is_rewritten(&self) -> bool {
        matches!(self.xml, Cow::Owned(_))
    }

    /// The owner XML the shape spans are defined against: the source bytes,
    /// or the MCE-processed replacement when [`Self::is_rewritten`].
    #[inline]
    #[must_use]
    pub(crate) fn owner_xml(&self) -> &[u8] {
        &self.xml
    }

    /// Number of shapes in depth-first pre-order, including grouped children.
    #[inline]
    #[must_use]
    pub fn len(&self) -> usize {
        self.records.len()
    }

    #[inline]
    #[must_use]
    pub fn is_empty(&self) -> bool {
        self.records.is_empty()
    }

    /// Iterate all shapes in depth-first pre-order.
    #[must_use]
    pub fn iter(&self) -> Shapes<'_> {
        Shapes {
            xml: self.xml(),
            records: &self.records,
            strings: &self.strings,
            limits: self.limits,
            cursor: 0,
            end: self.records.len(),
            parent: None,
            preorder: true,
        }
    }

    /// Iterate only direct children of the owner shape tree.
    #[must_use]
    pub fn roots(&self) -> Shapes<'_> {
        Shapes {
            xml: self.xml(),
            records: &self.records,
            strings: &self.strings,
            limits: self.limits,
            cursor: 0,
            end: self.records.len(),
            parent: None,
            preorder: false,
        }
    }

    /// Lazily visit placeholder shapes in depth-first pre-order.
    pub fn placeholders(&self) -> impl Iterator<Item = Shape<'_>> + '_ {
        self.iter().filter(|shape| shape.placeholder().is_some())
    }

    /// Select by exact semantic name or checked numeric position.
    ///
    /// A missing name is ordinary absence. Malformed duplicate exact names and
    /// out-of-bounds numeric positions are typed errors.
    ///
    /// # Errors
    ///
    /// Returns an error if the operation fails.
    pub fn get<'k>(
        &self,
        key: impl Into<Key<'k>>,
    ) -> std::result::Result<Option<Shape<'_>>, LookupError> {
        match key.into() {
            Key::Name(name) => self.get_name(name),
            Key::Index(index) => self.at(index).map(Some),
        }
    }

    fn get_name(&self, name: &str) -> std::result::Result<Option<Shape<'_>>, LookupError> {
        let mut found = None;
        let mut matches = 0usize;
        for (index, record) in self.records.iter().enumerate() {
            if record.name.and_then(|span| span.get(&self.strings)) == Some(name) {
                matches = matches.saturating_add(1);
                found = Some(index);
            }
        }
        if matches > 1 {
            return Err(LookupError::AmbiguousName {
                name: name.to_owned(),
                matches,
            });
        }
        found.map(|index| self.at(index)).transpose()
    }

    /// Select a checked depth-first pre-order position.
    ///
    /// # Errors
    ///
    /// Returns an error if the operation fails.
    pub fn at(&self, index: usize) -> std::result::Result<Shape<'_>, LookupError> {
        let record = self
            .records
            .get(index)
            .ok_or(LookupError::IndexOutOfBounds {
                index,
                len: self.records.len(),
            })?;
        Ok(Shape::from_common(Common {
            xml: self.xml(),
            records: &self.records,
            strings: &self.strings,
            limits: self.limits,
            record,
            index,
        }))
    }

    /// Require a shape selected by semantic name or checked numeric position.
    ///
    /// # Errors
    ///
    /// Returns an error if the operation fails.
    pub fn shape<'k>(
        &self,
        key: impl Into<Key<'k>>,
    ) -> std::result::Result<Shape<'_>, LookupError> {
        match key.into() {
            Key::Name(name) => self
                .get_name(name)?
                .ok_or_else(|| LookupError::NameNotFound {
                    name: name.to_owned(),
                }),
            Key::Index(index) => self.at(index),
        }
    }
}

impl<'a> IntoIterator for &'a Scene<'_> {
    type Item = Shape<'a>;
    type IntoIter = Shapes<'a>;

    fn into_iter(self) -> Self::IntoIter {
        self.iter()
    }
}

#[derive(Debug)]
struct Active {
    index: u32,
    depth: usize,
    seen_non_visual: bool,
    seen_placeholder: bool,
    x: Option<i64>,
    y: Option<i64>,
    width: Option<i64>,
    height: Option<i64>,
    seen_offset: bool,
    seen_extent: bool,
    /// The shape's first `a:off`/`a:ext` lacked, mangled, or negated a
    /// coordinate; its geometry degrades to absent.
    malformed_transform: bool,
    markers: u8,
    text_depth: Option<usize>,
    text: Option<String>,
    seen_paragraph: bool,
    placeholder_depth: Option<usize>,
    placeholder_ext_lst_depth: Option<usize>,
    placeholder_ext_depth: Option<usize>,
    placeholder_type_ext_depth: Option<usize>,
    placeholder_type_depth: Option<usize>,
    placeholder_variant_depth: Option<usize>,
    seen_placeholder_ext_lst: bool,
    placeholder_ext_child_count: u8,
    placeholder_ext_has_other_child: bool,
    placeholder_ext_has_forbidden_attribute: bool,
    placeholder_ext_has_typed_child: bool,
    placeholder_ext_uri: Option<String>,
    /// The open `p:ext` is not the p232 owner and is skipped uninspected.
    placeholder_ext_opaque: bool,
    /// The open opaque `p:ext` already recorded an owner-hygiene repair.
    placeholder_ext_owner_defect: bool,
    /// A p232 grammar violation dropped this placeholder's type extension;
    /// the rest of its extension list is skipped.
    placeholder_ext_degraded: bool,
    seen_placeholder_type_ext: bool,
    seen_placeholder_type: bool,
    seen_placeholder_variant: bool,
    placeholder_type_extension: Option<PlaceholderTypeExtension>,
    /// The shape's own transform element; its length is zero while the
    /// element is open at `transform_depth` (zero once closed).
    transform: Option<Span>,
    transform_depth: u32,
    transform_invalid: bool,
    /// The relationship the shape's first payload element names, and which
    /// payload element that was; the shape's final kind must match it.
    payload: Option<PayloadRecord>,
    payload_element: PayloadElement,
    /// The shape's direct `p:txBody`, tracked alongside its transform.
    text_body: Option<Span>,
    text_body_depth: u32,
    /// Competing direct bodies make the semantic body ambiguous.
    text_body_invalid: bool,
    /// A group whose start tag declares a namespace inherited by descendants.
    declares_namespaces: bool,
}

/// The element a shape's payload relationship was read from.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
enum PayloadElement {
    None,
    Blip,
    Chart,
    Diagram,
    Ole,
}

impl Active {
    /// Forget the placeholder-extension scan state when `p:ph` closes.
    fn reset_placeholder_extension_scan(&mut self) {
        self.placeholder_depth = None;
        self.placeholder_ext_lst_depth = None;
        self.placeholder_ext_depth = None;
        self.seen_placeholder_ext_lst = false;
        self.placeholder_ext_child_count = 0;
        self.placeholder_ext_has_other_child = false;
        self.placeholder_ext_has_forbidden_attribute = false;
        self.placeholder_ext_has_typed_child = false;
        self.placeholder_ext_uri = None;
        self.placeholder_ext_opaque = false;
        self.placeholder_ext_owner_defect = false;
        self.placeholder_ext_degraded = false;
    }
}

/// The shape ID recorded for a repair, `0` when the shape has none yet.
fn shape_id(records: &[Record], index: u32) -> u32 {
    records
        .get(index as usize)
        .and_then(|record| record.id)
        .unwrap_or(0)
}

struct Scanner<'a> {
    xml: &'a [u8],
    limits: Limits,
    records: Vec<Record>,
    strings: String,
    active: Vec<Active>,
    retained_text: usize,
    depth: usize,
    nodes: usize,
    /// One flag set per open element: [`PARENT_NV_PR`] / [`PARENT_XFRM`] /
    /// [`PARENT_TAB_LIST`].
    parent_stack: Vec<u8>,
    tolerance: ToleranceReport,
    seen_processing_instruction: bool,
    common_slide_depth: Option<usize>,
    tree_depth: Option<usize>,
    seen_tree: bool,
    relationship_namespace: &'static [u8],
    /// Whether shapes outside groups inherit only owner-root bindings.
    tree_inherits_root_namespaces: bool,
}

impl<'a> Scanner<'a> {
    fn new(xml: &'a [u8], limits: Limits) -> Self {
        Self {
            xml,
            limits,
            records: Vec::new(),
            strings: String::new(),
            active: Vec::new(),
            retained_text: 0,
            depth: 0,
            nodes: 0,
            parent_stack: Vec::new(),
            tolerance: ToleranceReport::default(),
            seen_processing_instruction: false,
            common_slide_depth: None,
            tree_depth: None,
            seen_tree: false,
            relationship_namespace: RELATIONSHIPS,
            tree_inherits_root_namespaces: true,
        }
    }

    fn scan(
        mut self,
        text_usage: &mut usize,
        mut alternates: Option<&mut Vec<usize>>,
    ) -> Result<(Vec<Record>, String, ToleranceReport)> {
        let mut reader = NsReader::from_reader(self.xml);
        // Spans are byte offsets into the owner XML, whose leading
        // byte-order mark precedes reader position zero.
        let origin = ReaderOrigin::of(self.xml);
        loop {
            let start = position(&reader, origin)?;
            let decoder = reader.decoder();
            // A slice reader's events borrow the input, not the reader, and the
            // resolved namespace borrows the reader only until the next read.
            // Neither needs a per-event copy: owning the event or cloning the
            // resolver would reproduce exactly these bytes and bindings.
            let event = reader.read_event()?;
            let end = position(&reader, origin)?;
            let resolver = reader.resolver();
            let (namespace, event) = resolver.resolve_event(event);
            // Only the physical edit index skips wrappers. Semantic
            // admission has already processed and bounded this owner.
            if let Some(starts) = alternates.as_deref_mut()
                && let Event::Start(tag) | Event::Empty(tag) = &event
                && tag.local_name().as_ref() == b"AlternateContent"
                && matches!(
                    namespace,
                    ResolveResult::Bound(Namespace(
                        b"http://schemas.openxmlformats.org/markup-compatibility/2006"
                    ))
                )
            {
                starts.try_reserve(1).map_err(|source| Error::Allocation {
                    resource: "alternate drawing offsets",
                    source,
                })?;
                starts.push(start);
                if matches!(event, Event::Start(_)) {
                    reader.read_to_end(tag.name())?;
                }
                continue;
            }
            match event {
                Event::Start(element) => {
                    self.count_node()?;
                    let event_depth = self.enter_depth()?;
                    let parent = self.parent_stack.last().copied().unwrap_or(0);
                    // Split the qualified name once for every use below.
                    let local_name = element.local_name().into_inner();
                    self.start_element(
                        &namespace,
                        &element,
                        local_name,
                        decoder,
                        start,
                        event_depth,
                        parent,
                        false,
                        end,
                    )?;
                    // One local-name test keeps the record's span and
                    // payload work off every other element.
                    if is_shape_part_name(local_name) {
                        self.note_shape_part(
                            &namespace,
                            resolver,
                            &element,
                            local_name,
                            start..end,
                            event_depth,
                            false,
                        )?;
                    }
                    self.parent_stack.push(parent_flags(&namespace, local_name));
                    self.depth = event_depth;
                },
                Event::Empty(element) => {
                    self.count_node()?;
                    let event_depth = self.enter_depth()?;
                    let parent = self.parent_stack.last().copied().unwrap_or(0);
                    let local_name = element.local_name().into_inner();
                    self.start_element(
                        &namespace,
                        &element,
                        local_name,
                        decoder,
                        start,
                        event_depth,
                        parent,
                        true,
                        end,
                    )?;
                    if is_shape_part_name(local_name) {
                        self.note_shape_part(
                            &namespace,
                            resolver,
                            &element,
                            local_name,
                            start..end,
                            event_depth,
                            true,
                        )?;
                    }
                },
                Event::Text(text) => {
                    let checked =
                        self.reject_placeholder_character_data(Some(text.as_ref()), false);
                    self.tolerate_placeholder_extension(checked)?;
                    if self
                        .active
                        .last()
                        .is_some_and(|value| value.text_depth.is_some())
                    {
                        let decoded = text
                            .xml_content(XmlVersion::Explicit1_0)
                            .map_err(|_error| Error::Xml("malformed shape XML".into()))?;
                        let decoded = quick_xml::escape::unescape(&decoded)
                            .map_err(|_error| Error::Xml("malformed shape XML".into()))?;
                        self.append_text(&decoded)?;
                    }
                },
                Event::CData(text) => {
                    let checked = self.reject_placeholder_character_data(Some(text.as_ref()), true);
                    self.tolerate_placeholder_extension(checked)?;
                    if self
                        .active
                        .last()
                        .is_some_and(|value| value.text_depth.is_some())
                    {
                        let decoded = text
                            .xml_content(XmlVersion::Explicit1_0)
                            .map_err(|_error| Error::Xml("malformed shape XML".into()))?;
                        self.append_text(&decoded)?;
                    }
                },
                Event::GeneralRef(reference) => {
                    let checked = self.reject_placeholder_character_data(None, true);
                    self.tolerate_placeholder_extension(checked)?;
                    if self
                        .active
                        .last()
                        .is_some_and(|value| value.text_depth.is_some())
                    {
                        self.append_text(&decode_xml_reference(&reference)?)?;
                    }
                },
                Event::End(element) => {
                    let local_name = element.local_name().into_inner();
                    if is_shape_span_name(local_name) {
                        self.close_shape_part(end)?;
                    }
                    self.end_element(&namespace, local_name, end)?;
                    self.parent_stack.pop().ok_or_else(|| {
                        Error::Invalid("shape XML element stack became inconsistent".into())
                    })?;
                },
                Event::DocType(_) => {
                    return Err(Error::Invalid("DOCTYPE is forbidden in shape XML".into()));
                },
                // Processing instructions are legal XML 1.0 and carry no
                // shape content: skip them, recording once per owner part.
                Event::PI(_) => {
                    if !self.seen_processing_instruction {
                        self.seen_processing_instruction = true;
                        self.tolerance
                            .record(MarkupDefect::ProcessingInstruction, 0);
                    }
                },
                Event::Eof => break,
                _ => {},
            }
        }
        if self.depth != 0 || !self.active.is_empty() || !self.parent_stack.is_empty() {
            return Err(Error::Invalid(
                "shape XML ended with unclosed elements".into(),
            ));
        }
        *text_usage = self.retained_text;
        // A dense tree reserves records for the markup after its first
        // shapes; markup that holds fewer shapes leaves that space unused,
        // and a retained scene is charged for its capacity, so the records
        // keep only a small margin over their length.
        let len = self.records.len();
        if self.records.capacity() - len > len / 32 + 16 {
            self.records.shrink_to_fit();
        }
        Ok((self.records, self.strings, self.tolerance))
    }

    /// Turn a placeholder-extension grammar violation into a recorded
    /// repair: the placeholder keeps no p232 type
    /// extension and the rest of its extension list is skipped. Every other
    /// error passes through unchanged.
    fn tolerate_placeholder_extension(&mut self, result: Result<()>) -> Result<()> {
        match result {
            Err(Error::Invalid(_))
                if self
                    .active
                    .last()
                    .is_some_and(|active| active.placeholder_depth.is_some()) =>
            {
                let Some(active) = self.active.last_mut() else {
                    return Ok(());
                };
                if !active.placeholder_ext_degraded {
                    active.placeholder_ext_degraded = true;
                    active.placeholder_type_extension = None;
                    active.placeholder_type_ext_depth = None;
                    active.placeholder_type_depth = None;
                    active.placeholder_variant_depth = None;
                    let id = shape_id(&self.records, active.index);
                    self.tolerance
                        .record(ShapeDefect::PlaceholderTypeExtension, id);
                }
                Ok(())
            },
            other => other,
        }
    }

    /// Record, once per `p:ext`, an opaque extension owner that breaks
    /// `CT_Extension`'s attribute or element-only content rules.
    fn note_extension_owner_defect(&mut self) {
        let Some(active) = self.active.last_mut() else {
            return;
        };
        if !active.placeholder_ext_owner_defect {
            active.placeholder_ext_owner_defect = true;
            let id = shape_id(&self.records, active.index);
            self.tolerance
                .record(ShapeDefect::PlaceholderExtensionOwner, id);
        }
    }

    fn reject_placeholder_character_data(
        &mut self,
        bytes: Option<&[u8]>,
        explicit_markup: bool,
    ) -> Result<()> {
        let Some(active) = self.active.last() else {
            return Ok(());
        };
        if active.placeholder_ext_degraded {
            return Ok(());
        }
        if active.placeholder_ext_opaque {
            if active.placeholder_ext_depth == Some(self.depth)
                && (explicit_markup
                    || bytes.is_some_and(|value| value.iter().any(|byte| !is_xml_whitespace(byte))))
            {
                self.note_extension_owner_defect();
            }
            return Ok(());
        }
        if active.placeholder_type_ext_depth.is_some()
            || active.placeholder_type_depth.is_some()
            || active.placeholder_variant_depth.is_some()
        {
            if explicit_markup || !bytes.is_some_and(|value| value.iter().all(is_xml_whitespace)) {
                return Err(Error::Invalid(
                    "p232 phTypeExt/type and empty tokens allow XML whitespace only".into(),
                ));
            }
        }
        if active.placeholder_ext_depth == Some(self.depth)
            && (explicit_markup
                || bytes.is_some_and(|value| value.iter().any(|byte| !is_xml_whitespace(byte))))
        {
            return Err(Error::Invalid(
                "p:ext owner cannot contain direct character data".into(),
            ));
        }
        Ok(())
    }

    fn start_element(
        &mut self,
        namespace: &ResolveResult<'_>,
        element: &BytesStart<'_>,
        local_name: &[u8],
        decoder: quick_xml::encoding::Decoder,
        start: usize,
        event_depth: usize,
        parent_flags: u8,
        empty: bool,
        end: usize,
    ) -> Result<()> {
        let parent_is_nv_pr = parent_flags & PARENT_NV_PR != 0;
        if event_depth == 1
            && matches!(namespace, ResolveResult::Bound(Namespace(uri)) if *uri == STRICT_PML)
        {
            self.relationship_namespace = STRICT_RELATIONSHIPS;
        }
        if let Some(active) = self.active.last_mut()
            && active.transform_depth != 0
            && event_depth > active.transform_depth as usize
            && !matches!(namespace, ResolveResult::Bound(Namespace(uri)) if *uri == DRAWINGML_NAMESPACE || *uri == STRICT_DRAWINGML_NAMESPACE)
        {
            active.transform_invalid = true;
        }
        // Every classification below compares this element's local name,
        // split once by the caller rather than once per comparison.
        if is_pml(namespace, local_name, b"cSld") && self.common_slide_depth.is_none() {
            self.common_slide_depth = Some(event_depth);
            // Shapes inherit only the root's bindings when `p:cSld` is the
            // root or its child and declares nothing itself.
            if event_depth > 2 || (event_depth == 2 && declares_namespaces(element)) {
                self.tree_inherits_root_namespaces = false;
            }
        }

        let is_tree = is_pml(namespace, local_name, b"spTree")
            && (event_depth == 1 || self.common_slide_depth == Some(self.depth));
        if is_tree {
            if self.seen_tree {
                return Err(Error::Invalid(
                    "shape owner contains more than one direct shape tree".into(),
                ));
            }
            self.seen_tree = true;
            self.tree_depth = Some(event_depth);
            if event_depth > 1 && declares_namespaces(element) {
                self.tree_inherits_root_namespaces = false;
            }
        }

        let parent = self.direct_shape_parent();
        let in_tree = self.tree_depth == Some(self.depth);
        if (in_tree || parent.is_some())
            && let Some(kind) = classify_shape(namespace, local_name)
        {
            let index = self.begin_shape(kind, parent, element, start, event_depth)?;
            if empty {
                self.finish_shape(index, end)?;
            }
            return Ok(());
        }

        if (in_tree || parent.is_some()) && is_shape_like_extension(namespace, local_name) {
            let index = self.begin_shape(Kind::Unknown, parent, element, start, event_depth)?;
            if empty {
                self.finish_shape(index, end)?;
            }
            return Ok(());
        }

        let Some(active_offset) = self.active.len().checked_sub(1) else {
            return Ok(());
        };
        let active_depth = self
            .active
            .get(active_offset)
            .ok_or_else(|| Error::Invalid("shape stack became inconsistent".into()))?
            .depth;
        let relative = event_depth.saturating_sub(active_depth);

        if is_pml(namespace, local_name, b"cNvPr") && relative <= 2 {
            let active = self
                .active
                .get_mut(active_offset)
                .ok_or_else(|| Error::Invalid("shape stack became inconsistent".into()))?;
            if active.seen_non_visual {
                return Err(Error::Invalid(
                    "shape contains more than one direct non-visual property record".into(),
                ));
            }
            active.seen_non_visual = true;
            let index = active.index as usize;
            let name = unqualified_attribute_value(element, b"name", decoder)?;
            // An unparseable ID is non-structural metadata the record
            // already models as absent.
            let id = match unqualified_attribute_value(element, b"id", decoder)? {
                Some(value) => {
                    let parsed = value.parse::<u32>().ok();
                    if parsed.is_none() {
                        self.tolerance.record(ShapeDefect::InvalidShapeId, 0);
                    }
                    parsed
                },
                None => None,
            };
            let name = name
                .as_deref()
                .map(|value| self.retain(value))
                .transpose()?;
            let record = self.records.get_mut(index).ok_or_else(|| {
                Error::Invalid("shape non-visual metadata lost its record".into())
            })?;
            record.name = name;
            record.id = id;
            // The start tag alone: alternative text, title and the hidden
            // flag are decoded from it on request.
            record.non_visual = Some(span_between(start, end)?);
        } else if is_pml(namespace, local_name, b"ph") && parent_is_nv_pr {
            let active = self
                .active
                .get_mut(active_offset)
                .ok_or_else(|| Error::Invalid("shape stack became inconsistent".into()))?;
            if active.seen_placeholder {
                return Err(Error::Invalid(
                    "shape contains more than one direct placeholder".into(),
                ));
            }
            active.seen_placeholder = true;
            let owner = active.index;
            let record_index = owner as usize;
            let kind = unqualified_attribute_value(element, b"type", decoder)?;
            // An unparseable index falls back to the schema default `0`.
            let index = match unqualified_attribute_value(element, b"idx", decoder)? {
                Some(value) => value.parse::<u32>().unwrap_or_else(|_err| {
                    let id = shape_id(&self.records, owner);
                    self.tolerance
                        .record(ShapeDefect::InvalidPlaceholderIndex, id);
                    0
                }),
                None => 0,
            };
            let kind = kind
                .as_deref()
                .map(|value| self.retain(value))
                .transpose()?;
            let record = self.records.get_mut(record_index).ok_or_else(|| {
                Error::Invalid("shape placeholder metadata lost its record".into())
            })?;
            record.placeholder = Some(PlaceholderRecord {
                kind,
                index,
                type_extension: None,
            });
            if !empty {
                let active = self
                    .active
                    .get_mut(active_offset)
                    .ok_or_else(|| Error::Invalid("shape stack became inconsistent".into()))?;
                active.placeholder_depth = Some(event_depth);
            }
        } else if is_dml(namespace, local_name, b"off")
            && relative <= 3
            && parent_flags & PARENT_XFRM != 0
        {
            let active = self
                .active
                .get_mut(active_offset)
                .ok_or_else(|| Error::Invalid("shape stack became inconsistent".into()))?;
            // The first transform offset wins, as before; a malformed one
            // degrades this shape's geometry instead of failing the scene.
            if !active.seen_offset {
                active.seen_offset = true;
                match (
                    parse_coordinate(element, b"x", decoder)?,
                    parse_coordinate(element, b"y", decoder)?,
                ) {
                    (Some(x), Some(y)) => {
                        active.x = Some(x);
                        active.y = Some(y);
                    },
                    _ => active.malformed_transform = true,
                }
            }
        } else if is_dml(namespace, local_name, b"ext")
            && relative <= 3
            && parent_flags & PARENT_XFRM != 0
        {
            let active = self
                .active
                .get_mut(active_offset)
                .ok_or_else(|| Error::Invalid("shape stack became inconsistent".into()))?;
            if !active.seen_extent {
                active.seen_extent = true;
                match (
                    parse_coordinate(element, b"cx", decoder)?,
                    parse_coordinate(element, b"cy", decoder)?,
                ) {
                    (Some(width), Some(height)) if width >= 0 && height >= 0 => {
                        active.width = Some(width);
                        active.height = Some(height);
                    },
                    _ => active.malformed_transform = true,
                }
            }
        }

        let scanned = self.scan_placeholder_extension(
            namespace,
            element,
            local_name,
            decoder,
            event_depth,
            empty,
            active_offset,
        );
        self.tolerate_placeholder_extension(scanned)?;

        let marker = if is_dml(namespace, local_name, b"tbl") {
            TABLE
        } else if is_chart(namespace, local_name, b"chart") {
            CHART
        } else if is_diagram(namespace, local_name, b"relIds") {
            DIAGRAM_MARKER
        } else if is_pml(namespace, local_name, b"oleObj") {
            OLE
        } else {
            0
        };
        if marker != 0 && relative == 3 && self.in_graphic_data() {
            let active = self
                .active
                .get_mut(active_offset)
                .ok_or_else(|| Error::Invalid("shape stack became inconsistent".into()))?;
            active.markers |= marker;
        }

        if is_dml(namespace, local_name, b"p") {
            let needs_separator = self.active.get(active_offset).is_some_and(|active| {
                active.seen_paragraph && active.text.as_ref().is_some_and(|text| !text.is_empty())
            });
            if needs_separator {
                self.append_text("\n")?;
            }
            let active = self
                .active
                .get_mut(active_offset)
                .ok_or_else(|| Error::Invalid("shape stack became inconsistent".into()))?;
            active.seen_paragraph = true;
        } else if is_dml(namespace, local_name, b"t") {
            let active = self
                .active
                .get_mut(active_offset)
                .ok_or_else(|| Error::Invalid("shape stack became inconsistent".into()))?;
            // A text element inside an open one is refused whether it is a
            // start tag or an empty one, as the semantic text reader refuses
            // both: an accepted empty `a:t` inside `a:t` gave the text-run
            // rewrite overlapping spans.
            if active.text_depth.is_some() {
                return Err(Error::Invalid("nested DrawingML text elements".into()));
            }
            if !empty {
                active.text_depth = Some(event_depth);
            }
        } else if is_dml(namespace, local_name, b"br") {
            self.append_text("\n")?;
        } else if is_dml(namespace, local_name, b"tab") && parent_flags & PARENT_TAB_LIST == 0 {
            // An `a:tab` of an `a:tabLst` defines a tab stop; only run
            // content is a tab character.
            self.append_text("\t")?;
        }
        Ok(())
    }

    fn scan_placeholder_extension(
        &mut self,
        namespace: &ResolveResult<'_>,
        element: &BytesStart<'_>,
        local_name: &[u8],
        decoder: quick_xml::encoding::Decoder,
        event_depth: usize,
        empty: bool,
        active_offset: usize,
    ) -> Result<()> {
        let Some(active) = self.active.get_mut(active_offset) else {
            return Ok(());
        };
        let parent_depth = event_depth.checked_sub(1);
        // A degraded placeholder skips the rest of its extension list, and an
        // opaque (non-p232) `p:ext` subtree is never inspected.
        if active.placeholder_ext_degraded
            || (active.placeholder_ext_opaque
                && active
                    .placeholder_ext_depth
                    .is_some_and(|depth| event_depth > depth))
        {
            return Ok(());
        }

        if active
            .placeholder_variant_depth
            .is_some_and(|depth| event_depth > depth)
        {
            return Err(Error::Invalid(
                "p232 placeholder type elements must be empty".into(),
            ));
        }

        if is_pml(namespace, local_name, b"extLst") && active.placeholder_depth == parent_depth {
            if active.seen_placeholder_ext_lst {
                return Err(Error::Invalid(
                    "placeholder contains more than one p:extLst".into(),
                ));
            }
            active.seen_placeholder_ext_lst = true;
            if !empty {
                active.placeholder_ext_lst_depth = Some(event_depth);
            }
        } else if is_pml(namespace, local_name, b"ext")
            && active.placeholder_ext_lst_depth == parent_depth
        {
            let owner = read_extension_owner(element, decoder)?;
            if owner.uri.as_deref() != Some(PLACEHOLDER_TYPE_EXTENSION_URI) {
                // `CT_Extension` content is `xsd:any processContents="lax"`
                // with any arity: an extension this reader does not model is
                // skipped without inspection.
                active.placeholder_ext_owner_defect = false;
                if !empty {
                    active.placeholder_ext_depth = Some(event_depth);
                    active.placeholder_ext_opaque = true;
                    active.placeholder_ext_uri = owner.uri;
                }
                if !owner.conforms {
                    let id = shape_id(&self.records, active.index);
                    active.placeholder_ext_owner_defect = true;
                    self.tolerance
                        .record(ShapeDefect::PlaceholderExtensionOwner, id);
                }
                return Ok(());
            }
            if !owner.conforms {
                return Err(Error::Invalid(
                    "p:ext allows exactly one unqualified uri attribute".into(),
                ));
            }
            if empty {
                return Err(Error::Invalid(
                    "p:ext owner requires exactly one child element".into(),
                ));
            }
            active.placeholder_ext_depth = Some(event_depth);
            active.placeholder_ext_opaque = false;
            active.placeholder_ext_child_count = 0;
            active.placeholder_ext_has_other_child = false;
            active.placeholder_ext_has_forbidden_attribute = false;
            active.placeholder_ext_has_typed_child = false;
            active.placeholder_ext_uri = owner.uri;
        } else if is_p232(namespace, local_name, b"phTypeExt")
            && active.placeholder_ext_depth == parent_depth
            && active.placeholder_ext_uri.as_deref() == Some(PLACEHOLDER_TYPE_EXTENSION_URI)
        {
            if active.placeholder_ext_child_count != 0 {
                return Err(Error::Invalid(
                    "p:ext owner requires exactly one direct child element".into(),
                ));
            }
            active.placeholder_ext_child_count = 1;
            if has_forbidden_attribute(element, decoder)? {
                return Err(Error::Invalid(
                    "p232:phTypeExt does not allow attributes".into(),
                ));
            }
            if active.placeholder_ext_has_other_child
                || active.placeholder_ext_has_forbidden_attribute
            {
                return Err(Error::Invalid(
                    "p232:phTypeExt p:ext owner contains attributes or extra children".into(),
                ));
            }
            if active.placeholder_ext_uri.as_deref() != Some(PLACEHOLDER_TYPE_EXTENSION_URI) {
                return Err(Error::Invalid(
                    "p232:phTypeExt p:ext owner has an unexpected uri".into(),
                ));
            }
            if active.seen_placeholder_type_ext {
                return Err(Error::Invalid(
                    "placeholder contains more than one p232:phTypeExt".into(),
                ));
            }
            if empty {
                return Err(Error::Invalid(
                    "p232:phTypeExt is missing its required type child".into(),
                ));
            }
            active.seen_placeholder_type_ext = true;
            active.placeholder_ext_has_typed_child = true;
            active.placeholder_type_ext_depth = Some(event_depth);
        } else if is_p232(namespace, local_name, b"type")
            && active.placeholder_type_ext_depth == parent_depth
        {
            if has_forbidden_attribute(element, decoder)? {
                return Err(Error::Invalid("p232:type does not allow attributes".into()));
            }
            if active.seen_placeholder_type {
                return Err(Error::Invalid(
                    "p232:phTypeExt contains more than one type child".into(),
                ));
            }
            if empty {
                return Err(Error::Invalid(
                    "p232:type is missing its required type token".into(),
                ));
            }
            active.seen_placeholder_type = true;
            active.placeholder_type_depth = Some(event_depth);
        } else if active.placeholder_type_ext_depth == parent_depth {
            return Err(Error::Invalid(
                "p232:phTypeExt contains only its required type child".into(),
            ));
        } else if active.placeholder_type_depth == parent_depth {
            if has_forbidden_attribute(element, decoder)? {
                return Err(Error::Invalid(
                    "p232 placeholder type token does not allow attributes".into(),
                ));
            }
            let extension = if is_p232(namespace, local_name, b"cameo") {
                Some(PlaceholderTypeExtension::Cameo)
            } else if is_p232(namespace, local_name, b"unknown") {
                Some(PlaceholderTypeExtension::Unknown)
            } else {
                return Err(Error::Invalid(
                    "p232:type must contain cameo or unknown".into(),
                ));
            };
            if active.seen_placeholder_variant {
                return Err(Error::Invalid(
                    "p232:type contains more than one placeholder token".into(),
                ));
            }
            active.seen_placeholder_variant = true;
            active.placeholder_type_extension = extension;
            if !empty {
                active.placeholder_variant_depth = Some(event_depth);
            }
        } else if active.placeholder_ext_depth == parent_depth {
            if active.placeholder_ext_child_count != 0 {
                return Err(Error::Invalid(
                    "p:ext owner requires exactly one direct child element".into(),
                ));
            }
            active.placeholder_ext_child_count = 1;
            active.placeholder_ext_has_other_child = true;
        }
        Ok(())
    }

    fn finish_placeholder_extension(
        &mut self,
        namespace: &ResolveResult<'_>,
        local_name: &[u8],
    ) -> Result<()> {
        let Some(active) = self.active.last_mut() else {
            return Ok(());
        };
        if active.placeholder_ext_degraded {
            if is_pml(namespace, local_name, b"ph") && active.placeholder_depth == Some(self.depth)
            {
                active.reset_placeholder_extension_scan();
            }
            return Ok(());
        }
        if active.placeholder_ext_opaque {
            if is_pml(namespace, local_name, b"ext")
                && active.placeholder_ext_depth == Some(self.depth)
            {
                active.placeholder_ext_depth = None;
                active.placeholder_ext_opaque = false;
                active.placeholder_ext_owner_defect = false;
                active.placeholder_ext_uri = None;
            }
            return Ok(());
        }
        if is_p232(namespace, local_name, b"cameo") || is_p232(namespace, local_name, b"unknown") {
            if active.placeholder_variant_depth == Some(self.depth) {
                active.placeholder_variant_depth = None;
            }
        } else if is_p232(namespace, local_name, b"type") {
            if active.placeholder_type_depth == Some(self.depth) {
                if !active.seen_placeholder_variant {
                    return Err(Error::Invalid(
                        "p232:type is missing its required type token".into(),
                    ));
                }
                active.placeholder_type_depth = None;
            }
        } else if is_p232(namespace, local_name, b"phTypeExt") {
            if active.placeholder_type_ext_depth == Some(self.depth) {
                if !active.seen_placeholder_type || !active.seen_placeholder_variant {
                    return Err(Error::Invalid(
                        "p232:phTypeExt has incomplete placeholder type metadata".into(),
                    ));
                }
                active.placeholder_type_ext_depth = None;
            }
        } else if is_pml(namespace, local_name, b"ext") {
            if active.placeholder_ext_depth == Some(self.depth) {
                if active.placeholder_ext_child_count != 1 {
                    return Err(Error::Invalid(
                        "p:ext owner requires exactly one child element".into(),
                    ));
                }
                if active.placeholder_ext_uri.as_deref() == Some(PLACEHOLDER_TYPE_EXTENSION_URI)
                    && !active.placeholder_ext_has_typed_child
                {
                    return Err(Error::Invalid(
                        "p232 placeholder owner uri is missing its phTypeExt child".into(),
                    ));
                }
                active.placeholder_ext_depth = None;
                active.placeholder_ext_child_count = 0;
                active.placeholder_ext_has_other_child = false;
                active.placeholder_ext_has_forbidden_attribute = false;
                active.placeholder_ext_has_typed_child = false;
                active.placeholder_ext_uri = None;
            }
        } else if is_pml(namespace, local_name, b"extLst") {
            if active.placeholder_ext_lst_depth == Some(self.depth) {
                active.placeholder_ext_lst_depth = None;
            }
        } else if is_pml(namespace, local_name, b"ph")
            && active.placeholder_depth == Some(self.depth)
        {
            if active.seen_placeholder_type_ext
                && (!active.seen_placeholder_type
                    || !active.seen_placeholder_variant
                    || active.placeholder_type_extension.is_none())
            {
                return Err(Error::Invalid(
                    "p232 placeholder type metadata is incomplete".into(),
                ));
            }
            active.reset_placeholder_extension_scan();
        }
        Ok(())
    }

    fn end_element(
        &mut self,
        namespace: &ResolveResult<'_>,
        local_name: &[u8],
        end: usize,
    ) -> Result<()> {
        if self.depth == 0 {
            return Err(Error::Invalid(
                "shape XML contains an unmatched end tag".into(),
            ));
        }
        let finished = self.finish_placeholder_extension(namespace, local_name);
        self.tolerate_placeholder_extension(finished)?;
        if is_dml(namespace, local_name, b"t")
            && let Some(active) = self.active.last_mut()
            && active.text_depth == Some(self.depth)
        {
            active.text_depth = None;
        }
        if self
            .active
            .last()
            .is_some_and(|active| active.depth == self.depth)
        {
            let index = self
                .active
                .last()
                .map(|active| active.index)
                .ok_or_else(|| Error::Invalid("shape stack became inconsistent".into()))?;
            self.finish_shape(index, end)?;
        }
        if self.tree_depth == Some(self.depth) {
            self.tree_depth = None;
        }
        if self.common_slide_depth == Some(self.depth) {
            self.common_slide_depth = None;
        }
        self.depth = self
            .depth
            .checked_sub(1)
            .ok_or_else(|| Error::Invalid("shape XML depth underflow".into()))?;
        Ok(())
    }

    fn direct_shape_parent(&self) -> Option<u32> {
        self.active.last().and_then(|active| {
            let index = active.index as usize;
            let record = self.records.get(index)?;
            (active.depth == self.depth && record.kind == Kind::Group).then_some(active.index)
        })
    }

    fn begin_shape(
        &mut self,
        kind: Kind,
        parent: Option<u32>,
        element: &BytesStart<'_>,
        start: usize,
        depth: usize,
    ) -> Result<u32> {
        if self.records.len() >= self.limits.shapes {
            return Err(Error::Limit {
                kind: crate::opened::LimitKind::Codec(crate::opened::CodecLimitKind::Shapes),
                observed: self.records.len().checked_add(1).unwrap_or(usize::MAX),
                maximum: self.limits.shapes,
            });
        }
        // A tree that has reached this many shapes is dense. Its remaining
        // records are reserved at once, which spares the copies of a
        // doubling record array that leave the allocator holding every
        // smaller array, while a sparse tree reserves nothing. The start
        // tags spelled like this shape's, counted in a window no longer
        // than the markup read so far and scaled to the rest, estimate it,
        // so the count costs less than the parse behind it; when other
        // kinds of shape make up most of the tree, the density of the
        // shapes so far estimates it instead. A shape takes well over
        // `MIN_SHAPE_BYTES` of markup, which bounds either estimate.
        const DENSE_SHAPES: usize = 64;
        const MIN_SHAPE_BYTES: usize = 128;
        let reserved = if self.records.len() == DENSE_SHAPES {
            let rest = self.xml.get(start..).unwrap_or_default();
            let observed = rest.len().saturating_mul(DENSE_SHAPES) / start.max(1);
            let window = &rest[..rest.len().min(start.max(1))];
            let spelled = spelled_start_tags(window, element.name().as_ref())
                .saturating_mul(rest.len())
                / window.len().max(1);
            let estimate = if spelled.saturating_mul(2) >= observed {
                spelled
            } else {
                observed.saturating_add(DENSE_SHAPES)
            };
            let rest = (rest.len() / MIN_SHAPE_BYTES)
                .min(estimate)
                .min(self.limits.shapes - self.records.len())
                .max(1);
            self.records.try_reserve_exact(rest)
        } else {
            self.records.try_reserve(1)
        };
        reserved.map_err(|source| Error::Allocation {
            resource: "shape records",
            source,
        })?;
        self.active
            .try_reserve(1)
            .map_err(|source| Error::Allocation {
                resource: "shape nesting stack",
                source,
            })?;
        let index = u32::try_from(self.records.len())
            .map_err(|_err| Error::Invalid("shape count exceeds the compact u32 domain".into()))?;
        let start = u32::try_from(start)
            .map_err(|_err| Error::Invalid("shape offset exceeds the compact u32 domain".into()))?;
        let qualified_name = element.name();
        let source_name = str::from_utf8(qualified_name.as_ref())
            .map_err(|_err| Error::Invalid("shape element name is not UTF-8".into()))?;
        let source_name = Some(self.retain(source_name)?);
        let inherits_root_namespaces = self.tree_inherits_root_namespaces
            && !self.active.iter().any(|active| active.declares_namespaces);
        // Every ancestor but the root is the tree's chain or a group, so
        // the root's bindings are all a shape inherits unless one of them
        // declares a namespace.
        self.records.push(Record {
            span: Span { start, len: 0 },
            subtree_end: index,
            parent,
            kind,
            inherits_root_namespaces,
            name: None,
            id: None,
            bounds: None,
            placeholder: None,
            text: None,
            source_name,
            non_visual: None,
            transform: None,
            transform_invalid: false,
            payload: None,
            text_body: None,
            text_body_invalid: false,
        });
        self.active.push(Active {
            index,
            depth,
            seen_non_visual: false,
            seen_placeholder: false,
            x: None,
            y: None,
            width: None,
            height: None,
            seen_offset: false,
            seen_extent: false,
            malformed_transform: false,
            markers: 0,
            text_depth: None,
            text: None,
            seen_paragraph: false,
            placeholder_depth: None,
            placeholder_ext_lst_depth: None,
            placeholder_ext_depth: None,
            placeholder_type_ext_depth: None,
            placeholder_type_depth: None,
            placeholder_variant_depth: None,
            seen_placeholder_ext_lst: false,
            placeholder_ext_child_count: 0,
            placeholder_ext_has_other_child: false,
            placeholder_ext_has_forbidden_attribute: false,
            placeholder_ext_has_typed_child: false,
            placeholder_ext_uri: None,
            placeholder_ext_opaque: false,
            placeholder_ext_owner_defect: false,
            placeholder_ext_degraded: false,
            seen_placeholder_type_ext: false,
            seen_placeholder_type: false,
            seen_placeholder_variant: false,
            placeholder_type_extension: None,
            transform: None,
            transform_invalid: false,
            transform_depth: 0,
            payload: None,
            payload_element: PayloadElement::None,
            text_body: None,
            text_body_depth: 0,
            text_body_invalid: false,
            declares_namespaces: kind == Kind::Group && declares_namespaces(element),
        });
        Ok(index)
    }

    fn finish_shape(&mut self, expected: u32, end: usize) -> Result<()> {
        let active = self
            .active
            .pop()
            .ok_or_else(|| Error::Invalid("shape stack ended unexpectedly".into()))?;
        if active.index != expected {
            return Err(Error::Invalid("shape nesting stack is inconsistent".into()));
        }
        if active.text_depth.is_some() {
            return Err(Error::Invalid("shape ended inside DrawingML text".into()));
        }
        let index = usize::try_from(active.index)
            .map_err(|_err| Error::Invalid("shape index does not fit usize".into()))?;
        let start = self
            .records
            .get(index)
            .ok_or_else(|| Error::Invalid("finished shape lost its record".into()))?
            .span
            .start;
        let start_usize = usize::try_from(start)
            .map_err(|_err| Error::Invalid("shape offset does not fit usize".into()))?;
        let len = end
            .checked_sub(start_usize)
            .ok_or_else(|| Error::Invalid("shape end precedes its start".into()))?;
        let len = u32::try_from(len)
            .map_err(|_err| Error::Invalid("shape length exceeds the compact u32 domain".into()))?;
        let subtree_end = u32::try_from(self.records.len())
            .map_err(|_err| Error::Invalid("shape count exceeds the compact u32 domain".into()))?;
        let text = active
            .text
            .as_deref()
            .or_else(|| {
                (active.text_body.is_some()
                    && active.text_body_depth == 0
                    && !active.text_body_invalid)
                    .then_some("")
            })
            .map(|value| self.retain(value))
            .transpose()?;
        let bounds = match (active.x, active.y, active.width, active.height) {
            _ if active.malformed_transform => None,
            (Some(x), Some(y), Some(width), Some(height)) => Some(Bounds::new(x, y, width, height)),
            _ => None,
        };
        if active.malformed_transform {
            let id = self.records.get(index).and_then(|record| record.id);
            self.tolerance
                .record(ShapeDefect::MalformedTransform, id.unwrap_or(0));
        }
        let record = self
            .records
            .get_mut(index)
            .ok_or_else(|| Error::Invalid("finished shape lost its record".into()))?;
        record.span.len = len;
        record.subtree_end = subtree_end;
        record.bounds = bounds;
        record.text = text;
        if let Some(placeholder) = record.placeholder.as_mut() {
            placeholder.type_extension = active.placeholder_type_extension;
        }
        if record.kind == Kind::Frame {
            if active.markers.count_ones() > 1 {
                record.payload = Some(PayloadRecord {
                    value: Span { start: 0, len: 0 },
                    attribute: PayloadAttribute::Id,
                    also_linked: false,
                    error: Some(super::raw::Error::Ambiguous),
                });
            }
            record.kind = match active.markers {
                OLE => Kind::Ole,
                TABLE => Kind::Table,
                CHART => Kind::Chart,
                DIAGRAM_MARKER => Kind::Diagram,
                _ => Kind::Frame,
            };
        }
        // An element left open (impossible in well-formed input) records
        // no span.
        record.transform = active.transform.filter(|_| active.transform_depth == 0);
        record.transform_invalid = active.transform_invalid;
        record.text_body = active.text_body.filter(|_| active.text_body_depth == 0);
        record.text_body_invalid = active.text_body_invalid;
        // A content part's payload was taken from its start tag.
        if record.kind != Kind::Content && record.payload.is_none() {
            let expected = match record.kind {
                Kind::Picture => PayloadElement::Blip,
                Kind::Chart => PayloadElement::Chart,
                Kind::Diagram => PayloadElement::Diagram,
                Kind::Ole => PayloadElement::Ole,
                Kind::Auto
                | Kind::Table
                | Kind::Frame
                | Kind::Group
                | Kind::Connector
                | Kind::Content
                | Kind::Unknown => PayloadElement::None,
            };
            record.payload = active.payload.filter(|payload| {
                payload.error.is_some()
                    || (expected != PayloadElement::None && active.payload_element == expected)
            });
        }
        Ok(())
    }

    /// Track the active shape's own transform (within two levels:
    /// `p:spPr/a:xfrm`, `p:grpSpPr/a:xfrm`, a frame's `p:xfrm`), its direct
    /// `p:txBody`, and the relationship its payload element names.
    #[inline(never)]
    fn note_shape_part(
        &mut self,
        namespace: &ResolveResult<'_>,
        resolver: &NamespaceResolver,
        element: &BytesStart<'_>,
        local_name: &[u8],
        span: Range<usize>,
        event_depth: usize,
        empty: bool,
    ) -> Result<()> {
        if local_name == b"contentPart" {
            // A content part names its payload on its own start tag; an
            // empty one is already finished, so the record takes it here.
            let start = u32::try_from(span.start).ok();
            let payload = self.relationship(element, b"id", resolver, PayloadAttribute::Id);
            if let Some(record) = self.records.last_mut()
                && record.kind == Kind::Content
                && Some(record.span.start) == start
            {
                record.payload = payload;
            }
            return Ok(());
        }
        let Some(active_offset) = self.active.len().checked_sub(1) else {
            return Ok(());
        };
        let Some(active) = self.active.get(active_offset) else {
            return Ok(());
        };
        if active.depth == event_depth {
            return Ok(());
        }
        let relative = event_depth.saturating_sub(active.depth);
        let kind = self
            .records
            .get(active.index as usize)
            .map(|record| record.kind);
        let parent = self.parent_stack.last().copied().unwrap_or(0);
        let transform = (relative == 2
            && parent & PARENT_SHAPE_PROPERTIES != 0
            && is_dml(namespace, local_name, b"xfrm"))
            || (relative == 1
                && kind == Some(Kind::Frame)
                && is_pml(namespace, local_name, b"xfrm"));
        let text_body = relative == 1 && is_pml(namespace, local_name, b"txBody");
        if !transform && !text_body {
            return self.note_payload(
                namespace,
                resolver,
                element,
                local_name,
                relative,
                active_offset,
            );
        }
        let len = if empty {
            span_between(span.start, span.end)?.len
        } else {
            0
        };
        let start = u32::try_from(span.start)
            .map_err(|_err| Error::Invalid("shape offset exceeds the compact u32 domain".into()))?;
        let depth = u32::try_from(event_depth)
            .map_err(|_err| Error::Invalid("shape XML depth exceeds u32".into()))?;
        let active = self
            .active
            .get_mut(active_offset)
            .ok_or_else(|| Error::Invalid("shape stack became inconsistent".into()))?;
        let (slot, open) = if transform {
            (&mut active.transform, &mut active.transform_depth)
        } else {
            (&mut active.text_body, &mut active.text_body_depth)
        };
        if slot.is_none() {
            *slot = Some(Span { start, len });
            if !empty {
                *open = depth;
            }
        } else if transform {
            active.transform_invalid = true;
        } else {
            active.text_body_invalid = true;
        }
        Ok(())
    }

    /// Close the active shape's open transform or text body at `end`.
    #[inline(never)]
    fn close_shape_part(&mut self, end: usize) -> Result<()> {
        let depth = u32::try_from(self.depth).unwrap_or(u32::MAX);
        let Some(active) = self.active.last_mut() else {
            return Ok(());
        };
        for (slot, open) in [
            (&mut active.transform, &mut active.transform_depth),
            (&mut active.text_body, &mut active.text_body_depth),
        ] {
            if *open != 0 && *open == depth {
                *open = 0;
                if let Some(span) = slot.as_mut() {
                    let start = usize::try_from(span.start)
                        .map_err(|_err| Error::Invalid("shape offset does not fit usize".into()))?;
                    span.len = span_between(start, end)?.len;
                }
            }
        }
        Ok(())
    }

    /// Note the active shape's payload relationship, refusing competition:
    /// a picture's own `a:blip`, or a frame's `c:chart`, `dgm:relIds` or
    /// `p:oleObj`.
    fn note_payload(
        &mut self,
        namespace: &ResolveResult<'_>,
        resolver: &NamespaceResolver,
        element: &BytesStart<'_>,
        local_name: &[u8],
        relative: usize,
        active_offset: usize,
    ) -> Result<()> {
        let Some(active) = self.active.get(active_offset) else {
            return Ok(());
        };
        let kind = self
            .records
            .get(active.index as usize)
            .map(|record| record.kind);
        let found = if kind == Some(Kind::Picture)
            && relative == 2
            && self
                .parent_stack
                .last()
                .is_some_and(|flags| flags & PARENT_BLIP_FILL != 0)
            && is_dml(namespace, local_name, b"blip")
        {
            // The picture's own `p:blipFill/a:blip`; an image fill of its
            // shape properties lies deeper.
            let embed = self.relationship(element, b"embed", resolver, PayloadAttribute::Embed);
            let link = self.relationship(element, b"link", resolver, PayloadAttribute::Link);
            let payload = match (embed, link) {
                (Some(mut payload), Some(_)) => {
                    payload.also_linked = true;
                    Some(payload)
                },
                (embed, link) => embed.or(link),
            };
            Some((PayloadElement::Blip, payload))
        } else if kind == Some(Kind::Frame) && relative == 3 && self.in_graphic_data() {
            if is_chart(namespace, local_name, b"chart") {
                Some((
                    PayloadElement::Chart,
                    self.relationship(element, b"id", resolver, PayloadAttribute::Id),
                ))
            } else if is_diagram(namespace, local_name, b"relIds") {
                Some((
                    PayloadElement::Diagram,
                    self.relationship(element, b"dm", resolver, PayloadAttribute::DataModel),
                ))
            } else if is_pml(namespace, local_name, b"oleObj") {
                Some((
                    PayloadElement::Ole,
                    self.relationship(element, b"id", resolver, PayloadAttribute::Id),
                ))
            } else {
                None
            }
        } else {
            None
        };
        let Some((element, payload)) = found else {
            return Ok(());
        };
        let active = self
            .active
            .get_mut(active_offset)
            .ok_or_else(|| Error::Invalid("shape stack became inconsistent".into()))?;
        if active.payload_element != PayloadElement::None {
            active.payload = Some(PayloadRecord {
                value: Span { start: 0, len: 0 },
                attribute: PayloadAttribute::Id,
                also_linked: false,
                error: Some(super::raw::Error::Ambiguous),
            });
        } else {
            active.payload_element = element;
            active.payload = payload;
        }
        Ok(())
    }

    fn in_graphic_data(&self) -> bool {
        self.parent_stack
            .last()
            .is_some_and(|flags| flags & PARENT_GRAPHIC_DATA != 0)
            && self
                .parent_stack
                .len()
                .checked_sub(2)
                .and_then(|index| self.parent_stack.get(index))
                .is_some_and(|flags| flags & PARENT_GRAPHIC != 0)
    }

    /// The raw value span of `element`'s relationship attribute `name`
    /// with the owning document's relationship namespace. Undeclared prefixes,
    /// competing aliases and malformed attributes produce a typed raw error.
    /// Absent attributes name no payload; this metadata never refuses a scene.
    fn relationship(
        &self,
        element: &BytesStart<'_>,
        name: &[u8],
        resolver: &NamespaceResolver,
        attribute_kind: PayloadAttribute,
    ) -> Option<PayloadRecord> {
        let invalid = |error| {
            Some(PayloadRecord {
                value: Span { start: 0, len: 0 },
                attribute: attribute_kind,
                also_linked: false,
                error: Some(error),
            })
        };
        let mut found = None;
        for attribute in element.checked_attributes() {
            let attribute = match attribute {
                Ok(attribute) => attribute,
                Err(_) => return invalid(super::raw::Error::InvalidAttribute),
            };
            if attribute.key.local_name().as_ref() != name || attribute.key.prefix().is_none() {
                continue;
            }
            let (namespace, _) = resolver.resolve_attribute(attribute.key);
            let relationship = match namespace {
                ResolveResult::Bound(Namespace(uri)) if uri == self.relationship_namespace => true,
                ResolveResult::Bound(Namespace(uri))
                    if uri == RELATIONSHIPS || uri == STRICT_RELATIONSHIPS =>
                {
                    return invalid(super::raw::Error::InvalidNamespace);
                },
                ResolveResult::Unknown(_) => return invalid(super::raw::Error::InvalidNamespace),
                _ => false,
            };
            if !relationship {
                continue;
            }
            if found.is_some() {
                return invalid(super::raw::Error::Ambiguous);
            }
            let value: &[u8] = attribute.value.as_ref();
            let start = (value.as_ptr() as usize).wrapping_sub(self.xml.as_ptr() as usize);
            let end = start.checked_add(value.len())?;
            if self.xml.get(start..end)?.as_ptr() != value.as_ptr() {
                return None;
            }
            found = Some(PayloadRecord {
                value: span_between(start, end).ok()?,
                attribute: attribute_kind,
                also_linked: false,
                error: None,
            });
        }
        found
    }

    fn retain(&mut self, value: &str) -> Result<TextSpan> {
        let start = self.strings.len();
        let Some(end) = start.checked_add(value.len()) else {
            return Err(Error::Limit {
                kind: crate::opened::LimitKind::Codec(crate::opened::CodecLimitKind::RetainedBytes),
                observed: usize::MAX,
                maximum: self.limits.retained_text_bytes,
            });
        };
        if end > self.limits.retained_text_bytes || end > u32::MAX as usize {
            return Err(Error::Limit {
                kind: crate::opened::LimitKind::Codec(crate::opened::CodecLimitKind::RetainedBytes),
                observed: end,
                maximum: self.limits.retained_text_bytes.min(u32::MAX as usize),
            });
        }
        self.strings
            .try_reserve(value.len())
            .map_err(|source| Error::Allocation {
                resource: "shape retained strings",
                source,
            })?;
        self.strings.push_str(value);
        Ok(TextSpan {
            start: u32::try_from(start)
                .map_err(|_err| Error::Invalid("shape string offset exceeds u32".into()))?,
            len: u32::try_from(value.len())
                .map_err(|_err| Error::Invalid("shape string length exceeds u32".into()))?,
        })
    }

    fn append_text(&mut self, value: &str) -> Result<()> {
        let Some(next) = self.retained_text.checked_add(value.len()) else {
            return Err(Error::Limit {
                kind: crate::opened::LimitKind::Codec(crate::opened::CodecLimitKind::TextBytes),
                observed: usize::MAX,
                maximum: self.limits.retained_text_bytes,
            });
        };
        if next > self.limits.retained_text_bytes {
            return Err(Error::Limit {
                kind: crate::opened::LimitKind::Codec(crate::opened::CodecLimitKind::TextBytes),
                observed: next,
                maximum: self.limits.retained_text_bytes,
            });
        }
        let active = self
            .active
            .last_mut()
            .ok_or_else(|| Error::Invalid("text appeared outside a shape".into()))?;
        let text = active.text.get_or_insert_with(String::new);
        text.try_reserve(value.len())
            .map_err(|source| Error::Allocation {
                resource: "shape decoded text",
                source,
            })?;
        text.push_str(value);
        self.retained_text = next;
        Ok(())
    }

    fn count_node(&mut self) -> Result<()> {
        let Some(nodes) = self.nodes.checked_add(1) else {
            return Err(Error::Limit {
                kind: crate::opened::LimitKind::Codec(crate::opened::CodecLimitKind::XmlNodes),
                observed: usize::MAX,
                maximum: self.limits.nodes,
            });
        };
        self.nodes = nodes;
        if self.nodes > self.limits.nodes {
            Err(Error::Limit {
                kind: crate::opened::LimitKind::Codec(crate::opened::CodecLimitKind::XmlNodes),
                observed: self.nodes,
                maximum: self.limits.nodes,
            })
        } else {
            Ok(())
        }
    }

    fn enter_depth(&self) -> Result<usize> {
        let Some(depth) = self.depth.checked_add(1) else {
            return Err(Error::Limit {
                kind: crate::opened::LimitKind::Codec(crate::opened::CodecLimitKind::XmlDepth),
                observed: usize::MAX,
                maximum: self.limits.depth,
            });
        };
        if depth > self.limits.depth {
            Err(Error::Limit {
                kind: crate::opened::LimitKind::Codec(crate::opened::CodecLimitKind::XmlDepth),
                observed: depth,
                maximum: self.limits.depth,
            })
        } else {
            Ok(depth)
        }
    }
}

const PARENT_NV_PR: u8 = 1;
const PARENT_XFRM: u8 = 1 << 1;
const PARENT_TAB_LIST: u8 = 1 << 2;
const PARENT_SHAPE_PROPERTIES: u8 = 1 << 3;
const PARENT_BLIP_FILL: u8 = 1 << 4;
const PARENT_GRAPHIC_DATA: u8 = 1 << 5;
const PARENT_GRAPHIC: u8 = 1 << 6;

/// The flags an open element contributes to its children's parent context.
fn parent_flags(namespace: &ResolveResult<'_>, local_name: &[u8]) -> u8 {
    if is_pml(namespace, local_name, b"nvPr") {
        PARENT_NV_PR
    } else if is_dml(namespace, local_name, b"xfrm") || is_pml(namespace, local_name, b"xfrm") {
        PARENT_XFRM
    } else if is_dml(namespace, local_name, b"tabLst") {
        PARENT_TAB_LIST
    } else if is_pml(namespace, local_name, b"spPr") || is_pml(namespace, local_name, b"grpSpPr") {
        PARENT_SHAPE_PROPERTIES
    } else if is_pml(namespace, local_name, b"blipFill") {
        PARENT_BLIP_FILL
    } else if is_dml(namespace, local_name, b"graphicData") {
        PARENT_GRAPHIC_DATA
    } else if is_dml(namespace, local_name, b"graphic") {
        PARENT_GRAPHIC
    } else {
        0
    }
}

/// Whether a local name may be a span or payload element a shape record
/// keeps: `xfrm`, `txBody`, `blip`, `chart`, `contentPart`, `relIds` or
/// `oleObj`. The first byte selects at most two comparisons, so other
/// elements pay one branch.
#[inline]
fn is_shape_part_name(local_name: &[u8]) -> bool {
    match local_name.first() {
        Some(b'x') => local_name == b"xfrm",
        Some(b't') => local_name == b"txBody",
        Some(b'b') => local_name == b"blip",
        Some(b'c') => local_name == b"chart" || local_name == b"contentPart",
        Some(b'r') => local_name == b"relIds",
        Some(b'o') => local_name == b"oleObj",
        _ => false,
    }
}

/// Whether a local name may close a span a shape record keeps.
#[inline]
fn is_shape_span_name(local_name: &[u8]) -> bool {
    match local_name.first() {
        Some(b'x') => local_name == b"xfrm",
        Some(b't') => local_name == b"txBody",
        _ => false,
    }
}

fn classify_shape(namespace: &ResolveResult<'_>, local_name: &[u8]) -> Option<Kind> {
    if is_pml(namespace, local_name, b"sp") {
        Some(Kind::Auto)
    } else if is_pml(namespace, local_name, b"pic") {
        Some(Kind::Picture)
    } else if is_pml(namespace, local_name, b"graphicFrame") {
        Some(Kind::Frame)
    } else if is_pml(namespace, local_name, b"grpSp") {
        Some(Kind::Group)
    } else if is_pml(namespace, local_name, b"cxnSp") {
        Some(Kind::Connector)
    } else if is_pml(namespace, local_name, b"contentPart")
        || (local_name == b"contentPart"
            && matches!(namespace, ResolveResult::Bound(Namespace(value)) if *value == P14.as_bytes() || *value == P15.as_bytes()))
    {
        Some(Kind::Content)
    } else {
        None
    }
}

fn is_shape_like_extension(namespace: &ResolveResult<'_>, local_name: &[u8]) -> bool {
    const MICROSOFT_POWERPOINT: &[u8] = b"http://schemas.microsoft.com/office/powerpoint/";
    matches!(namespace, ResolveResult::Bound(Namespace(value)) if value.starts_with(MICROSOFT_POWERPOINT))
        && matches!(
            local_name,
            b"sp" | b"pic" | b"graphicFrame" | b"grpSp" | b"cxnSp" | b"contentPart"
        )
}

// Each classifier takes the element's local name, split once per element by
// the caller, and compares the namespace only when the local name matches.
// They are always inlined: the element handlers test several per event, and
// an out-of-line call per test is a measurable share of a scene read.

#[inline(always)]
fn is_pml(namespace: &ResolveResult<'_>, local_name: &[u8], local: &[u8]) -> bool {
    local_name == local
        && matches!(namespace, ResolveResult::Bound(Namespace(value)) if *value == PML || *value == STRICT_PML)
}

#[inline(always)]
fn is_p232(namespace: &ResolveResult<'_>, local_name: &[u8], local: &[u8]) -> bool {
    local_name == local
        && matches!(namespace, ResolveResult::Bound(Namespace(value)) if *value == P232.as_bytes())
}

#[inline(always)]
fn is_dml(namespace: &ResolveResult<'_>, local_name: &[u8], local: &[u8]) -> bool {
    local_name == local
        && matches!(namespace, ResolveResult::Bound(Namespace(value)) if *value == DRAWINGML_NAMESPACE || *value == STRICT_DRAWINGML_NAMESPACE)
}

#[inline(always)]
fn is_chart(namespace: &ResolveResult<'_>, local_name: &[u8], local: &[u8]) -> bool {
    local_name == local
        && matches!(namespace, ResolveResult::Bound(Namespace(value)) if *value == DRAWINGML_CHART_NAMESPACE
            || *value == STRICT_DRAWINGML_CHART_NAMESPACE
            || *value == litchi_drawingml::chart::chartex::NAMESPACE.as_bytes())
}

#[inline(always)]
fn is_diagram(namespace: &ResolveResult<'_>, local_name: &[u8], local: &[u8]) -> bool {
    local_name == local
        && matches!(namespace, ResolveResult::Bound(Namespace(value)) if *value == DIAGRAM || *value == STRICT_DIAGRAM)
}

/// Read one `a:off`/`a:ext` coordinate, or `None` when it is absent or not
/// an `i64` lexical (`ST_Coordinate`/`ST_PositiveCoordinate`).
fn parse_coordinate(
    element: &BytesStart<'_>,
    name: &[u8],
    decoder: quick_xml::encoding::Decoder,
) -> Result<Option<i64>> {
    Ok(unqualified_attribute_value(element, name, decoder)?
        .and_then(|value| value.parse::<i64>().ok()))
}

/// The attributes of a `p:ext` owner (`CT_Extension`).
struct ExtensionOwner {
    /// The `uri` attribute after the XML Schema `token` whitespace facet, or
    /// `None` when it is absent or blank.
    uri: Option<String>,
    /// Whether the owner carries exactly one unqualified, nonblank `uri` and
    /// no other non-namespace attribute.
    conforms: bool,
}

/// Read the generic `p:ext` owner used by `CT_Extension`.
///
/// A conforming owner carries exactly one unqualified, nonempty XML Schema
/// `token` URI. Namespace declarations are source namespace context and are
/// not schema attributes. The p232 owner has no normative GUID in the local
/// Microsoft specification, so the reader and writer use the crate's stable
/// `urn:litchi:pptx:p232:phTypeExt` owner contract. Malformed attribute
/// syntax stays an XML error; schema deviations are reported through
/// [`ExtensionOwner::conforms`] for the caller to repair.
fn read_extension_owner(
    element: &BytesStart<'_>,
    decoder: quick_xml::encoding::Decoder,
) -> Result<ExtensionOwner> {
    let uri = unqualified_attribute_value(element, b"uri", decoder)?;
    let mut conforms = true;
    let mut seen_non_namespace = false;
    for attribute in element.checked_attributes() {
        let attribute = attribute.map_err(|_error| Error::Xml("malformed shape XML".into()))?;
        let key = attribute.key.as_ref();
        if key == b"xmlns" || key.starts_with(b"xmlns:") {
            continue;
        }
        if key != b"uri" || seen_non_namespace {
            conforms = false;
        }
        seen_non_namespace = true;
    }
    let uri = uri.as_deref().and_then(collapse_xsd_token);
    Ok(ExtensionOwner {
        conforms: conforms && uri.is_some(),
        uri,
    })
}

fn is_xml_whitespace(byte: &u8) -> bool {
    matches!(*byte, b' ' | b'\t' | b'\r' | b'\n')
}

/// Counts the start tags in `markup` spelled with `name`: `<` and the name
/// followed by whitespace, `>` or `/`.
fn spelled_start_tags(markup: &[u8], name: &[u8]) -> usize {
    let mut tag = Vec::with_capacity(name.len() + 1);
    tag.push(b'<');
    tag.extend_from_slice(name);
    memchr::memmem::find_iter(markup, &tag)
        .filter(|&at| {
            markup
                .get(at + tag.len())
                .is_some_and(|byte| matches!(byte, b' ' | b'\t' | b'\r' | b'\n' | b'>' | b'/'))
        })
        .count()
}

/// Whether a start tag declares or undeclares a namespace prefix.
fn declares_namespaces(element: &BytesStart<'_>) -> bool {
    let raw = element.attributes_raw();
    if !raw.windows(b"xmlns".len()).any(|window| window == b"xmlns") {
        return false;
    }
    element.unchecked_attributes().any(|attribute| {
        attribute.is_ok_and(|attribute| attribute.key.as_namespace_binding().is_some())
    })
}

/// Apply the XML Schema `token` whitespace facet.  `token` uses XML whitespace
/// (`#x20`, tab, carriage return, and line feed), replacing runs with one
/// ordinary space and trimming the ends.  The source bytes remain untouched;
/// this normalized value is only used for typed-owner recognition.
fn collapse_xsd_token(value: &str) -> Option<String> {
    let mut collapsed = String::new();
    let mut pending_space = false;
    for character in value.chars() {
        if matches!(character, ' ' | '\t' | '\r' | '\n') {
            if !collapsed.is_empty() {
                pending_space = true;
            }
            continue;
        }
        if pending_space {
            collapsed.push(' ');
            pending_space = false;
        }
        collapsed.push(character);
    }
    (!collapsed.is_empty()).then_some(collapsed)
}

/// Return whether a p232 element has an attribute other than an XML namespace
/// declaration. Namespace declarations are part of the source namespace
/// context and are therefore not schema attributes on the typed p232 tokens.
fn has_forbidden_attribute(
    element: &BytesStart<'_>,
    _decoder: quick_xml::encoding::Decoder,
) -> Result<bool> {
    for attribute in element.checked_attributes() {
        let attribute = attribute.map_err(|_error| Error::Xml("malformed shape XML".into()))?;
        let key = attribute.key.as_ref();
        if key == b"xmlns" || key.starts_with(b"xmlns:") {
            continue;
        }
        return Ok(true);
    }
    Ok(false)
}

/// A compact span from two byte offsets of the processed owner.
#[inline(always)]
fn span_between(start: usize, end: usize) -> Result<Span> {
    let len = end
        .checked_sub(start)
        .ok_or_else(|| Error::Invalid("shape element ends before it starts".into()))?;
    Ok(Span {
        start: u32::try_from(start)
            .map_err(|_err| Error::Invalid("shape offset exceeds the compact u32 domain".into()))?,
        len: u32::try_from(len)
            .map_err(|_err| Error::Invalid("shape length exceeds the compact u32 domain".into()))?,
    })
}

fn position(reader: &NsReader<&[u8]>, origin: ReaderOrigin) -> Result<usize> {
    origin
        .offset(reader.buffer_position())
        .ok_or_else(|| Error::Invalid("shape XML position does not fit usize".into()))
}

/// Whether the source has no markup compatibility through the end of its
/// `cSld` element, the owner of the shape tree: the markup-compatibility
/// namespace must be declared before any use, so a prefix that never names
/// it (directly or through character references) cannot select a branch,
/// ignore content or require understanding inside the scene.
fn scene_prefix_unchanged(source: &[u8], _processed: &[u8]) -> bool {
    const MCE: &[u8] = b"schemas.openxmlformats.org/markup-compatibility/2006";
    let Some(end) = csld_end(source) else {
        return false;
    };
    let prefix = &source[..end];
    !prefix.windows(MCE.len()).any(|window| window == MCE)
        && !litchi_ooxml_common::mce::binds_namespace_by_reference(prefix)
}

/// The offset just past the last `</cSld>` or `</prefix:cSld>` end tag.
fn csld_end(xml: &[u8]) -> Option<usize> {
    const LOCAL: &[u8] = b"cSld>";
    let mut search = xml.len();
    while let Some(at) = xml[..search]
        .windows(LOCAL.len())
        .rposition(|window| window == LOCAL)
    {
        let open = xml[..at].iter().rposition(|byte| *byte == b'<')?;
        let name = &xml[open + 1..at];
        if let Some(prefix) = name.strip_prefix(b"/") {
            let qualified = prefix.is_empty()
                || (prefix.ends_with(b":")
                    && prefix[..prefix.len() - 1].iter().all(|byte| {
                        byte.is_ascii_alphanumeric() || matches!(byte, b'_' | b'-' | b'.')
                    }));
            if qualified {
                return Some(at + LOCAL.len());
            }
        }
        search = at;
    }
    None
}
