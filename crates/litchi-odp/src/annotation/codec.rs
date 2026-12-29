//! Bounded presentation annotation scanning and span-preserving XML edits.

mod comment;
use super::model::{Anchor, Info, Position};
use super::package::rebuild;
use super::validation::{
    MAX_ANNOTATIONS, MAX_EVENTS, MAX_FRAGMENT_BYTES, MAX_XML_BYTES, bounds, invalid,
    validate_anchor, validate_annotation,
};
use crate::attributes::Bindings;
use crate::core::OwnedPackage;
use crate::scene::Fragment;
use litchi_core::{Error, Result};
use litchi_odf_common::annotation::{Annotation, Builder};
use litchi_odf_common::{XmlStreamLimits, namespace::OFFICEOOONS};
use quick_xml::XmlVersion;
use quick_xml::events::{BytesStart, Event};
use quick_xml::name::{Namespace, ResolveResult};
use quick_xml::reader::NsReader;
use std::collections::{BTreeMap, HashSet};

const OFFICE_NS: &[u8] = b"urn:oasis:names:tc:opendocument:xmlns:office:1.0";
const DRAW_NS: &[u8] = b"urn:oasis:names:tc:opendocument:xmlns:drawing:1.0";
const OFFICE: &str = "urn:oasis:names:tc:opendocument:xmlns:office:1.0";
const TEXT: &str = "urn:oasis:names:tc:opendocument:xmlns:text:1.0";
const TABLE: &str = "urn:oasis:names:tc:opendocument:xmlns:table:1.0";
const DRAW: &str = "urn:oasis:names:tc:opendocument:xmlns:drawing:1.0";
const SVG: &str = "urn:oasis:names:tc:opendocument:xmlns:svg-compatible:1.0";
const DC: &str = "http://purl.org/dc/elements/1.1/";
const META: &str = "urn:oasis:names:tc:opendocument:xmlns:meta:1.0";
const XLINK: &str = "http://www.w3.org/1999/xlink";
const LOEXT: &str = "urn:org:documentfoundation:names:experimental:office:xmlns:loext:1.0";

#[derive(Clone)]
struct Span {
    start: usize,
    end: usize,
    close_start: Option<usize>,
    qname: String,
}

#[derive(Clone)]
struct Site {
    position: Position,
    span: Span,
}

struct Record {
    open_end: usize,
    children: Vec<std::ops::Range<usize>>,
    span: Span,
    annotation: Annotation,
    position: Position,
}

struct Scan {
    records: Vec<Record>,
    sites: Vec<Site>,
}

enum FrameKind {
    Page { site: usize, index: usize },
    Shape { site: usize },
    Annotation { record: usize },
    Other,
}

struct Frame {
    kind: FrameKind,
    namespace_changes: Vec<(String, Option<String>)>,
}

struct ActiveBuilder {
    record: usize,
    builder: Builder,
}

pub(super) struct Edit {
    pub(super) start: usize,
    pub(super) end: usize,
    pub(super) replacement: String,
}

#[derive(Clone, Copy, PartialEq, Eq)]
enum NamespaceKind {
    Office,
    Draw,
    Other,
}

/// Read annotations in document order.
pub(crate) fn annotations(content: &str, limits: &XmlStreamLimits) -> Result<Vec<Info>> {
    let scan = scan(content, limits)?;
    scan.records
        .into_iter()
        .enumerate()
        .map(|(index, record)| {
            Ok(Info {
                index,
                annotation: record.annotation,
                anchor: anchor(record.position),
            })
        })
        .collect()
}

/// Find a named annotation without exposing physical XML locations.
pub(crate) fn find(content: &str, name: &str, limits: &XmlStreamLimits) -> Result<Option<Info>> {
    if name.is_empty() {
        return invalid("annotation name cannot be empty");
    }
    Ok(annotations(content, limits)?
        .into_iter()
        .find(|item| item.annotation.name() == Some(name)))
}

/// All comment splices in a scene edit use the same source offsets.
pub(crate) struct Comments<'a> {
    xml: &'a str,
    limits: &'a XmlStreamLimits,
    parsed: Option<Box<Scan>>,
}

impl<'a> Comments<'a> {
    pub(crate) fn new(xml: &'a str, limits: &'a XmlStreamLimits) -> Self {
        Self {
            xml,
            limits,
            parsed: None,
        }
    }

    /// Replace known fields independently so opaque children and unedited
    /// metadata keep their source bytes.
    pub(crate) fn splice(
        &mut self,
        page: usize,
        index: Option<usize>,
        annotations: &[Annotation],
    ) -> Result<Vec<(std::ops::Range<usize>, Fragment)>> {
        let xml = self.xml;
        let limits = self.limits;
        let parsed = match &mut self.parsed {
            Some(parsed) => parsed,
            None => {
                let mut parsed = scan(xml, limits)?;
                // structural_kind assigns page indices in opening tag order.
                parsed
                    .sites
                    .retain(|s| matches!(s.position, Position::Page { .. }));
                self.parsed.insert(Box::new(parsed))
            },
        };
        comment_splice(parsed, xml, page, index, annotations, limits)
    }
}

fn comment_splice(
    parsed: &Scan,
    xml: &str,
    page: usize,
    index: Option<usize>,
    annotations: &[Annotation],
    limits: &XmlStreamLimits,
) -> Result<Vec<(std::ops::Range<usize>, Fragment)>> {
    if let Some(i) = index {
        return parsed
            .records
            .get(i)
            .ok_or_else(|| bounds(i, parsed.records.len()))?
            .patch(xml, &annotations[0], limits);
    }
    let mut fragment = String::new();
    for annotation in annotations {
        validate_new_name(parsed, annotation.name())?;
        fragment.push_str(&serialize_like(annotation, limits, parsed.records.first())?);
    }
    let site = parsed.sites.get(page).ok_or_else(|| {
        invalid_error(format!(
            "presentation annotation anchor {:?} was not found",
            Position::Page { index: page }
        ))
    })?;
    if let Some(at) = site.span.close_start {
        return Ok(vec![(at..at, Fragment::Markup(fragment))]);
    }
    let range = site.span.start..site.span.end;
    let open = xml[range.clone()]
        .strip_suffix("/>")
        .ok_or_else(|| invalid_error("invalid empty presentation anchor"))?;
    Ok(vec![(
        range,
        Fragment::Markup(format!("{open}>{fragment}</{}>", site.span.qname)),
    )])
}

/// Add an annotation at a validated page or shape anchor.
pub(crate) fn add(
    package: &OwnedPackage,
    content: &str,
    anchor: &Anchor,
    annotation: &Annotation,
    limits: &XmlStreamLimits,
) -> Result<(Vec<u8>, usize)> {
    validate_anchor(anchor)?;
    validate_annotation(annotation)?;
    let parsed = scan(content, limits)?;
    validate_new_name(&parsed, annotation.name())?;
    let site = site_for(&parsed, anchor.position())?;
    let fragment = serialize_like(annotation, limits, parsed.records.first())?;
    let updated = insert_child(content, site, &fragment)?;
    let index = parsed
        .records
        .iter()
        .filter(|record| record.span.start < site.span.end)
        .count();
    if scan(&updated, limits)?.records.len() != parsed.records.len() + 1 {
        return invalid("added ODP annotation is missing");
    }
    rebuild(package, &updated).map(|bytes| (bytes, index))
}

/// Replace one annotation body while retaining its page/shape anchor.
pub(crate) fn replace(
    package: &OwnedPackage,
    content: &str,
    index: usize,
    annotation: &Annotation,
    limits: &XmlStreamLimits,
) -> Result<Vec<u8>> {
    validate_annotation(annotation)?;
    let parsed = scan(content, limits)?;
    let record = parsed
        .records
        .get(index)
        .ok_or_else(|| bounds(index, parsed.records.len()))?;
    if record.annotation == *annotation {
        return Ok(package.as_bytes().to_vec());
    }
    validate_new_name_except(&parsed, annotation.name(), index)?;
    let updated = apply_edits(
        content,
        vec![Edit {
            start: record.span.start,
            end: record.span.end,
            replacement: serialize_like(annotation, limits, Some(record))?,
        }],
    )?;
    if scan(&updated, limits)?.records.len() != parsed.records.len() {
        return invalid("replaced ODP annotation is missing");
    }
    rebuild(package, &updated)
}

/// Remove one annotation atomically.
pub(crate) fn remove(
    package: &OwnedPackage,
    content: &str,
    index: usize,
    limits: &XmlStreamLimits,
) -> Result<Vec<u8>> {
    let parsed = scan(content, limits)?;
    let record = parsed
        .records
        .get(index)
        .ok_or_else(|| bounds(index, parsed.records.len()))?;
    let updated = apply_edits(
        content,
        vec![Edit {
            start: record.span.start,
            end: record.span.end,
            replacement: String::new(),
        }],
    )?;
    scan(&updated, limits)?;
    rebuild(package, &updated)
}

fn anchor(position: Position) -> Anchor {
    Anchor::from_position(position)
}

fn scan(xml: &str, limits: &XmlStreamLimits) -> Result<Scan> {
    if u64::try_from(xml.len()).unwrap_or(u64::MAX) > limits.max_bytes()
        || xml.len() > MAX_XML_BYTES
    {
        return invalid("presentation content.xml exceeds the annotation size limit");
    }

    let mut reader = NsReader::from_str(xml);
    reader.config_mut().trim_text(false);
    reader.config_mut().check_end_names = true;
    let mut buffer = Vec::new();
    let mut frames = Vec::<Frame>::new();
    let mut namespaces = BTreeMap::new();
    let mut builders = Vec::<ActiveBuilder>::new();
    let mut records = Vec::<Record>::new();
    let mut sites = Vec::<Site>::new();
    let mut next_page = 0usize;
    let mut events = 0usize;
    let mut attributes = 0usize;

    loop {
        let start = position(&reader)?;
        let (namespace, event) = {
            let (resolved, event) = reader
                .read_resolved_event_into(&mut buffer)
                .map_err(|error| invalid_error(format!("invalid presentation XML: {error}")))?;
            (namespace(&resolved), event.into_owned())
        };
        let end = position(&reader)?;
        check_event_budget(&event, start, end, &mut attributes, limits)?;
        events = events
            .checked_add(1)
            .ok_or_else(|| invalid_error("presentation XML event count overflow"))?;
        if events > MAX_EVENTS.min(limits.max_events()) {
            return invalid("presentation XML exceeds the event limit");
        }
        if let Some(Frame {
            kind: FrameKind::Annotation { record },
            ..
        }) = frames.last()
            && matches!(event, Event::Start(_) | Event::Empty(_))
        {
            records[*record].children.push(start..end);
        }
        match event {
            Event::Start(element) => {
                let changes =
                    apply_namespace_declarations(&element, reader.decoder(), &mut namespaces)?;
                let local = element.local_name();
                let top_level_annotation = namespace == NamespaceKind::Office
                    && local.as_ref() == b"annotation"
                    && builders.is_empty();

                if top_level_annotation {
                    if records.len() >= MAX_ANNOTATIONS {
                        return invalid("presentation exceeds the annotation limit");
                    }
                    let position = current_position(&frames, &sites)?;
                    let record = records.len();
                    records.push(Record {
                        open_end: end,
                        children: Vec::new(),
                        span: Span {
                            start,
                            end: 0,
                            close_start: None,
                            qname: qname(element.name().as_ref())?,
                        },
                        annotation: Annotation::default(),
                        position,
                    });
                    builders.push(ActiveBuilder {
                        record,
                        builder: Builder::new(
                            &element,
                            reader.decoder(),
                            namespaces.clone(),
                            limits,
                        )?,
                    });
                    frames.push(Frame {
                        kind: FrameKind::Annotation { record },
                        namespace_changes: changes,
                    });
                } else {
                    for active in &mut builders {
                        active.builder.start(&element, reader.decoder())?;
                    }
                    let kind = if builders.is_empty() {
                        structural_kind(
                            &reader,
                            &element,
                            namespace,
                            start,
                            end,
                            false,
                            &mut sites,
                            &mut next_page,
                            &frames,
                        )?
                    } else {
                        FrameKind::Other
                    };
                    frames.push(Frame {
                        kind,
                        namespace_changes: changes,
                    });
                }
                if frames.len() > 256.min(limits.max_depth()) {
                    return invalid("presentation XML nesting exceeds the safety limit");
                }
            },
            Event::Empty(element) => {
                let changes =
                    apply_namespace_declarations(&element, reader.decoder(), &mut namespaces)?;
                let local = element.local_name();
                let top_level_annotation = namespace == NamespaceKind::Office
                    && local.as_ref() == b"annotation"
                    && builders.is_empty();
                if top_level_annotation {
                    if records.len() >= MAX_ANNOTATIONS {
                        return invalid("presentation exceeds the annotation limit");
                    }
                    let position = current_position(&frames, &sites)?;
                    let builder =
                        Builder::new(&element, reader.decoder(), namespaces.clone(), limits)?;
                    records.push(Record {
                        open_end: end,
                        children: Vec::new(),
                        span: Span {
                            start,
                            end,
                            close_start: None,
                            qname: qname(element.name().as_ref())?,
                        },
                        annotation: builder.finish()?,
                        position,
                    });
                } else {
                    for active in &mut builders {
                        active.builder.empty(&element, reader.decoder())?;
                    }
                    if builders.is_empty() {
                        structural_kind(
                            &reader,
                            &element,
                            namespace,
                            start,
                            end,
                            true,
                            &mut sites,
                            &mut next_page,
                            &frames,
                        )?;
                    }
                }
                restore_namespaces(changes, &mut namespaces);
            },
            Event::End(_element) => {
                let frame = frames
                    .pop()
                    .ok_or_else(|| invalid_error("presentation XML depth underflow"))?;
                match frame.kind {
                    FrameKind::Annotation { record } => {
                        let active = builders
                            .pop()
                            .ok_or_else(|| invalid_error("missing annotation builder"))?;
                        if active.record != record {
                            return invalid("mismatched presentation annotation builder");
                        }
                        records[record].span.end = end;
                        records[record].span.close_start = Some(start);
                        records[record].annotation = active.builder.finish()?;
                    },
                    kind
                    @ (FrameKind::Page { .. } | FrameKind::Shape { .. } | FrameKind::Other) => {
                        for active in &mut builders {
                            active.builder.end_element()?;
                        }
                        if let Some(Frame {
                            kind: FrameKind::Annotation { record },
                            ..
                        }) = frames.last()
                            && let Some(child) = records[*record].children.last_mut()
                        {
                            child.end = end;
                        }
                        finish_site(&kind, start, end, &mut sites);
                    },
                }
                restore_namespaces(frame.namespace_changes, &mut namespaces);
            },
            Event::Text(value) => {
                for active in &mut builders {
                    active.builder.text(&value)?;
                }
            },
            Event::CData(value) => {
                for active in &mut builders {
                    active.builder.cdata(&value)?;
                }
            },
            Event::GeneralRef(value) => {
                for active in &mut builders {
                    active.builder.reference(&value)?;
                }
            },
            Event::DocType(_) => return invalid("DOCTYPE is not allowed in presentation XML"),
            Event::Eof => break,
            Event::Comment(_) | Event::Decl(_) | Event::PI(_) => {},
        }
        buffer.clear();
    }

    if !frames.is_empty() || !builders.is_empty() {
        return invalid("unterminated presentation XML");
    }
    validate_record_names(&records)?;
    sites.sort_by_key(|site| site.span.start);
    Ok(Scan { records, sites })
}

fn check_event_budget(
    event: &Event<'_>,
    start: usize,
    end: usize,
    attributes: &mut usize,
    limits: &XmlStreamLimits,
) -> Result<()> {
    let token_bytes = end
        .checked_sub(start)
        .ok_or_else(|| invalid_error("presentation XML token position overflow"))?;
    if token_bytes > limits.max_token_bytes() {
        return invalid("presentation XML token exceeds the limit");
    }
    if let Event::Start(element) | Event::Empty(element) = event {
        for attribute in element.attributes().with_checks(true) {
            attribute.map_err(|error| {
                invalid_error(format!("invalid presentation XML attribute: {error}"))
            })?;
            *attributes = (*attributes)
                .checked_add(1)
                .ok_or_else(|| invalid_error("presentation XML attribute count overflow"))?;
            if *attributes > limits.max_attributes() {
                return invalid("presentation XML exceeds the attribute limit");
            }
        }
    }
    Ok(())
}

fn structural_kind(
    reader: &NsReader<&[u8]>,
    element: &BytesStart<'_>,
    namespace: NamespaceKind,
    start: usize,
    end: usize,
    empty: bool,
    sites: &mut Vec<Site>,
    next_page: &mut usize,
    frames: &[Frame],
) -> Result<FrameKind> {
    let local_name = element.local_name();
    let local = local_name.as_ref();
    if namespace == NamespaceKind::Draw && local == b"page" {
        let page = *next_page;
        *next_page = next_page
            .checked_add(1)
            .ok_or_else(|| invalid_error("presentation page index overflow"))?;
        let site = push_site(
            sites,
            Position::Page { index: page },
            start,
            end,
            empty,
            element,
        )?;
        return Ok(FrameKind::Page { site, index: page });
    }
    if namespace == NamespaceKind::Draw
        && local != b"page"
        && current_page(frames).is_some()
        && let Some(name) = attribute(reader, element, DRAW_NS, b"name")?
    {
        let page_index = current_page(frames)
            .ok_or_else(|| invalid_error("presentation shape is outside a draw:page"))?;
        let site = push_site(
            sites,
            Position::Shape { page_index, name },
            start,
            end,
            empty,
            element,
        )?;
        return Ok(FrameKind::Shape { site });
    }
    Ok(FrameKind::Other)
}

fn current_page(frames: &[Frame]) -> Option<usize> {
    frames.iter().rev().find_map(|frame| {
        if let FrameKind::Page { index, .. } = frame.kind {
            Some(index)
        } else {
            None
        }
    })
}

fn current_position(frames: &[Frame], sites: &[Site]) -> Result<Position> {
    for frame in frames.iter().rev() {
        match frame.kind {
            FrameKind::Shape { site } | FrameKind::Page { site, .. } => {
                return sites
                    .get(site)
                    .map(|found_site| found_site.position.clone())
                    .ok_or_else(|| invalid_error("presentation annotation site disappeared"));
            },
            FrameKind::Annotation { .. } | FrameKind::Other => {},
        }
    }
    invalid("presentation annotation is outside a draw:page")
}

fn push_site(
    sites: &mut Vec<Site>,
    position: Position,
    start: usize,
    end: usize,
    empty: bool,
    element: &BytesStart<'_>,
) -> Result<usize> {
    let index = sites.len();
    sites.push(Site {
        position,
        span: Span {
            start,
            end: if empty { end } else { 0 },
            close_start: None,
            qname: qname(element.name().as_ref())?,
        },
    });
    Ok(index)
}

fn finish_site(kind: &FrameKind, close_start: usize, end: usize, sites: &mut [Site]) {
    let site_index = match kind {
        FrameKind::Page { site, .. } | FrameKind::Shape { site } => Some(*site),
        FrameKind::Annotation { .. } | FrameKind::Other => None,
    };
    if let Some(site) = site_index
        && let Some(target) = sites.get_mut(site)
    {
        target.span.end = end;
        target.span.close_start = Some(close_start);
    }
}

fn site_for<'a>(scan: &'a Scan, position: &Position) -> Result<&'a Site> {
    let mut matches = scan.sites.iter().filter(|site| &site.position == position);
    let site = matches.next().ok_or_else(|| {
        invalid_error(format!(
            "presentation annotation anchor {position:?} was not found"
        ))
    })?;
    if matches.next().is_some() {
        return invalid("presentation annotation anchor is ambiguous");
    }
    Ok(site)
}

fn validate_record_names(records: &[Record]) -> Result<()> {
    let mut names = HashSet::new();
    for record in records {
        if let Some(name) = record.annotation.name()
            && !names.insert(name.to_string())
        {
            return invalid(format!("duplicate annotation name '{name}'"));
        }
    }
    Ok(())
}

fn validate_new_name(scan: &Scan, name: Option<&str>) -> Result<()> {
    validate_new_name_except(scan, name, usize::MAX)
}

fn validate_new_name_except(scan: &Scan, name: Option<&str>, except: usize) -> Result<()> {
    let Some(new_name) = name else { return Ok(()) };
    if new_name.is_empty() {
        return invalid("annotation office:name cannot be empty");
    }
    if scan
        .records
        .iter()
        .enumerate()
        .any(|(index, record)| index != except && record.annotation.name() == Some(new_name))
    {
        return invalid(format!("duplicate annotation name '{new_name}'"));
    }
    Ok(())
}

// The shared writer emits office:annotation. Preserve the producer's
// namespace on replacements and use the same dialect for new comments.
fn serialize_like(
    annotation: &Annotation,
    limits: &XmlStreamLimits,
    model: Option<&Record>,
) -> Result<String> {
    let mut xml = serialize(annotation, limits)?;
    let name = model.map_or("office:annotation", |r| r.span.qname.as_str());
    let prefix = name.split_once(':').map_or("", |(p, _)| p);
    let uri = model
        .and_then(|r| r.annotation.namespaces().get(prefix))
        .map_or(OFFICE, String::as_str);
    // The serialized children may need the old annotation prefix for
    // Dublin Core, SVG or text. Reserve the element's name after writing them.
    let mut scope = Bindings::default();
    scope.enter(
        &xml[..=xml
            .find('>')
            .ok_or_else(|| invalid_error("missing annotation tag"))?],
    );
    let prefix = scope.available(prefix, uri);
    let (name, binding) = if prefix.is_empty() {
        ("annotation".to_owned(), "xmlns".to_owned())
    } else {
        (format!("{prefix}:annotation"), format!("xmlns:{prefix}"))
    };
    let needs_binding = scope.uri(&prefix) != Some(uri);
    let end = xml.len() - "office:annotation>".len();
    xml.replace_range(end..xml.len() - 1, &name);
    xml.replace_range(1..1 + "office:annotation".len(), &name);
    if needs_binding {
        xml.insert_str(1 + name.len(), &format!(r#" {binding}="{uri}""#));
    }
    Ok(xml)
}

pub(super) fn serialize(annotation: &Annotation, limits: &XmlStreamLimits) -> Result<String> {
    let mut annotated = annotation.clone();
    for (prefix, uri) in [
        ("office", OFFICE),
        ("text", TEXT),
        ("table", TABLE),
        ("draw", DRAW),
        ("svg", SVG),
        ("dc", DC),
        ("meta", META),
        ("xlink", XLINK),
        ("loext", LOEXT),
    ] {
        annotated.set_namespace(prefix, uri)?;
    }
    validate_annotation(&annotated)?;
    let mut output = String::new();
    annotated.write_xml(&mut output, limits)?;
    if output.len() > MAX_FRAGMENT_BYTES
        || u64::try_from(output.len()).unwrap_or(u64::MAX) > limits.max_bytes()
    {
        return invalid("annotation XML exceeds the fragment size limit");
    }
    Ok(output)
}

fn insert_child(xml: &str, site: &Site, fragment: &str) -> Result<String> {
    let edit = if let Some(close) = site.span.close_start {
        Edit {
            start: close,
            end: close,
            replacement: fragment.to_string(),
        }
    } else {
        let raw = xml
            .get(site.span.start..site.span.end)
            .ok_or_else(|| invalid_error("invalid empty presentation anchor span"))?;
        let slash = raw
            .rfind("/>")
            .ok_or_else(|| invalid_error("invalid empty presentation anchor"))?;
        Edit {
            start: site.span.start,
            end: site.span.end,
            replacement: format!("{}>{}</{}>", &raw[..slash], fragment, site.span.qname),
        }
    };
    apply_edits(xml, vec![edit])
}

pub(super) fn apply_edits(xml: &str, mut edits: Vec<Edit>) -> Result<String> {
    edits.sort_by(|left, right| right.start.cmp(&left.start).then(right.end.cmp(&left.end)));
    let mut output = xml.to_string();
    let mut previous_start = xml.len();
    for edit in edits {
        if edit.start > edit.end
            || edit.end > xml.len()
            || edit.end > previous_start
            || !xml.is_char_boundary(edit.start)
            || !xml.is_char_boundary(edit.end)
        {
            return invalid("overlapping or invalid presentation XML edit");
        }
        output.replace_range(edit.start..edit.end, &edit.replacement);
        previous_start = edit.start;
    }
    Ok(output)
}

fn apply_namespace_declarations(
    element: &BytesStart<'_>,
    decoder: quick_xml::Decoder,
    namespaces: &mut BTreeMap<String, String>,
) -> Result<Vec<(String, Option<String>)>> {
    let mut changes = Vec::new();
    for raw_attribute in element.attributes() {
        let attribute = raw_attribute
            .map_err(|error| invalid_error(format!("invalid presentation namespace: {error}")))?;
        let raw = qname(attribute.key.as_ref())?;
        let namespace_prefix = if raw == "xmlns" {
            Some(String::new())
        } else {
            raw.strip_prefix("xmlns:").map(str::to_string)
        };
        let Some(prefix) = namespace_prefix else {
            continue;
        };
        let value = attribute
            .decoded_and_normalized_value(XmlVersion::Explicit1_0, decoder)
            .map_err(|error| {
                invalid_error(format!("invalid presentation namespace value: {error}"))
            })?
            .into_owned();
        let previous = namespaces.insert(prefix.clone(), value);
        changes.push((prefix, previous));
    }
    Ok(changes)
}

fn restore_namespaces(
    changes: Vec<(String, Option<String>)>,
    namespaces: &mut BTreeMap<String, String>,
) {
    for (prefix, previous) in changes.into_iter().rev() {
        if let Some(previous_value) = previous {
            namespaces.insert(prefix, previous_value);
        } else {
            namespaces.remove(&prefix);
        }
    }
}

fn attribute(
    reader: &NsReader<&[u8]>,
    element: &BytesStart<'_>,
    expected_namespace: &[u8],
    expected_local: &[u8],
) -> Result<Option<String>> {
    let mut result = None;
    for raw_attribute in element.attributes() {
        let raw = raw_attribute
            .map_err(|error| invalid_error(format!("invalid presentation attribute: {error}")))?;
        let (namespace, local) = reader.resolver().resolve_attribute(raw.key);
        if matches!(namespace, ResolveResult::Bound(Namespace(value)) if *value == *expected_namespace)
            && local.as_ref() == expected_local
        {
            if result.is_some() {
                return invalid("duplicate expanded presentation anchor attribute");
            }
            result = Some(
                raw.decoded_and_normalized_value(XmlVersion::Implicit1_0, reader.decoder())
                    .map_err(|error| {
                        invalid_error(format!("invalid presentation attribute value: {error}"))
                    })?
                    .into_owned(),
            );
        }
    }
    Ok(result)
}

fn namespace(resolved: &ResolveResult<'_>) -> NamespaceKind {
    match resolved {
        ResolveResult::Bound(Namespace(namespace))
            if *namespace == OFFICE_NS || *namespace == OFFICEOOONS.as_bytes() =>
        {
            NamespaceKind::Office
        },
        ResolveResult::Bound(Namespace(namespace)) if *namespace == DRAW_NS => NamespaceKind::Draw,
        ResolveResult::Unbound | ResolveResult::Bound(_) | ResolveResult::Unknown(_) => {
            NamespaceKind::Other
        },
    }
}

fn position(reader: &NsReader<&[u8]>) -> Result<usize> {
    usize::try_from(reader.buffer_position())
        .map_err(|_err| invalid_error("presentation XML position overflow"))
}

fn qname(value: &[u8]) -> Result<String> {
    std::str::from_utf8(value)
        .map(str::to_string)
        .map_err(|_err| invalid_error("invalid presentation qualified name"))
}

fn invalid_error(message: impl Into<String>) -> Error {
    Error::InvalidFormat(message.into())
}
