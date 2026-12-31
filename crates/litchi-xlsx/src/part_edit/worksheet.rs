//! Worksheet XML layout and namespace-aware insertion.

use crate::error::{Error, Result, invalid};
use litchi_core::xml::ReaderOrigin;

/// The direct children of `worksheet`, in ECMA-376 `CT_Worksheet` order.
pub(crate) const WORKSHEET_CHILDREN: &[&[u8]] = &[
    b"sheetPr",
    b"dimension",
    b"sheetViews",
    b"sheetFormatPr",
    b"cols",
    b"sheetData",
    b"sheetCalcPr",
    b"sheetProtection",
    b"protectedRanges",
    b"scenarios",
    b"autoFilter",
    b"sortState",
    b"dataConsolidate",
    b"customSheetViews",
    b"mergeCells",
    b"phoneticPr",
    b"conditionalFormatting",
    b"dataValidations",
    b"hyperlinks",
    b"printOptions",
    b"pageMargins",
    b"pageSetup",
    b"headerFooter",
    b"rowBreaks",
    b"colBreaks",
    b"customProperties",
    b"cellWatches",
    b"ignoredErrors",
    b"smartTags",
    b"drawing",
    b"legacyDrawing",
    b"legacyDrawingHF",
    b"picture",
    b"oleObjects",
    b"controls",
    b"webPublishItems",
    b"tableParts",
    b"extLst",
];

const RELATIONSHIP_NS: &str = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
const STRICT_RELATIONSHIP_NS: &str = "http://purl.oclc.org/ooxml/officeDocument/relationships";
const STRICT_MAIN_NS: &[u8] = b"http://purl.oclc.org/ooxml/spreadsheetml/main";

/// Check expanded names before passing selected spans to a lexical splicer.
/// The reader keeps namespace declaration values in their source spelling.
/// A reference in a selected binding is therefore refused if unresolved.
pub(crate) fn core_edit_names(xml: &[u8], selected: &[&[u8]]) -> Result<Option<String>> {
    use litchi_ooxml_common::xml::attributes::BytesStartExt as _;
    use quick_xml::{NsReader, XmlVersion, events::Event, name::ResolveResult};
    let refused = || {
        Error::refused(
            litchi_core::edit::RefusalKind::UnsupportedContent,
            "edit_worksheet",
            "cannot establish an unambiguous worksheet element or relationship",
        )
    };
    let mut reader = NsReader::from_reader(xml);
    let mut relationship = None;
    let mut depth = 0usize;
    let mut alternate = None;
    loop {
        let (namespace, event) = reader.read_resolved_event().map_err(|_error| refused())?;
        let start = matches!(event, Event::Start(_));
        match event {
            Event::Empty(tag) | Event::Start(tag) => {
                let local = tag.local_name();
                let name = local.as_ref();
                if name == b"AlternateContent" && start && alternate.is_none() {
                    alternate = Some(depth);
                }
                if depth == 0 || selected.contains(&name) {
                    let ResolveResult::Bound(ns) = namespace else {
                        return Err(refused());
                    };
                    if alternate.is_some()
                        || !matches!(
                            ns.as_ref(),
                            b"http://schemas.openxmlformats.org/spreadsheetml/2006/main"
                                | STRICT_MAIN_NS
                        )
                    {
                        return Err(refused());
                    }
                    if matches!(name, b"drawing" | b"legacyDrawing") {
                        if depth != 1 || relationship.is_some() {
                            return Err(refused());
                        }
                        for attr in tag.checked_attributes() {
                            let attr = attr.map_err(|_error| refused())?;
                            let (ns, key) = reader.resolver().resolve_attribute(attr.key);
                            if key.as_ref() != b"id" {
                                continue;
                            }
                            let ResolveResult::Bound(ns) = ns else {
                                return Err(refused());
                            };
                            if relationship.is_some()
                                || !(ns.as_ref() == RELATIONSHIP_NS.as_bytes()
                                    || ns.as_ref() == STRICT_RELATIONSHIP_NS.as_bytes())
                            {
                                return Err(refused());
                            }
                            relationship = Some(
                                attr.decoded_and_normalized_value(
                                    XmlVersion::Implicit1_0,
                                    reader.decoder(),
                                )
                                .map_err(|_error| refused())?
                                .into_owned(),
                            );
                        }
                        if relationship.is_none() {
                            return Err(refused());
                        }
                    }
                }
                depth += usize::from(start);
            },
            Event::End(_) => {
                depth = depth.checked_sub(1).ok_or_else(refused)?;
                if alternate == Some(depth) {
                    alternate = None;
                }
            },
            Event::Eof if depth == 0 => return Ok(relationship),
            Event::Eof | Event::DocType(_) => return Err(refused()),
            _ => {},
        }
    }
}

/// One direct child of a worksheet root: its local name, its byte span and
/// its `r:id` (any prefix bound to a relationships namespace).
#[derive(Debug, Clone)]
pub(crate) struct WorksheetChild {
    pub(crate) name: Vec<u8>,
    pub(crate) span: std::ops::Range<usize>,
    pub(crate) relationship_id: Option<String>,
}

/// The layout of a worksheet part's direct children.
#[derive(Debug)]
pub(crate) struct WorksheetLayout {
    /// The root element's prefix with its colon (`x:`), or empty.
    pub(crate) prefix: String,
    /// Whether the root binds the Strict main namespace.
    pub(crate) strict: bool,
    pub(crate) children: Vec<WorksheetChild>,
    /// The offset of the root's end tag.
    pub(crate) root_close: usize,
}

impl WorksheetLayout {
    /// Scan a worksheet part. Markup-compatibility branches among the direct
    /// children are refused: their effective content cannot be spliced.
    pub(crate) fn scan(xml: &[u8]) -> Result<Self> {
        Self::scan_with_controls(xml, false)
    }

    /// Worksheet settings precede form controls. Leave a compatibility block
    /// holding only controls intact, and use its schema position for insertion.
    pub(crate) fn for_settings(xml: &[u8]) -> Result<Self> {
        Self::scan_with_controls(xml, true)
    }

    fn scan_with_controls(xml: &[u8], allow_controls: bool) -> Result<Self> {
        let mut controls_branch = false;
        use quick_xml::events::Event;
        let origin = ReaderOrigin::of(xml);
        let mut reader = quick_xml::Reader::from_reader(xml);
        reader.config_mut().check_end_names = true;
        let mut depth = 0usize;
        let mut prefix = String::new();
        let mut strict = false;
        let mut children = Vec::new();
        let mut open: Option<(Vec<u8>, usize, Option<String>)> = None;
        loop {
            let start = position(&reader, origin)?;
            let event = reader
                .read_event()
                .map_err(|error| invalid(format!("worksheet markup: {error}")))?;
            let end = position(&reader, origin)?;
            let (element, empty) = match event {
                Event::Start(element) => (Some(element), false),
                Event::Empty(element) => (Some(element), true),
                other => {
                    match other {
                        Event::End(_) => {
                            depth = depth.saturating_sub(1);
                            if depth == 1 {
                                controls_branch = false;
                            }
                            if depth == 1
                                && let Some((name, begin, relationship_id)) = open.take()
                            {
                                children.push(WorksheetChild {
                                    name,
                                    span: begin..end,
                                    relationship_id,
                                });
                            }
                            if depth == 0 {
                                return Ok(Self {
                                    prefix,
                                    strict,
                                    children,
                                    root_close: start,
                                });
                            }
                        },
                        Event::Eof => return Err(invalid("worksheet part has no closed root")),
                        _ => {},
                    }
                    (None, false)
                },
            };
            if let Some(element) = element {
                {
                    if depth == 0 {
                        let name = element.name();
                        if let Some(at) = name.as_ref().iter().position(|byte| *byte == b':') {
                            prefix = String::from_utf8_lossy(&name.as_ref()[..=at]).into_owned();
                        }
                        strict = litchi_ooxml_common::xml::attributes::first_wins(&element)
                            .flatten()
                            .any(|attribute| {
                                attribute.key.as_ref().starts_with(b"xmlns")
                                    && attribute.value.as_ref() == STRICT_MAIN_NS
                            });
                    } else if depth == 1 {
                        let mut local = element.local_name().as_ref().to_vec();
                        if local == b"AlternateContent" {
                            if !allow_controls || empty {
                                return Err(invalid(
                                    "worksheet markup-compatibility branches cannot be edited",
                                ));
                            }
                            controls_branch = true;
                            local = b"controls".to_vec();
                        }
                        let relationship_id =
                            litchi_ooxml_common::xml::attributes::first_wins(&element)
                                .flatten()
                                .find_map(|attribute| {
                                    (attribute.key.local_name().as_ref() == b"id"
                                        && attribute.key.prefix().is_some())
                                    .then(|| String::from_utf8_lossy(&attribute.value).into_owned())
                                });
                        if empty {
                            children.push(WorksheetChild {
                                name: local,
                                span: start..end,
                                relationship_id,
                            });
                        } else {
                            open = Some((local, start, relationship_id));
                        }
                    }
                    if controls_branch
                        && ((depth == 2
                            && !matches!(element.local_name().as_ref(), b"Choice" | b"Fallback"))
                            || (depth == 3 && element.local_name().as_ref() != b"controls"))
                    {
                        return Err(invalid(
                            "worksheet settings cannot be spliced through a compatibility branch",
                        ));
                    }
                    if !empty {
                        depth += 1;
                    }
                }
            }
        }
    }

    /// The first direct child named `name`.
    pub(crate) fn child(&self, name: &str) -> Option<&WorksheetChild> {
        self.children
            .iter()
            .find(|child| child.name == name.as_bytes())
    }

    /// The relationships namespace this worksheet's flavor uses.
    pub(crate) const fn relationship_namespace(&self) -> &'static str {
        if self.strict {
            STRICT_RELATIONSHIP_NS
        } else {
            RELATIONSHIP_NS
        }
    }

    pub(crate) fn insertion(&self, name: &str) -> usize {
        let rank = WORKSHEET_CHILDREN
            .iter()
            .position(|child| *child == name.as_bytes());
        self.children
            .iter()
            .find(|child| {
                WORKSHEET_CHILDREN
                    .iter()
                    .position(|known| *known == child.name.as_slice())
                    .is_some_and(|n| Some(n) > rank)
            })
            .map_or(self.root_close, |child| child.span.start)
    }

    /// Insert a direct relationship child (`<drawing r:id/>`,
    /// `<legacyDrawing r:id/>`) at its schema position.
    pub(crate) fn insert_relationship_child(
        &self,
        xml: &[u8],
        name: &str,
        relationship_id: &str,
    ) -> Result<Vec<u8>> {
        if self.child(name).is_some() {
            return Err(invalid(format!(
                "the worksheet already has a {name} element"
            )));
        }
        let rank = WORKSHEET_CHILDREN
            .iter()
            .position(|child| *child == name.as_bytes())
            .ok_or_else(|| invalid("unknown worksheet child"))?;
        let at = self
            .children
            .iter()
            .find(|child| {
                WORKSHEET_CHILDREN
                    .iter()
                    .position(|known| *known == child.name.as_slice())
                    .is_some_and(|position| position > rank)
            })
            .map_or(self.root_close, |child| child.span.start);
        let fragment = format!(
            "<{}{name} xmlns:r=\"{}\" r:id=\"{}\"/>",
            self.prefix,
            self.relationship_namespace(),
            litchi_core::xml::escape_xml(relationship_id)
        );
        let mut out = Vec::with_capacity(xml.len() + fragment.len());
        out.extend_from_slice(&xml[..at]);
        out.extend_from_slice(fragment.as_bytes());
        out.extend_from_slice(&xml[at..]);
        Ok(out)
    }

    /// Rewrite a direct child `name` written in its own `x:` prefix with a
    /// local declaration into the root's prefix, so every worksheet writer
    /// reads it as a direct child. Other children keep their bytes.
    pub(crate) fn in_root_prefix(&self, xml: &[u8], name: &str) -> Vec<u8> {
        let Some(child) = self.child(name) else {
            return xml.to_vec();
        };
        let fragment = &xml[child.span.clone()];
        let namespace = if self.strict {
            STRICT_MAIN_NS
        } else {
            b"http://schemas.openxmlformats.org/spreadsheetml/2006/main".as_slice()
        };
        let mut declaration = b" xmlns:x=\"".to_vec();
        declaration.extend_from_slice(namespace);
        declaration.push(b'"');
        if !fragment.starts_with(b"<x:") || self.prefix == "x:" {
            return xml.to_vec();
        }
        let prefix = self.prefix.as_bytes();
        let mut out = Vec::with_capacity(xml.len());
        out.extend_from_slice(&xml[..child.span.start]);
        let mut index = 0;
        while index < fragment.len() {
            let rest = &fragment[index..];
            if rest.starts_with(&declaration) {
                index += declaration.len();
            } else if rest.starts_with(b"</x:") {
                out.extend_from_slice(b"</");
                out.extend_from_slice(prefix);
                index += 4;
            } else if rest.starts_with(b"<x:") {
                out.push(b'<');
                out.extend_from_slice(prefix);
                index += 3;
            } else {
                out.push(fragment[index]);
                index += 1;
            }
        }
        out.extend_from_slice(&xml[child.span.end..]);
        out
    }

    /// Rewrite a direct child `name` written unprefixed, in a default
    /// namespace declared on itself, into the root's prefix (declared on the
    /// child itself instead), so a prefixed worksheet keeps every direct
    /// child in its own prefix. Prefixed descendants and every other child
    /// keep their bytes.
    pub(crate) fn unprefixed_in_root_prefix(&self, xml: &[u8], name: &str) -> Vec<u8> {
        let Some(child) = self.child(name) else {
            return xml.to_vec();
        };
        let fragment = &xml[child.span.clone()];
        let open = format!("<{name}");
        if self.prefix.is_empty()
            || !fragment.starts_with(open.as_bytes())
            || !matches!(
                fragment.get(open.len()),
                Some(b' ' | b'>' | b'/' | b'\t' | b'\r' | b'\n')
            )
        {
            return xml.to_vec();
        }
        let namespace = if self.strict {
            STRICT_MAIN_NS
        } else {
            b"http://schemas.openxmlformats.org/spreadsheetml/2006/main".as_slice()
        };
        let mut declaration = b" xmlns=\"".to_vec();
        declaration.extend_from_slice(namespace);
        declaration.push(b'"');
        let prefix = self.prefix.as_bytes();
        // The owner declares the root's prefix itself, so a reader that
        // parses the owner on its own still resolves it.
        let mut local = b" xmlns:".to_vec();
        local.extend_from_slice(&prefix[..prefix.len() - 1]);
        local.extend_from_slice(b"=\"");
        local.extend_from_slice(namespace);
        local.push(b'"');
        let unprefixed = |rest: &[u8]| {
            rest.first()
                .is_some_and(|byte| byte.is_ascii_alphabetic() || *byte == b'_')
                && !rest
                    .iter()
                    .take_while(|byte| !matches!(byte, b' ' | b'>' | b'/' | b'\t' | b'\r' | b'\n'))
                    .any(|byte| *byte == b':')
        };
        let mut out = Vec::with_capacity(xml.len() + 64);
        out.extend_from_slice(&xml[..child.span.start]);
        let mut index = 0;
        while index < fragment.len() {
            let rest = &fragment[index..];
            if rest.starts_with(&declaration) {
                out.extend_from_slice(&local);
                index += declaration.len();
            } else if rest.starts_with(b"</") && unprefixed(&rest[2..]) {
                out.extend_from_slice(b"</");
                out.extend_from_slice(prefix);
                index += 2;
            } else if rest.starts_with(b"<") && unprefixed(&rest[1..]) {
                out.push(b'<');
                out.extend_from_slice(prefix);
                index += 1;
            } else {
                out.push(fragment[index]);
                index += 1;
            }
        }
        out.extend_from_slice(&xml[child.span.end..]);
        out
    }

    /// Remove the first direct child named `name`; `None` when it is absent.
    pub(crate) fn remove_child(&self, xml: &[u8], name: &str) -> Option<Vec<u8>> {
        let child = self.child(name)?;
        let mut out = xml.to_vec();
        out.drain(child.span.clone());
        Some(out)
    }
}

/// The text of a predefined or character entity reference (`amp`, `#x41`).
pub(crate) fn entity(name: &[u8]) -> Option<String> {
    let name = std::str::from_utf8(name).ok()?;
    Some(match name {
        "amp" => "&".to_owned(),
        "lt" => "<".to_owned(),
        "gt" => ">".to_owned(),
        "apos" => "'".to_owned(),
        "quot" => "\"".to_owned(),
        _ => {
            let code = name.strip_prefix('#')?;
            let value = match code.strip_prefix('x') {
                Some(hex) => u32::from_str_radix(hex, 16).ok()?,
                None => code.parse().ok()?,
            };
            char::from_u32(value)?.to_string()
        },
    })
}

fn position(reader: &quick_xml::Reader<&[u8]>, origin: ReaderOrigin) -> Result<usize> {
    origin
        .offset(reader.buffer_position())
        .ok_or_else(|| invalid("XML offset overflow"))
}
