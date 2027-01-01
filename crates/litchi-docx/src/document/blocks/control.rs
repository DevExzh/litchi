//! The identity of a block content control, read from its `w:sdtPr`.

use crate::error::{Error, Result};
use crate::namespace::{NamespaceBindings, is_wordprocessing_namespace};
use litchi_ooxml_common::xml::attributes::BytesStartExt as _;
use quick_xml::events::{BytesStart, Event};
use quick_xml::name::{Namespace, PrefixDeclaration};
use quick_xml::reader::NsReader;

mod details;
pub use details::ControlDetails;

/// The `w:id`, `w:tag` and `w:alias` of one `w:sdt`.
#[derive(Clone, Default)]
pub(super) struct Identity {
    pub(super) details: ControlDetails,
    pub(super) id: Option<i32>,
    pub(super) kind: Option<crate::content_control::Kind>,
    pub(super) lock: Option<crate::content_control::Lock>,
    pub(super) tag: Option<String>,
    pub(super) alias: Option<String>,
}

fn set_once<T>(target: &mut Option<T>, value: T, description: &str) -> Result<()> {
    if target.is_some() {
        return Err(Error::InvalidFormat(format!("duplicate {description}")));
    }
    *target = Some(value);
    Ok(())
}

fn value(element: &BytesStart<'_>, reader: &NsReader<&[u8]>, description: &str) -> Result<String> {
    let mut value = None;
    for attribute in element.checked_attributes() {
        let attribute =
            attribute.map_err(|_| Error::Xml("malformed content-control attribute".into()))?;
        let (namespace, local) = reader.resolver().resolve_attribute(attribute.key);
        if local.as_ref() != b"val" || !is_wordprocessing_namespace(&namespace) {
            continue;
        }
        if value.is_some() {
            return Err(Error::InvalidFormat(
                "duplicate content-control value".into(),
            ));
        }
        let decoded = attribute
            .decoded_and_normalized_value(quick_xml::XmlVersion::Explicit1_0, reader.decoder())
            .map_err(|_| Error::Xml("invalid content-control value".into()))?;
        let mut owned = String::new();
        owned
            .try_reserve_exact(decoded.len())
            .map_err(|source| Error::Allocation {
                resource: "content-control value",
                source,
            })?;
        owned.push_str(&decoded);
        value = Some(owned);
    }
    value.ok_or_else(|| Error::InvalidFormat(format!("{description} lacks w:val")))
}

fn read_property(
    identity: &mut Identity,
    element: &BytesStart<'_>,
    reader: &NsReader<&[u8]>,
    namespace: &quick_xml::name::ResolveResult<'_>,
) -> Result<()> {
    use crate::content_control::{Kind, Lock};
    use quick_xml::name::ResolveResult;
    let name = element.local_name();
    let is_word = is_wordprocessing_namespace(namespace);
    let kind = match namespace {
        ResolveResult::Bound(Namespace(
            b"http://schemas.microsoft.com/office/word/2010/wordml",
        )) => match name.as_ref() {
            b"checkbox" => Some(Kind::Checkbox),
            b"entityPicker" => Some(Kind::EntityPicker),
            _ => None,
        },
        ResolveResult::Bound(Namespace(
            b"http://schemas.microsoft.com/office/word/2012/wordml",
        )) => match name.as_ref() {
            b"repeatingSection" => Some(Kind::RepeatingSection),
            b"repeatingSectionItem" => Some(Kind::RepeatingItem),
            _ => None,
        },
        _ if is_word => std::str::from_utf8(name.as_ref())
            .ok()
            .and_then(|value| value.parse().ok())
            .filter(|kind| {
                !matches!(
                    kind,
                    Kind::Checkbox
                        | Kind::EntityPicker
                        | Kind::RepeatingSection
                        | Kind::RepeatingItem
                )
            }),
        _ => None,
    };
    if let Some(kind) = kind {
        identity.kind.get_or_insert(kind);
    }
    if !is_word {
        return Ok(());
    }
    match element.local_name().as_ref() {
        b"lock" => {
            let value = crate::namespace::word_attribute_value(
                element,
                b"val",
                reader.decoder(),
                reader.resolver(),
            )?;
            let lock = match value.as_deref() {
                Some("sdtLocked") => Lock::SdtLocked,
                Some("contentLocked") => Lock::ContentLocked,
                Some("sdtContentLocked") => Lock::SdtContentLocked,
                _ => Lock::Unlocked,
            };
            identity.lock.get_or_insert(lock);
            Ok(())
        },
        b"id" => {
            let text = value(element, reader, "content-control ID")?;
            let id = text
                .trim()
                .parse::<i32>()
                .map_err(|_| Error::InvalidFormat("invalid content-control ID value".into()))?;
            set_once(&mut identity.id, id, "content-control ID")
        },
        b"tag" => {
            let tag = value(element, reader, "content-control tag")?;
            set_once(&mut identity.tag, tag, "content-control tag")
        },
        b"alias" => {
            let alias = value(element, reader, "content-control alias")?;
            set_once(&mut identity.alias, alias, "content-control alias")
        },
        _ => Ok(()),
    }
}

/// Read the identity of the `w:sdt` element `fragment`, whose inherited
/// namespace bindings are `inherited`.
///
/// Validate the complete fragment and read only direct properties of its
/// root-level `w:sdtPr`.
pub(super) fn parse(fragment: &[u8], inherited: &NamespaceBindings) -> Result<Identity> {
    let mut reader = NsReader::from_reader(fragment);
    for (prefix, namespace) in inherited.iter() {
        let prefix = prefix
            .as_deref()
            .map_or(PrefixDeclaration::Default, PrefixDeclaration::Named);
        reader
            .resolver_mut()
            .add(prefix, Namespace(namespace))
            .map_err(|_| Error::Xml("invalid content-control namespace".into()))?;
    }
    let mut identity = Identity::default();
    let mut group = details::Group::Other;
    let (mut depth, mut nodes) = (0usize, 0usize);
    let (mut root_seen, mut properties_seen, mut content_seen, mut in_properties) =
        (false, false, false, false);
    loop {
        let event = reader
            .read_event()
            .map_err(|_| Error::Xml("malformed content-control XML".into()))?;
        let (empty, element) = match event {
            Event::Start(element) => (false, element),
            Event::Empty(element) => (true, element),
            Event::End(_) => {
                if depth == 2 {
                    in_properties = false;
                }
                depth = depth
                    .checked_sub(1)
                    .ok_or_else(|| Error::Xml("invalid content-control nesting".into()))?;
                continue;
            },
            Event::Eof => {
                if root_seen && depth == 0 {
                    return Ok(identity);
                }
                return Err(Error::Xml("incomplete content-control XML".into()));
            },
            Event::DocType(_) | Event::PI(_) | Event::Decl(_) => {
                return Err(Error::Xml("prohibited content-control declaration".into()));
            },
            Event::Text(text)
                if depth == 0
                    && !crate::parts::document_part::is_xml_outer_whitespace(text.as_ref()) =>
            {
                return Err(Error::Xml("text outside content-control root".into()));
            },
            Event::CData(_) | Event::GeneralRef(_) if depth == 0 => {
                return Err(Error::Xml("text outside content-control root".into()));
            },
            Event::Text(text) => {
                super::scan::validate_text(
                    &text
                        .xml10_content()
                        .map_err(|_| Error::Xml("invalid control text".into()))?,
                )?;
                continue;
            },
            Event::CData(text) => {
                super::scan::validate_text(
                    &text
                        .decode()
                        .map_err(|_| Error::Xml("invalid control CDATA".into()))?,
                )?;
                continue;
            },
            Event::GeneralRef(reference) => {
                super::scan::validate_text(
                    &litchi_ooxml_common::xml::decode_xml_reference(&reference)
                        .map_err(|_| Error::Xml("invalid content-control reference".into()))?,
                )?;
                continue;
            },
            _ => continue,
        };
        nodes += 1;
        if nodes > 1_000_000 || depth >= 256 {
            return Err(Error::BlockReadLimit {
                resource: "control traversal",
                actual: if depth >= 256 { depth + 1 } else { nodes },
                maximum: if depth >= 256 { 256 } else { 1_000_000 },
            });
        }
        super::scan::validate_element(reader.resolver(), reader.decoder(), &element)?;
        let (namespace, local) = reader.resolver().resolve_element(element.name());
        let is_word = is_wordprocessing_namespace(&namespace);
        match depth {
            0 => {
                if root_seen || !is_word || local.as_ref() != b"sdt" {
                    return Err(Error::Xml("unexpected content-control root".into()));
                }
                root_seen = true;
            },
            1 if is_word && local.as_ref() == b"sdtPr" => {
                if properties_seen || content_seen {
                    return Err(Error::Xml(
                        "duplicate or out-of-order content-control properties".into(),
                    ));
                }
                properties_seen = true;
                in_properties = !empty;
            },
            1 if is_word && local.as_ref() == b"sdtContent" => {
                if content_seen {
                    return Err(Error::Xml("duplicate content-control content".into()));
                }
                content_seen = true;
            },
            2 | 3 if in_properties => {
                if depth == 2 {
                    read_property(&mut identity, &element, &reader, &namespace)?;
                }
                identity
                    .details
                    .read(&mut group, depth == 2, &element, &reader, &namespace);
            },
            _ => {},
        }
        if !empty {
            depth += 1;
        }
    }
}

impl std::fmt::Debug for Identity {
    fn fmt(&self, f: &mut std::fmt::Formatter<'_>) -> std::fmt::Result {
        f.write_str("Identity { .. }")
    }
}

impl super::IndexedBlock {
    /// Index the inline content controls in this paragraph with its inherited
    /// namespaces. Select them with [`super::BlockKind::ContentControl`].
    ///
    /// # Errors
    ///
    /// Returns an error for a non-paragraph block or an invalid or oversized
    /// paragraph.
    pub fn inline_controls(&self) -> Result<super::Blocks> {
        super::Blocks::index(
            std::sync::Arc::clone(&self.blocks.source),
            self.entry.start,
            self.entry.length,
            &self.entry.namespaces,
            super::ContainerRoot::Element {
                names: &[b"p"],
                properties: Some(b"pPr"),
            },
            self.blocks.index.positions(),
        )
    }
}

// The paragraph index flattens custom XML, so direct sibling counts alone
// do not give the visible control ordinal in a wrapped paragraph.
impl super::BlockIndex {
    pub(in crate::document) fn controls_before(
        xml: &[u8],
        scope: &[(Option<Vec<u8>>, Vec<u8>)],
        offset: usize,
    ) -> Result<usize> {
        let index = super::index(
            xml,
            0,
            scope,
            super::ContainerRoot::Element {
                names: &[b"p"],
                properties: Some(b"pPr"),
            },
            super::RawPositions::Preserved,
        )?;
        Ok(index
            .of_kind(super::BlockKind::ContentControl)
            .partition_point(|&i| (index.entries[i as usize].start as usize) < offset))
    }
}
