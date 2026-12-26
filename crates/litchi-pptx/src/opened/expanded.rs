//! Expanded names of markup an edit moves, copies or writes again.
//!
//! A fragment taken from one place in a part and written at another keeps
//! the meaning of its element and attribute names only when every prefix
//! it uses names the same namespace at both places. [`relocate`] declares
//! on the fragment's root exactly the prefixes whose binding differs, and
//! [`same_names`] re-reads written markup and compares its expanded names
//! with the source's. Any difference is a refusal, never a success.

use std::collections::BTreeSet;

use litchi_ooxml_common::xml::attributes::BytesStartExt as _;
use quick_xml::Reader;
use quick_xml::events::{BytesStart, Event};
use quick_xml::name::{Namespace, NamespaceResolver, ResolveResult};

use crate::{Error, Result};

const XML_NAMESPACE: &[u8] = b"http://www.w3.org/XML/1998/namespace";

/// The namespace of a name: none for an unprefixed attribute or an
/// unbound default namespace, a decoded URI, or a prefix no declaration
/// binds, which compares by its spelling.
#[derive(Debug, Clone, PartialEq, Eq, PartialOrd, Ord)]
pub(crate) enum Space {
    None,
    Uri(Vec<u8>),
    Unknown(Vec<u8>),
}

/// The expanded name of an element or attribute.
#[derive(Debug, Clone, PartialEq, Eq, PartialOrd, Ord)]
pub(crate) struct Name {
    pub(crate) attribute: bool,
    pub(crate) space: Space,
    pub(crate) local: Vec<u8>,
}

impl std::fmt::Display for Name {
    fn fmt(&self, formatter: &mut std::fmt::Formatter<'_>) -> std::fmt::Result {
        let marker = if self.attribute { "@" } else { "" };
        let local = String::from_utf8_lossy(&self.local);
        match &self.space {
            Space::None => write!(formatter, "{marker}{local}"),
            Space::Uri(uri) => write!(
                formatter,
                "{marker}{{{}}}{local}",
                String::from_utf8_lossy(uri)
            ),
            Space::Unknown(prefix) => {
                write!(
                    formatter,
                    "{marker}{}?:{local}",
                    String::from_utf8_lossy(prefix)
                )
            },
        }
    }
}

impl Name {
    /// Whether the name is in `namespace` (a decoded URI).
    pub(crate) fn in_space(&self, namespace: &[u8]) -> bool {
        matches!(&self.space, Space::Uri(uri) if uri == namespace)
    }
}

/// A refusal for an edit whose written markup would change the namespace
/// of an element or attribute it keeps.
pub(crate) fn changed(operation: &'static str) -> Error {
    Error::refused(
        litchi_core::edit::RefusalKind::UnsupportedContent,
        operation,
        "the edit would change the namespace of an element or attribute it keeps",
    )
}

fn malformed() -> Error {
    Error::Invalid("markup moved by an edit is malformed".into())
}

fn is_declaration(key: &[u8]) -> bool {
    key == b"xmlns" || key.starts_with(b"xmlns:")
}

fn space(resolved: ResolveResult<'_>, decoder: quick_xml::encoding::Decoder) -> Result<Space> {
    Ok(match resolved {
        ResolveResult::Bound(Namespace(uri)) => {
            if uri.contains(&b'&') {
                let decoded = litchi_opc::xml_namespace::decoded_uri(uri, decoder)
                    .map_err(|error| Error::Xml(error.to_string()))?;
                Space::Uri(decoded.as_bytes().to_vec())
            } else {
                Space::Uri(uri.to_vec())
            }
        },
        ResolveResult::Unbound => Space::None,
        ResolveResult::Unknown(prefix) => {
            if prefix == b"xml" {
                Space::Uri(XML_NAMESPACE.to_vec())
            } else {
                Space::Unknown(prefix)
            }
        },
    })
}

fn push_names(
    tag: &BytesStart<'_>,
    scope: &NamespaceResolver,
    decoder: quick_xml::encoding::Decoder,
    out: &mut Vec<Name>,
) -> Result<()> {
    let (resolved, local) = scope.resolve_element(tag.name());
    out.push(Name {
        attribute: false,
        space: space(resolved, decoder)?,
        local: local.as_ref().to_vec(),
    });
    for attribute in tag.checked_attributes() {
        let attribute = attribute.map_err(|_| malformed())?;
        if is_declaration(attribute.key.as_ref()) {
            continue;
        }
        let (resolved, local) = scope.resolve_attribute(attribute.key);
        out.push(Name {
            attribute: true,
            space: space(resolved, decoder)?,
            local: local.as_ref().to_vec(),
        });
    }
    Ok(())
}

/// The expanded names of every element and attribute of `fragment`, in
/// document order, with `scope` in effect at its start. Namespace
/// declarations are not names.
pub(crate) fn names(fragment: &[u8], scope: &NamespaceResolver) -> Result<Vec<Name>> {
    let mut reader = Reader::from_reader(fragment);
    reader.config_mut().check_end_names = true;
    let decoder = reader.decoder();
    let mut scope = scope.clone();
    let mut out = Vec::new();
    loop {
        match reader.read_event().map_err(|_| malformed())? {
            Event::Start(tag) => {
                scope.push(&tag).map_err(|_| malformed())?;
                push_names(&tag, &scope, decoder, &mut out)?;
            },
            Event::Empty(tag) => {
                scope.push(&tag).map_err(|_| malformed())?;
                push_names(&tag, &scope, decoder, &mut out)?;
                scope.pop();
            },
            Event::End(_) => scope.pop(),
            Event::Eof => return Ok(out),
            _ => {},
        }
    }
}

/// The prefixes `fragment` uses where no declaration inside it binds them:
/// `None` stands for the default namespace of an unprefixed element.
fn outer_prefixes(fragment: &[u8]) -> Result<BTreeSet<Option<Vec<u8>>>> {
    fn prefix(name: &[u8]) -> Option<&[u8]> {
        name.iter()
            .position(|&byte| byte == b':')
            .map(|colon| &name[..colon])
    }
    fn declared(levels: &[Vec<Option<Vec<u8>>>], wanted: Option<&[u8]>) -> bool {
        levels
            .iter()
            .flatten()
            .any(|prefix| prefix.as_deref() == wanted)
    }
    fn visit(
        tag: &BytesStart<'_>,
        levels: &mut Vec<Vec<Option<Vec<u8>>>>,
        used: &mut BTreeSet<Option<Vec<u8>>>,
    ) -> Result<()> {
        let mut level = Vec::new();
        let mut keys = Vec::new();
        for attribute in tag.checked_attributes() {
            let attribute = attribute.map_err(|_| malformed())?;
            let key = attribute.key.as_ref();
            if key == b"xmlns" {
                level.push(None);
            } else if let Some(name) = key.strip_prefix(b"xmlns:") {
                level.push(Some(name.to_vec()));
            } else if let Some(prefix) = prefix(key) {
                keys.push(prefix.to_vec());
            }
        }
        levels.push(level);
        let element = prefix(tag.name().as_ref()).map(<[u8]>::to_vec);
        if !declared(levels, element.as_deref()) {
            used.insert(element);
        }
        for key in keys {
            if key != b"xml" && !declared(levels, Some(&key)) {
                used.insert(Some(key));
            }
        }
        Ok(())
    }
    let mut reader = Reader::from_reader(fragment);
    reader.config_mut().check_end_names = true;
    let mut levels: Vec<Vec<Option<Vec<u8>>>> = Vec::new();
    let mut used = BTreeSet::new();
    loop {
        match reader.read_event().map_err(|_| malformed())? {
            Event::Start(tag) => visit(&tag, &mut levels, &mut used)?,
            Event::Empty(tag) => {
                visit(&tag, &mut levels, &mut used)?;
                levels.pop();
            },
            Event::End(_) => {
                levels.pop();
            },
            Event::Eof => return Ok(used),
            _ => {},
        }
    }
}

/// The prefixes spelled as `prefix:local` in the attribute values and
/// character data of `fragment`, such as the `m` of `xsi:type="m:string"`.
fn value_prefixes(fragment: &[u8]) -> Result<BTreeSet<Vec<u8>>> {
    fn name_start(byte: u8) -> bool {
        byte.is_ascii_alphabetic() || byte == b'_' || byte >= 0x80
    }
    fn name_byte(byte: u8) -> bool {
        name_start(byte) || byte.is_ascii_digit() || matches!(byte, b'-' | b'.')
    }
    fn scan(value: &[u8], out: &mut BTreeSet<Vec<u8>>) {
        for (colon, _) in value.iter().enumerate().filter(|(_, byte)| **byte == b':') {
            if !value.get(colon + 1).copied().is_some_and(name_start) {
                continue;
            }
            let start = value[..colon]
                .iter()
                .rposition(|&byte| !name_byte(byte))
                .map_or(0, |at| at + 1);
            if start < colon && name_start(value[start]) && value[start..colon] != *b"xml" {
                out.insert(value[start..colon].to_vec());
            }
        }
    }
    let mut reader = Reader::from_reader(fragment);
    reader.config_mut().check_end_names = true;
    let mut out = BTreeSet::new();
    loop {
        match reader.read_event().map_err(|_| malformed())? {
            Event::Start(tag) | Event::Empty(tag) => {
                for attribute in tag.checked_attributes() {
                    let attribute = attribute.map_err(|_| malformed())?;
                    if !is_declaration(attribute.key.as_ref()) {
                        scan(attribute.value.as_ref(), &mut out);
                    }
                }
            },
            Event::Text(text) => scan(text.as_ref(), &mut out),
            Event::Eof => return Ok(out),
            _ => {},
        }
    }
}

/// `fragment`, taken where `from` is in scope, for writing where `to` is:
/// its root declares, as spelled in the source, every prefix it uses whose
/// binding differs at the new place, in a name or as the prefix of a
/// qualified value. The result is checked with
/// [`same_names`]; a prefix the source leaves unbound but the new place
/// binds cannot be undeclared, and refuses the edit.
pub(crate) fn relocate(
    fragment: &[u8],
    from: &NamespaceResolver,
    to: &NamespaceResolver,
    operation: &'static str,
) -> Result<Vec<u8>> {
    if fragment.is_empty() {
        return Ok(Vec::new());
    }
    let mut additions = Vec::new();
    let named = outer_prefixes(fragment)?;
    // A prefix spelled in a value (such as `xsi:type="m:string"`) has the
    // meaning of its binding at the source too. It may also be no prefix at
    // all, so a binding the source lacks is not declared, never refused.
    let valued: Vec<Option<Vec<u8>>> = value_prefixes(fragment)?
        .into_iter()
        .map(Some)
        .filter(|prefix| !named.contains(prefix))
        .collect();
    let candidates = named
        .iter()
        .map(|prefix| (prefix, true))
        .chain(valued.iter().map(|prefix| (prefix, false)));
    for (prefix, by_name) in candidates {
        // A prefix is resolved through a name that carries it.
        let qualified = prefix
            .as_deref()
            .map(|prefix| [prefix, b":x".as_slice()].concat());
        let wanted = qualified
            .as_deref()
            .and_then(|name| quick_xml::name::QName(name).prefix());
        let source = from.resolve_prefix(wanted, true);
        let target = to.resolve_prefix(wanted, true);
        if source == target {
            continue;
        }
        let key: Vec<u8> = match &prefix {
            Some(prefix) => [b"xmlns:".as_slice(), prefix].concat(),
            None => b"xmlns".to_vec(),
        };
        let raw: &[u8] = match &source {
            ResolveResult::Bound(Namespace(raw)) => raw,
            // An unbound default namespace is declared empty.
            ResolveResult::Unbound if prefix.is_none() => b"",
            _ if !by_name => continue,
            _ => return Err(changed(operation)),
        };
        let quote = if raw.contains(&b'"') { b'\'' } else { b'"' };
        additions.push(b' ');
        additions.extend_from_slice(&key);
        additions.push(b'=');
        additions.push(quote);
        additions.extend_from_slice(raw);
        additions.push(quote);
    }
    let mut out = fragment.to_vec();
    if !additions.is_empty() {
        let mut reader = Reader::from_reader(fragment);
        let (Event::Start(tag) | Event::Empty(tag)) =
            reader.read_event().map_err(|_| malformed())?
        else {
            return Err(malformed());
        };
        let at = fragment
            .iter()
            .position(|&byte| byte == b'<')
            .ok_or_else(malformed)?
            + 1
            + tag.name().as_ref().len();
        out.splice(at..at, additions);
    }
    same_names(fragment, from, &out, to, operation)?;
    Ok(out)
}

/// Check that `written`, read where `to` is in scope, has the expanded
/// names `source` has where `from` is.
pub(crate) fn same_names(
    source: &[u8],
    from: &NamespaceResolver,
    written: &[u8],
    to: &NamespaceResolver,
    operation: &'static str,
) -> Result<()> {
    if names(source, from)? == names(written, to)? {
        Ok(())
    } else {
        Err(changed(operation))
    }
}

/// Check that markup generated around moved templates keeps their names:
/// every name of `written` (read where `to` is in scope) is in a namespace
/// `generated` admits or is a name of one of `sources`, and every name of
/// the sources that `generated` does not admit is still written.
pub(crate) fn keeps_sources(
    written: &[u8],
    to: &NamespaceResolver,
    sources: &[(&[u8], &NamespaceResolver)],
    generated: &dyn Fn(&Name) -> bool,
    operation: &'static str,
) -> Result<()> {
    let mut kept = BTreeSet::new();
    for (source, from) in sources {
        if !source.is_empty() {
            kept.extend(names(source, from)?);
        }
    }
    let written: BTreeSet<Name> = names(written, to)?.into_iter().collect();
    let free = |name: &Name| generated(name) || (name.attribute && name.space == Space::None);
    let stray = written
        .iter()
        .any(|name| !free(name) && !kept.contains(name));
    let lost = kept
        .iter()
        .any(|name| !free(name) && !written.contains(name));
    if stray || lost {
        return Err(changed(operation));
    }
    Ok(())
}

/// The scopes in effect at each of `positions` in `xml`, in their order:
/// each position is the start of a node or the start of an end tag. One
/// pass serves every position.
pub(crate) fn scopes_at(xml: &[u8], positions: &[usize]) -> Result<Vec<NamespaceResolver>> {
    let mut order: Vec<usize> = (0..positions.len()).collect();
    litchi_core::sort::by_key(&mut order, |&index| positions[index]);
    let mut out = vec![NamespaceResolver::default(); positions.len()];
    let mut next = order.into_iter().peekable();
    let mut reader = Reader::from_reader(xml);
    let mut scope = NamespaceResolver::default();
    loop {
        let at = usize::try_from(reader.buffer_position()).map_err(|_| malformed())?;
        while let Some(&index) = next.peek() {
            if positions[index] > at {
                break;
            }
            out[index] = scope.clone();
            next.next();
        }
        if next.peek().is_none() {
            return Ok(out);
        }
        match reader.read_event().map_err(|_| malformed())? {
            Event::Start(tag) => scope.push(&tag).map_err(|_| malformed())?,
            Event::End(_) => scope.pop(),
            Event::Eof => {
                for index in next {
                    out[index] = scope.clone();
                }
                return Ok(out);
            },
            _ => {},
        }
    }
}

/// Whether `scope` binds `prefix` to `namespace` exactly as spelled.
pub(crate) fn binds_as_spelled(scope: &NamespaceResolver, prefix: &[u8], namespace: &[u8]) -> bool {
    let qualified = [prefix, b":x".as_slice()].concat();
    let wanted = quick_xml::name::QName(&qualified).prefix();
    matches!(scope.resolve_prefix(wanted, true), ResolveResult::Bound(Namespace(raw)) if raw == namespace)
}

/// The namespace `scope` binds `prefix` to, as spelled; an empty prefix
/// names the default namespace.
pub(crate) fn bound(scope: &NamespaceResolver, prefix: &[u8]) -> Option<Vec<u8>> {
    let resolved = if prefix.is_empty() {
        scope.resolve_element(quick_xml::name::QName(b"x")).0
    } else {
        let qualified = [prefix, b":x".as_slice()].concat();
        let wanted = quick_xml::name::QName(&qualified).prefix();
        scope.resolve_prefix(wanted, true)
    };
    match resolved {
        ResolveResult::Bound(Namespace(raw)) => Some(raw.to_vec()),
        _ => None,
    }
}

/// Whether `prefix` is bound to any namespace in `scope`.
pub(crate) fn binds(scope: &NamespaceResolver, prefix: &[u8]) -> bool {
    let qualified = [prefix, b":x".as_slice()].concat();
    let wanted = quick_xml::name::QName(&qualified).prefix();
    matches!(scope.resolve_prefix(wanted, true), ResolveResult::Bound(_))
}

/// Every prefix `fragment` uses or declares, in element names, attribute
/// names and namespace declarations.
pub(crate) fn prefixes(fragment: &[u8]) -> Result<BTreeSet<Vec<u8>>> {
    fn prefix(name: &[u8]) -> Option<&[u8]> {
        name.iter()
            .position(|&byte| byte == b':')
            .map(|colon| &name[..colon])
    }
    let mut reader = Reader::from_reader(fragment);
    let mut out = BTreeSet::new();
    loop {
        match reader.read_event().map_err(|_| malformed())? {
            Event::Start(tag) | Event::Empty(tag) => {
                if let Some(prefix) = prefix(tag.name().as_ref()) {
                    out.insert(prefix.to_vec());
                }
                for attribute in tag.checked_attributes() {
                    let attribute = attribute.map_err(|_| malformed())?;
                    let key = attribute.key.as_ref();
                    if let Some(name) = key.strip_prefix(b"xmlns:") {
                        out.insert(name.to_vec());
                    } else if let Some(prefix) = prefix(key) {
                        out.insert(prefix.to_vec());
                    }
                }
            },
            Event::Eof => return Ok(out),
            _ => {},
        }
    }
}

/// The end of the start tag of the element `xml` starts with.
pub(crate) fn start_tag_end(xml: &[u8]) -> Result<usize> {
    let mut reader = Reader::from_reader(xml);
    match reader.read_event().map_err(|_| malformed())? {
        Event::Start(_) | Event::Empty(_) => {
            usize::try_from(reader.buffer_position()).map_err(|_| malformed())
        },
        _ => Err(malformed()),
    }
}

/// The scope inside the element whose start tag is `tag`, given `outer`.
pub(crate) fn inside(tag: &[u8], outer: &NamespaceResolver) -> Result<NamespaceResolver> {
    let mut scope = outer.clone();
    let mut reader = Reader::from_reader(tag);
    if let Event::Start(start) | Event::Empty(start) =
        reader.read_event().map_err(|_| malformed())?
    {
        scope.push(&start).map_err(|_| malformed())?;
    }
    Ok(scope)
}

/// The byte ranges of every comment and processing instruction in
/// `fragment`, for a copy to leave out.
pub(crate) fn markup_notes(fragment: &[u8]) -> Result<Vec<std::ops::Range<usize>>> {
    let mut reader = Reader::from_reader(fragment);
    let mut out = Vec::new();
    loop {
        let start = usize::try_from(reader.buffer_position()).map_err(|_| malformed())?;
        let event = reader.read_event().map_err(|_| malformed())?;
        let end = usize::try_from(reader.buffer_position()).map_err(|_| malformed())?;
        match event {
            Event::Comment(_) | Event::PI(_) => out.push(start..end),
            Event::Eof => return Ok(out),
            _ => {},
        }
    }
}

/// `fragment` without the bytes in `ranges` (increasing and disjoint).
pub(crate) fn without(fragment: &[u8], ranges: &[std::ops::Range<usize>]) -> Vec<u8> {
    let mut out = Vec::with_capacity(fragment.len());
    let mut cursor = 0;
    for range in ranges {
        out.extend_from_slice(&fragment[cursor..range.start]);
        cursor = range.end;
    }
    out.extend_from_slice(&fragment[cursor..]);
    out
}

const XSI_NAMESPACE: &[u8] = b"http://www.w3.org/2001/XMLSchema-instance";

/// Refuse a text, paragraph, run or hyperlink edit of a part whose markup
/// holds a namespace declaration spelled with character references, or an
/// `xsi:type` attribute, whose value is a qualified name. Office
/// applications write neither, and an edit that moves, keeps or declares
/// markup around them cannot keep the meaning of every name and value.
pub(crate) fn refuse_unwritten_namespace_forms(xml: &[u8], operation: &'static str) -> Result<()> {
    if !may_hold_unwritten_namespace_forms(xml) {
        return Ok(());
    }
    let refusal = || {
        Error::refused(
            litchi_core::edit::RefusalKind::UnsupportedContent,
            operation,
            "the part declares a namespace with character references or types a value with \
             xsi:type, which Office applications do not write; edit it in an application \
             that rewrites the markup first",
        )
    };
    let mut reader = quick_xml::NsReader::from_reader(xml);
    loop {
        // Markup that does not parse is left to the edit, which reports it.
        let Ok(event) = reader.read_event() else {
            return Ok(());
        };
        match event {
            Event::Start(tag) | Event::Empty(tag) => {
                for attribute in tag.checked_attributes() {
                    let Ok(attribute) = attribute else {
                        return Ok(());
                    };
                    if is_declaration(attribute.key.as_ref()) {
                        // A reference that does not decode is reported as
                        // malformed markup by the edit itself.
                        if attribute.value.contains(&b'&')
                            && std::str::from_utf8(&attribute.value)
                                .is_ok_and(|value| quick_xml::escape::unescape(value).is_ok())
                        {
                            return Err(refusal());
                        }
                        continue;
                    }
                    let (resolved, local) = reader.resolver().resolve_attribute(attribute.key);
                    if local.as_ref() == b"type"
                        && matches!(resolved, ResolveResult::Bound(Namespace(uri)) if uri == XSI_NAMESPACE)
                    {
                        return Err(refusal());
                    }
                }
            },
            Event::Eof => return Ok(()),
            _ => {},
        }
    }
}

/// A byte scan that finds every part [`refuse_unwritten_namespace_forms`]
/// refuses: one with a namespace declaration whose value holds `&` or is
/// the XML Schema instance namespace. It may also find text that only
/// looks like such a declaration, which the parse then admits.
fn may_hold_unwritten_namespace_forms(xml: &[u8]) -> bool {
    memchr::memmem::find_iter(xml, b"xmlns").any(|at| {
        if !at
            .checked_sub(1)
            .is_some_and(|before| xml[before].is_ascii_whitespace())
        {
            return false;
        }
        let rest = &xml[at + 5..];
        let Some(equals) = rest.iter().position(|&byte| byte == b'=') else {
            return false;
        };
        let value = rest[equals + 1..].trim_ascii_start();
        let Some((&quote, value)) = value.split_first() else {
            return false;
        };
        if quote != b'"' && quote != b'\'' {
            return false;
        }
        let value = value
            .iter()
            .position(|&byte| byte == quote)
            .map_or(value, |end| &value[..end]);
        value.contains(&b'&') || value == XSI_NAMESPACE
    })
}

/// Whether `fragment` holds an `xml:id` identity, which may occur once.
pub(crate) fn holds_identity(fragment: &[u8]) -> Result<bool> {
    let mut reader = Reader::from_reader(fragment);
    loop {
        match reader.read_event().map_err(|_| malformed())? {
            Event::Start(tag) | Event::Empty(tag) => {
                for attribute in tag.checked_attributes() {
                    let attribute = attribute.map_err(|_| malformed())?;
                    if attribute.key.as_ref() == b"xml:id" {
                        return Ok(true);
                    }
                }
            },
            Event::Eof => return Ok(false),
            _ => {},
        }
    }
}

/// Whether `fragment` holds an extension entry (an element named `ext`)
/// with content: an attribute other than `uri` and namespace declarations,
/// or anything but whitespace (spelled, as character references or in a
/// character data section). What an extension means is unknown, so its
/// content may be an identity, an asset reference or text that must occur
/// only once.
pub(crate) fn holds_extension_content(fragment: &[u8]) -> Result<bool> {
    fn whitespace(bytes: &[u8]) -> bool {
        bytes.iter().all(u8::is_ascii_whitespace)
    }
    fn attributed(tag: &BytesStart<'_>) -> Result<bool> {
        for attribute in tag.checked_attributes() {
            let key = attribute.map_err(|_| malformed())?.key;
            let key = key.as_ref();
            if key != b"uri" && key != b"xmlns" && !key.starts_with(b"xmlns:") {
                return Ok(true);
            }
        }
        Ok(false)
    }
    let mut reader = Reader::from_reader(fragment);
    let mut inside = false;
    loop {
        let event = reader.read_event().map_err(|_| malformed())?;
        match (&event, inside) {
            (Event::Eof, _) => return Ok(false),
            (Event::Start(tag) | Event::Empty(tag), false)
                if tag.local_name().as_ref() == b"ext" =>
            {
                if attributed(tag)? {
                    return Ok(true);
                }
                inside = matches!(event, Event::Start(_));
            },
            (Event::End(_), true) => inside = false,
            (Event::Text(text), true) if whitespace(text) => {},
            (Event::CData(data), true) if whitespace(data) => {},
            (Event::GeneralRef(reference), true)
                if matches!(
                    reference.resolve_char_ref(),
                    Ok(Some(' ' | '\t' | '\n' | '\r'))
                ) => {},
            (_, true) => return Ok(true),
            _ => {},
        }
    }
}

/// `fragment` without each extension list (an element named `extLst`) that
/// holds extension content, for a copy that must not repeat it.
pub(crate) fn without_extension_content(fragment: &[u8]) -> Result<Vec<u8>> {
    let mut reader = Reader::from_reader(fragment);
    let mut ranges = Vec::new();
    // The start and depth of the open outermost `extLst`.
    let mut open: Option<(usize, usize)> = None;
    let mut depth = 0usize;
    loop {
        let start = usize::try_from(reader.buffer_position()).map_err(|_| malformed())?;
        let event = reader.read_event().map_err(|_| malformed())?;
        let end = usize::try_from(reader.buffer_position()).map_err(|_| malformed())?;
        match event {
            Event::Start(tag) => {
                if open.is_none() && tag.local_name().as_ref() == b"extLst" {
                    open = Some((start, depth));
                }
                depth += 1;
            },
            Event::End(_) => {
                depth = depth.checked_sub(1).ok_or_else(malformed)?;
                if let Some((list, at)) = open
                    && at == depth
                {
                    open = None;
                    if holds_extension_content(&fragment[list..end])? {
                        ranges.push(list..end);
                    }
                }
            },
            Event::Eof => return Ok(without(fragment, &ranges)),
            _ => {},
        }
    }
}

#[cfg(test)]
mod tests {
    use super::*;

    const DML: &[u8] = b"http://schemas.openxmlformats.org/drawingml/2006/main";

    fn scope(tags: &[&str]) -> NamespaceResolver {
        let mut scope = NamespaceResolver::default();
        for tag in tags {
            scope = inside(tag.as_bytes(), &scope).unwrap();
        }
        scope
    }

    #[test]
    fn an_inherited_binding_is_declared_where_the_new_place_rebinds_it() {
        let from =
            scope(&[r#"<b xmlns:q="http://schemas.openxmlformats.org/drawingml/2006/main">"#]);
        let to = scope(&[
            r#"<b xmlns:q="http://schemas.openxmlformats.org/drawingml/2006/main">"#,
            r#"<p xmlns:q="urn:unrelated">"#,
        ]);
        let moved = relocate(br#"<q:rPr lang="en-US"/>"#, &from, &to, "test").unwrap();
        assert_eq!(
            moved,
            br#"<q:rPr xmlns:q="http://schemas.openxmlformats.org/drawingml/2006/main" lang="en-US"/>"#
        );
        assert!(names(&moved, &to).unwrap()[0].in_space(DML));
    }

    #[test]
    fn equal_bindings_add_nothing_and_inner_declarations_are_kept() {
        let from =
            scope(&[r#"<p xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">"#]);
        let fragment = br#"<a:rPr><a:extLst><a:ext uri="u"><v:t xmlns:v="urn:v" v:k="1"/></a:ext></a:extLst></a:rPr>"#;
        assert_eq!(relocate(fragment, &from, &from, "test").unwrap(), fragment);
    }

    #[test]
    fn a_prefix_the_source_leaves_unbound_cannot_be_moved_under_a_binding() {
        let from = NamespaceResolver::default();
        let to = scope(&[r#"<p xmlns:v="urn:v">"#]);
        assert!(relocate(br#"<v:t/>"#, &from, &to, "test").is_err());
    }

    #[test]
    fn a_prefix_spelled_in_a_qualified_value_keeps_its_source_binding() {
        const XSI: &str = "http://www.w3.org/2001/XMLSchema-instance";
        let from = scope(&[&format!(
            r#"<p xmlns:x="{XSI}" xmlns:m="http://www.w3.org/2001/XMLSchema">"#
        )]);
        let to = scope(&[&format!(r#"<p xmlns:x="{XSI}" xmlns:m="urn:target">"#)]);
        let fragment =
            br#"<a:ext uri="urn:formatting"><v:k xmlns:v="urn:v" x:type="m:string"/></a:ext>"#;
        let moved = relocate(fragment, &from, &to, "test").unwrap();
        assert_eq!(
            moved,
            br#"<a:ext xmlns:m="http://www.w3.org/2001/XMLSchema" uri="urn:formatting"><v:k xmlns:v="urn:v" x:type="m:string"/></a:ext>"#
        );
        // A value prefix the source does not bind is left alone, and a URL
        // or a prefix equal at both places adds nothing.
        let plain = br#"<a:ext uri="https://example.org/x"><v:k xmlns:v="urn:v" v:q="z:local x:type"/></a:ext>"#;
        assert_eq!(relocate(plain, &from, &to, "test").unwrap(), plain);
    }

    #[test]
    fn the_spelling_of_a_binding_is_kept() {
        let from =
            scope(&[r#"<p xmlns:g="http://schemas.openxmlformats.org/drawingml/2006/ma&#x69;n">"#]);
        let to = scope(&[r#"<p xmlns:g="http://schemas.openxmlformats.org/drawingml/2006/main">"#]);
        let moved = relocate(br#"<g:r/>"#, &from, &to, "test").unwrap();
        assert_eq!(
            moved,
            br#"<g:r xmlns:g="http://schemas.openxmlformats.org/drawingml/2006/ma&#x69;n"/>"#
        );
    }

    #[test]
    fn generated_markup_may_not_rebind_or_drop_a_source_name() {
        let from = scope(&[
            r#"<p xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:v="urn:vendor">"#,
        ]);
        let source = br#"<a:rPr><v:tag/></a:rPr>"#;
        let drawing = |name: &Name| name.in_space(DML);
        let kept = scope(&[
            r#"<p xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:v="urn:vendor">"#,
        ]);
        keeps_sources(
            b"<a:r><a:rPr b=\"1\"><v:tag/></a:rPr></a:r>",
            &kept,
            &[(source, &from)],
            &drawing,
            "test",
        )
        .unwrap();
        let rebound = scope(&[
            r#"<p xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:v="urn:other">"#,
        ]);
        assert!(
            keeps_sources(
                b"<a:r><a:rPr><v:tag/></a:rPr></a:r>",
                &rebound,
                &[(source, &from)],
                &drawing,
                "test"
            )
            .is_err()
        );
    }
}
