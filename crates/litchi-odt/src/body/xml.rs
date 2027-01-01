//! Byte-level XML helpers for the body index: namespace prefixes, start-tag
//! attribute scanning, entity decoding and escaping.
//!
//! The scanner is linear in the tag length and never builds a map, so a
//! hostile tag with many attributes costs one pass.

use std::borrow::Cow;

use litchi_core::{Error, Result};

pub(crate) static AFTER_FONTS: &[&[u8]] =
    &[b"styles", b"automatic-styles", b"master-styles", b"body"];

/// Locate a style container or its insertion point before the body.
/// If font names are requested, scan through its closing tag as well.
#[cold]
pub(crate) fn style_container<'a>(
    xml: &'a str,
    prefixes: &Prefixes,
    name: &str,
    before: &[&[u8]],
    mut faces: Option<&mut Faces>,
) -> Result<(usize, Option<&'a str>)> {
    use quick_xml::events::Event;
    let offsets = crate::core::private::XmlOffsets::new(xml);
    let mut reader = quick_xml::Reader::from_str(xml);
    let mut depth = 0usize;
    let mut header = None;
    let mut root = "";
    loop {
        let at = offsets.position(reader.buffer_position())?;
        let event = reader
            .read_event()
            .map_err(|_| Error::InvalidFormat("invalid flat ODT style container".into()))?;
        match &event {
            Event::Start(tag) | Event::Empty(tag) => {
                let empty = matches!(event, Event::Empty(_));
                match (depth, prefixes.resolve(tag.name().as_ref())) {
                    (1, resolved)
                        if tag.local_name().as_ref() == name.as_bytes()
                            && if name == "font-face-decls" {
                                let start = &xml[at..offsets.position(reader.buffer_position())?];
                                face_binding(tag_name(start), start, "", root, Ns::Office)
                            } else {
                                matches!(resolved, Some((Ns::Office, _)))
                            } =>
                    {
                        let end = offsets.position(reader.buffer_position())?;
                        header = Some(&xml[at..end]);
                        if empty || faces.is_none() {
                            return Ok((at, header));
                        }
                    },
                    (1, Some((Ns::Office, local))) if before.contains(&local) => {
                        return Ok((at, None));
                    },
                    (0, _) if name == "font-face-decls" => {
                        root = &xml[at..offsets.position(reader.buffer_position())?]
                    },
                    (2, _) if tag.local_name().as_ref() == b"font-face" => {
                        if let (Some(names), Some(catalog)) = (faces.as_mut(), header) {
                            let end = offsets.position(reader.buffer_position())?;
                            record_face(names, &xml[at..end], catalog, root);
                        }
                    },
                    _ => {},
                }
                if !empty {
                    depth += 1;
                }
            },
            Event::End(_) => {
                if depth == 2 && header.is_some() {
                    return Ok((at, header));
                }
                depth = depth.saturating_sub(1);
            },
            Event::Eof => return Err(Error::InvalidFormat("flat ODT has no office body".into())),
            _ => {},
        }
    }
}

pub(super) type Faces = std::collections::HashMap<String, String>;

#[inline(never)]
pub(super) fn face_family<'a>(faces: &'a Faces, name: &str) -> Option<&'a str> {
    faces.get(name).map(String::as_str)
}

#[inline(never)]
pub(super) fn symbol_font(name: &str) -> bool {
    "Symbol|Wingdings|Wingdings 2|Wingdings 3|Webdings"
        .split('|')
        .any(|f| name.eq_ignore_ascii_case(f))
}

/// Resolve a face name against its own declarations before those of the
/// catalog and the part. Rebinding a prefix hides its outer meaning.
#[inline(never)]
pub(crate) fn face_binding(name: &str, tag: &str, catalog: &str, root: &str, ns: Ns) -> bool {
    let Some((prefix, _)) = name.split_once(':') else {
        return false;
    };
    for scope in [tag, catalog, root] {
        if scope.contains("xmlns:")
            && let Some((_, uri)) =
                attributes(scope).find(|(k, _)| k.strip_prefix("xmlns:") == Some(prefix))
        {
            return unescape(uri) == ns.uri();
        }
    }
    false
}

// XML normalizes literal whitespace before expanding character references.
fn face_attribute(key: &str, raw: &str) -> String {
    use quick_xml::{XmlVersion, events::attributes::Attribute};
    Attribute::from((key.as_bytes(), raw.as_bytes()))
        .normalized_value(XmlVersion::Implicit1_0)
        .unwrap_or_else(|_| unescape(raw))
        .into_owned()
}

#[inline(never)]
fn record_face(faces: &mut Faces, tag: &str, catalog: &str, root: &str) {
    let bound = |key, ns| face_binding(key, tag, catalog, root, ns);
    if !bound(tag_name(tag), Ns::Style) {
        return;
    }
    let mut id = None;
    let mut family = String::new();
    let mut symbol = None;
    for (key, raw) in attributes(tag) {
        if key.ends_with(":name") && bound(key, Ns::Style) {
            id = Some(face_attribute(key, raw));
        } else if key.ends_with(":font-family") && bound(key, Ns::Svg) {
            family = face_attribute(key, raw);
        } else if key.ends_with(":font-charset") && bound(key, Ns::Style) {
            symbol = Some(unescape(raw).eq_ignore_ascii_case("x-symbol"));
        }
    }
    if let Some(id) = id {
        if id != family {
            family = super::properties::scripts::unquote(&family).to_owned();
        }
        // Reserve the identifier even if its charset prevents reuse.
        if symbol.is_some_and(|s| s != symbol_font(&family)) {
            family.clear();
        }
        faces.insert(id, family);
    }
}

/// The OpenDocument namespaces the body index distinguishes.
#[derive(Clone, Copy, Debug, PartialEq, Eq, Hash)]
pub(crate) enum Ns {
    Office,
    Text,
    Table,
    Draw,
    Style,
    Fo,
    Xlink,
    Svg,
    Dc,
    Meta,
    Xml,
    Loext,
    Form,
}

impl Ns {
    pub(crate) const ALL: [Self; 13] = [
        Self::Office,
        Self::Text,
        Self::Table,
        Self::Draw,
        Self::Style,
        Self::Fo,
        Self::Xlink,
        Self::Svg,
        Self::Dc,
        Self::Meta,
        Self::Xml,
        Self::Loext,
        Self::Form,
    ];

    pub(crate) const fn uri(self) -> &'static str {
        use litchi_odf_common::namespace as ns;
        match self {
            Self::Office => ns::OFFICENS,
            Self::Text => ns::TEXTNS,
            Self::Table => ns::TABLENS,
            Self::Draw => ns::DRAWNS,
            Self::Style => ns::STYLENS,
            Self::Fo => ns::FONS,
            Self::Xlink => ns::XLINKNS,
            Self::Svg => ns::SVGNS,
            Self::Dc => ns::DCNS,
            Self::Meta => ns::METANS,
            Self::Xml => ns::XMLNS,
            Self::Loext => ns::LOEXTNS,
            Self::Form => ns::FORMNS,
        }
    }

    /// The conventional prefix, used when the part does not declare one.
    pub(crate) const fn conventional(self) -> &'static str {
        match self {
            Self::Office => "office",
            Self::Text => "text",
            Self::Table => "table",
            Self::Draw => "draw",
            Self::Style => "style",
            Self::Fo => "fo",
            Self::Xlink => "xlink",
            Self::Svg => "svg",
            Self::Dc => "dc",
            Self::Meta => "meta",
            Self::Xml => "xml",
            Self::Loext => "loext",
            Self::Form => "form",
        }
    }

    const fn slot(self) -> usize {
        self as usize
    }
}

/// The prefixes one XML part binds to the namespaces of [`Ns`], read from
/// its root element (where every ODF producer declares them).
#[derive(Clone, Debug, Default)]
pub(crate) struct Prefixes {
    bound: [Option<Box<str>>; Ns::ALL.len()],
    scope: Option<Box<Bindings>>,
    pub(super) tags: litchi_odf_common::drawing::style::StyleTags,
}

impl Prefixes {
    /// Read the `xmlns:*` declarations of the first start tag of `xml`.
    pub(crate) fn of_root(xml: &str) -> Self {
        let mut prefixes = Self::default();
        let bytes = xml.as_bytes();
        let mut cursor = 0;
        // Skip the declaration, comments and processing instructions.
        while let Some(offset) = memchr::memchr(b'<', &bytes[cursor..]) {
            let start = cursor + offset;
            match bytes.get(start + 1) {
                Some(b'?' | b'!') => {
                    cursor = start + 1;
                },
                Some(_) => {
                    if let Some(end) = tag_end(bytes, start) {
                        for (name, value) in attributes(&xml[start..end]) {
                            if let Some(prefix) = name.strip_prefix("xmlns:") {
                                let value = unescape(value);
                                if let Some(ns) = Ns::ALL.iter().find(|ns| ns.uri() == value)
                                    && (!matches!(ns, Ns::Style | Ns::Draw | Ns::Fo)
                                        || prefixes.bound[ns.slot()].is_none()
                                        || prefix == ns.conventional())
                                {
                                    prefixes.bound[ns.slot()] = Some(prefix.into());
                                }
                            }
                        }
                    }
                    break;
                },
                None => break,
            }
        }
        prefixes
    }

    /// Settings keep all aliases for reads and a stable spelling for new attributes.
    pub(crate) fn page(root: &str) -> Option<Self> {
        let mut names = Self::default();
        names.style_bindings(root)?;
        Some(names)
    }

    #[inline(never)]
    pub(crate) fn style_bindings(&mut self, tag: &str) -> Option<()> {
        let scope = self.scope.get_or_insert_with(Default::default);
        scope.overlay(tag, None, Some(&mut self.bound));
        // Never write a property through a shadowed writer prefix.
        for ns in [Ns::Style, Ns::Fo] {
            if self.shadowed(ns) {
                return None;
            }
        }
        Some(())
    }

    /// A layout using more than one explicit style or formatting prefix
    /// requires alias resolution, even when both are declared at the root.
    pub(crate) fn page_aliases(&self) -> bool {
        self.scope.as_ref().is_some_and(|scope| {
            scope.0.iter().any(|(prefix, &slot)| {
                !prefix.is_empty()
                    && [Ns::Style, Ns::Fo]
                        .into_iter()
                        .any(|ns| slot == ns.slot() && prefix != self.prefix(ns))
            })
        })
    }

    pub(crate) fn shadowed(&self, ns: Ns) -> bool {
        self.scope
            .as_ref()
            .and_then(|b| b.index(self.prefix(ns)))
            .is_some_and(|held| held != ns.slot())
    }

    /// Namespace declarations apply to the element carrying them, not to siblings.
    #[inline(never)]
    pub(crate) fn scoped(&self, tag: &str) -> Option<Cow<'_, Self>> {
        if !tag.contains("xmlns") {
            return Some(Cow::Borrowed(self));
        }
        let mut p = self.clone();
        p.style_bindings(tag)?;
        Some(Cow::Owned(p))
    }

    pub(crate) fn element(&self, tag: &str, ns: Ns, local: &str) -> bool {
        self.scope
            .as_ref()
            .is_some_and(|scope| scope.matches(tag_name(tag).as_bytes(), true, ns, local, None))
    }

    pub(super) fn styles(xml: &str) -> Self {
        let mut p = Self::of_root(xml);
        p.tags = litchi_odf_common::drawing::style::StyleTags::read(
            xml,
            [
                p.prefix(Ns::Style),
                p.prefix(Ns::Draw),
                p.prefix(Ns::Fo),
                "presentation",
            ],
        );
        p
    }

    pub(super) fn style_name<'a>(&self, start: u32, raw: &'a [u8]) -> Option<(Ns, &'a [u8])> {
        let name = self
            .tags
            .get(start as usize)
            .map_or(raw, |tag| tag_name(tag).as_bytes());
        Some((self.resolve(name)?.0, tag_name_local(raw)))
    }

    /// The prefix bound to `ns`, or its conventional spelling.
    #[inline(never)]
    pub(crate) fn prefix(&self, ns: Ns) -> &str {
        if ns == Ns::Xml {
            return "xml";
        }
        self.bound[ns.slot()]
            .as_deref()
            .unwrap_or_else(|| ns.conventional())
    }

    /// Whether the part declares a prefix for `ns`.
    pub(crate) fn is_bound(&self, ns: Ns) -> bool {
        ns == Ns::Xml || self.bound[ns.slot()].is_some()
    }

    /// Select the actual prefix of a link whose binding is local to the body.
    pub(super) fn with_xlink(&self, prefix: &str) -> Self {
        // Scoped hyperlinks need the prefix spellings alone. Style tags
        // may contain a copy of every style in the part.
        let mut names = Self {
            bound: self.bound.clone(),
            ..Self::default()
        };
        names.bound[Ns::Xlink.slot()] = Some(prefix.into());
        names
    }

    /// The namespace a prefix is bound to, if it is one of [`Ns`].
    pub(crate) fn namespace(&self, prefix: &[u8]) -> Option<Ns> {
        if let Some(scope) = &self.scope {
            return scope.lookup(prefix, None);
        }
        if prefix == b"xml" {
            return Some(Ns::Xml);
        }
        Ns::ALL.iter().copied().find(|ns| {
            self.bound[ns.slot()].as_deref().map_or_else(
                || ns.conventional().as_bytes() == prefix,
                |bound| bound.as_bytes() == prefix,
            )
        })
    }

    /// Whether the qualified `name` is `ns:local`.
    #[inline(never)]
    pub(crate) fn is(&self, name: &[u8], ns: Ns, local: &str) -> bool {
        if let Some(scope) = &self.scope {
            return scope.matches(name, false, ns, local, None);
        }
        let prefix = self.prefix(ns).as_bytes();
        name.len() == prefix.len() + 1 + local.len()
            && name.starts_with(prefix)
            && name[prefix.len()] == b':'
            && &name[prefix.len() + 1..] == local.as_bytes()
    }

    /// Split a qualified name into its namespace and local name.
    #[inline(never)]
    pub(crate) fn resolve<'n>(&self, name: &'n [u8]) -> Option<(Ns, &'n [u8])> {
        let colon = memchr::memchr(b':', name)?;
        Some((self.namespace(&name[..colon])?, &name[colon + 1..]))
    }

    /// Write `ns:local` into `out`.
    /// Append `before`, the qualified name and `after`, such as `</text:p>`.
    #[inline(never)]
    pub(crate) fn tag(&self, out: &mut String, before: &str, ns: Ns, local: &str, after: &str) {
        out.push_str(before);
        self.push_name(out, ns, local);
        out.push_str(after);
    }

    #[inline(never)]
    pub(crate) fn push_name(&self, out: &mut String, ns: Ns, local: &str) {
        out.push_str(self.prefix(ns));
        out.push(':');
        out.push_str(local);
    }
}

/// `text` with the line breaks spelled `to`.
#[inline(never)]
pub(super) fn spell_breaks(text: &str, from: char, to: &str) -> String {
    text.replace(from, to)
}

/// The offset just past the `>` closing the tag that starts at `start`.
#[inline(never)]
pub(crate) fn tag_end(bytes: &[u8], start: usize) -> Option<usize> {
    let mut quote = None;
    let mut index = start + 1;
    while index < bytes.len() {
        let byte = bytes[index];
        match quote {
            Some(open) if byte == open => quote = None,
            Some(_) => {},
            None => match byte {
                b'"' | b'\'' => quote = Some(byte),
                b'>' => return Some(index + 1),
                _ => {},
            },
        }
        index += 1;
    }
    None
}

/// The qualified name of the tag `tag` (starting with `<`).
#[inline(never)]
pub(crate) fn tag_name(tag: &str) -> &str {
    let body = tag.trim_start_matches('<').trim_start_matches('/');
    let end = body
        .find(|c: char| c.is_ascii_whitespace() || c == '/' || c == '>')
        .unwrap_or(body.len());
    &body[..end]
}

/// The local part of a qualified element name (`math` of `math:math`).
pub(crate) fn tag_name_local(name: &[u8]) -> &[u8] {
    match memchr::memchr(b':', name) {
        Some(colon) => &name[colon + 1..],
        None => name,
    }
}

/// The decoded value of `ns:local` in `tag`.
#[inline(never)]
pub(crate) fn attribute<'a>(
    tag: &'a str,
    p: &Prefixes,
    ns: Ns,
    local: &str,
) -> Option<Cow<'a, str>> {
    attributes(tag).find_map(|(key, v)| p.is(key.as_bytes(), ns, local).then(|| unescape(v)))
}

/// The empty key binds unprefixed elements only. A local rebinding to
/// an unrelated URI masks any inherited binding for that name.
#[derive(Default, Clone, Debug)]
pub(crate) struct Bindings(std::collections::HashMap<String, usize>);

impl Bindings {
    pub(crate) fn new(root: &str, catalog: &str) -> Self {
        let mut names = Self::default();
        names.overlay(root, None, None);
        names.overlay(catalog, None, None);
        names
    }

    #[inline(never)]
    fn overlay(
        &mut self,
        tag: &str,
        outer: Option<&Self>,
        mut preferred: Option<&mut [Option<Box<str>>]>,
    ) {
        for (key, value) in attributes(tag) {
            let Some(prefix) = declaration(key) else {
                continue;
            };
            let value = unescape(value);
            let ns = [Ns::Style, Ns::Svg, Ns::Fo, Ns::Office, Ns::Loext, Ns::Text]
                .into_iter()
                .find(|n| n.uri() == value);
            if let Some(bound) = preferred.as_deref_mut()
                && !prefix.is_empty()
                && let Some(n) = ns
                && (n == Ns::Office || bound[n.slot()].is_none())
            {
                bound[n.slot()] = Some(prefix.into());
            }
            if ns.is_some()
                || self.index(prefix).is_some()
                || outer.is_some_and(|n| n.index(prefix).is_some())
                || preferred.is_some() && matches!(prefix, "fo" | "style" | "loext")
            {
                // Reuse the string-to-index map used by style names. The
                // end index masks an outer binding to an unrelated URI.
                self.0
                    .insert(prefix.into(), ns.map_or(Ns::ALL.len(), Ns::slot));
            }
        }
    }

    #[inline(never)]
    fn index(&self, prefix: &str) -> Option<usize> {
        self.0.get(prefix).copied()
    }

    #[inline(never)]
    fn lookup(&self, prefix: &[u8], outer: Option<&Self>) -> Option<Ns> {
        let prefix = std::str::from_utf8(prefix).ok()?;
        let slot = self.index(prefix).or_else(|| outer?.index(prefix))?;
        Ns::ALL.get(slot).copied()
    }

    pub(crate) fn binds(&self, prefix: &str, ns: Ns) -> bool {
        self.index(prefix) == Some(ns.slot())
    }

    #[inline(never)]
    fn matches(
        &self,
        name: &[u8],
        element: bool,
        ns: Ns,
        local: &str,
        outer: Option<&Self>,
    ) -> bool {
        let (key, suffix) = match memchr::memchr(b':', name) {
            Some(i) => (&name[..i], &name[i + 1..]),
            None if element => (&[][..], name),
            None => return false,
        };
        suffix == local.as_bytes() && self.lookup(key, outer) == Some(ns)
    }

    #[inline(never)]
    pub(crate) fn face<'t>(&'t self, tag: &'t str) -> Face<'t> {
        let mut local = Self::default();
        if tag.contains("xmlns") {
            local.overlay(tag, Some(self), None);
        }
        Face {
            tag,
            local,
            catalog: self,
        }
    }
}

pub(crate) fn declaration(key: &str) -> Option<&str> {
    if key == "xmlns" {
        Some("")
    } else {
        key.strip_prefix("xmlns:")
    }
}

pub(crate) struct Face<'a> {
    tag: &'a str,
    local: Bindings,
    catalog: &'a Bindings,
}

impl<'a> Face<'a> {
    fn matches(&self, name: &str, element: bool, ns: Ns, local: &str) -> bool {
        self.local
            .matches(name.as_bytes(), element, ns, local, Some(self.catalog))
    }

    #[inline(never)]
    fn attribute(&self, ns: Ns, local: &str) -> Option<Cow<'a, str>> {
        attributes(self.tag)
            .find_map(|(k, v)| self.matches(k, false, ns, local).then(|| unescape(v)))
    }

    pub(crate) fn face_name(&self) -> Option<Cow<'a, str>> {
        if !self.matches(tag_name(self.tag), true, Ns::Style, "font-face") {
            return None;
        }
        self.attribute(Ns::Style, "name")
    }

    pub(crate) fn font_family(&self) -> Option<Cow<'a, str>> {
        self.attribute(Ns::Svg, "font-family")
    }
}

#[cfg(test)]
std::thread_local!(pub(crate) static CATALOG_READS: std::cell::Cell<usize> = const { std::cell::Cell::new(0) });

/// The raw (still escaped) attributes of one start tag, in source order.
#[inline(never)]
pub(crate) fn attributes(tag: &str) -> Attributes<'_> {
    let name = tag_name(tag);
    #[cfg(test)]
    if tag_name_local(name.as_bytes()) == b"font-face-decls" {
        CATALOG_READS.set(CATALOG_READS.get() + 1);
    }
    // The name is a part of `tag`, so its position needs no search.
    let offset = name.as_ptr() as usize - tag.as_ptr() as usize + name.len();
    Attributes {
        rest: &tag[offset..],
    }
}

/// An iterator over `(name, raw value)` pairs of a start tag.
pub(crate) struct Attributes<'a> {
    rest: &'a str,
}

impl<'a> Iterator for Attributes<'a> {
    type Item = (&'a str, &'a str);

    fn next(&mut self) -> Option<Self::Item> {
        let rest = self.rest.trim_start();
        // A byte scan: every delimiter is ASCII, so the position is a char
        // boundary (and the scan stays inlined into each caller).
        let name_end = rest.bytes().position(|byte| {
            byte == b'=' || byte.is_ascii_whitespace() || byte == b'>' || byte == b'/'
        })?;
        let name = &rest[..name_end];
        if name.is_empty() {
            self.rest = "";
            return None;
        }
        let after = rest[name_end..].trim_start();
        let after = after.strip_prefix('=')?.trim_start();
        let quote = after.chars().next()?;
        if quote != '"' && quote != '\'' {
            self.rest = "";
            return None;
        }
        let value_rest = &after[1..];
        let quote = if quote == '"' { b'"' } else { b'\'' };
        let close = value_rest.bytes().position(|byte| byte == quote)?;
        let value = &value_rest[..close];
        self.rest = &value_rest[close + 1..];
        Some((name, value))
    }
}

/// The byte range (relative to `tag`) of the whole `name="value"` pair named
/// `qualified`, and of its value.
pub(crate) fn attribute_span(
    tag: &str,
    qualified: &str,
) -> Option<(std::ops::Range<usize>, std::ops::Range<usize>)> {
    let base = tag.as_ptr() as usize;
    for (name, value) in attributes(tag) {
        if name == qualified {
            let name_start = name.as_ptr() as usize - base;
            let value_start = value.as_ptr() as usize - base;
            let value_end = value_start + value.len();
            // Include the closing quote.
            return Some((name_start..value_end + 1, value_start..value_end));
        }
    }
    None
}

/// Decode the five predefined entities and numeric character references.
/// Borrows when `raw` holds no reference.
pub(crate) fn unescape(raw: &str) -> Cow<'_, str> {
    if !raw.contains('&') {
        return Cow::Borrowed(raw);
    }
    let mut out = String::with_capacity(raw.len());
    let mut rest = raw;
    while let Some(index) = rest.find('&') {
        out.push_str(&rest[..index]);
        rest = &rest[index..];
        let Some(end) = rest.find(';') else {
            out.push_str(rest);
            return Cow::Owned(out);
        };
        let entity = &rest[1..end];
        let decoded = match entity {
            "amp" => Some('&'),
            "lt" => Some('<'),
            "gt" => Some('>'),
            "quot" => Some('"'),
            "apos" => Some('\''),
            _ => entity.strip_prefix('#').and_then(|number| {
                let value = match number
                    .strip_prefix('x')
                    .or_else(|| number.strip_prefix('X'))
                {
                    Some(hex) => u32::from_str_radix(hex, 16).ok(),
                    None => number.parse().ok(),
                };
                value.and_then(char::from_u32)
            }),
        };
        match decoded {
            Some(character) => out.push(character),
            None => out.push_str(&rest[..=end]),
        }
        rest = &rest[end + 1..];
    }
    out.push_str(rest);
    Cow::Owned(out)
}

/// Escape character data or an attribute value.
pub(crate) fn escape_into(out: &mut String, text: &str) {
    for character in text.chars() {
        match character {
            '&' => out.push_str("&amp;"),
            '<' => out.push_str("&lt;"),
            '>' => out.push_str("&gt;"),
            '"' => out.push_str("&quot;"),
            '\'' => out.push_str("&apos;"),
            other => out.push(other),
        }
    }
}

/// Refuse text no XML 1.0 document can carry.
pub(crate) fn check_text(text: &str, field: &str) -> Result<()> {
    if text.len() > super::MAX_TEXT_BYTES {
        return Err(Error::InvalidFormat(format!(
            "ODT {field} exceeds {} bytes",
            super::MAX_TEXT_BYTES
        )));
    }
    check_characters(text, field)
}

pub(crate) fn check_characters(text: &str, field: &str) -> Result<()> {
    if let Some(character) = text
        .chars()
        .find(|c| matches!(*c as u32, 0..=0x8 | 0xb | 0xc | 0xe..=0x1f | 0xfffe | 0xffff))
    {
        return Err(Error::InvalidFormat(format!(
            "ODT {field} contains U+{:04X}, which XML cannot carry",
            character as u32
        )));
    }
    Ok(())
}

/// Encode plain text as ODF inline content: runs of spaces become
/// `text:s`, tabs `text:tab` and line feeds `text:line-break`, so the
/// published markup keeps every character (ODF collapses white space in
/// character data).
pub(crate) fn encode_text(out: &mut String, prefixes: &Prefixes, text: &str) {
    encode_text_with_prefix(out, prefixes.prefix(Ns::Text), text);
}

pub(crate) fn encode_text_with_prefix(out: &mut String, text_prefix: &str, text: &str) {
    let mut chars = text.chars().peekable();
    let mut after_text = false;
    while let Some(character) = chars.next() {
        match character {
            ' ' => {
                // A literal space between controls would form a whitespace-only
                // XML node. Only leave one literal next to character data.
                let mut count = 1usize;
                while chars.peek() == Some(&' ') {
                    chars.next();
                    count += 1;
                }
                let literal = usize::from(after_text && chars.peek().is_some());
                if literal == 1 {
                    out.push(' ');
                }
                let encoded = count - literal;
                if encoded == 1 {
                    out.push('<');
                    out.push_str(text_prefix);
                    out.push_str(":s/>");
                } else if encoded > 1 {
                    out.push('<');
                    out.push_str(text_prefix);
                    out.push_str(":s ");
                    out.push_str(text_prefix);
                    out.push_str(":c=\"");
                    out.push_str(&encoded.to_string());
                    out.push_str("\"/>");
                }
            },
            '\t' => {
                out.push('<');
                out.push_str(text_prefix);
                out.push_str(":tab/>");
            },
            '\n' => {
                out.push('<');
                out.push_str(text_prefix);
                out.push_str(":line-break/>");
            },
            '\r' => {},
            other => {
                let mut buffer = [0; 4];
                escape_into(out, other.encode_utf8(&mut buffer));
            },
        }
        after_text = !matches!(character, '\t' | '\n' | '\r');
    }
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn attributes_scan_quotes_and_spacing() {
        let tag = r#"<text:p text:style-name="P1"  xml:id = 'a&amp;b' >"#;
        let pairs: Vec<_> = attributes(tag).collect();
        assert_eq!(
            pairs,
            vec![("text:style-name", "P1"), ("xml:id", "a&amp;b")]
        );
        assert_eq!(unescape("a&amp;b&#x41;&#66;"), "a&bAB");
        let (whole, value) = attribute_span(tag, "text:style-name").unwrap();
        assert_eq!(&tag[whole], r#"text:style-name="P1""#);
        assert_eq!(&tag[value], "P1");
    }

    #[test]
    fn encode_text_keeps_every_space() {
        let prefixes = Prefixes::default();
        let mut out = String::new();
        encode_text(&mut out, &prefixes, " a  b\tc\n<");
        assert_eq!(
            out,
            "<text:s/>a <text:s/>b<text:tab/>c<text:line-break/>&lt;"
        );
        let mut trailing = String::new();
        encode_text(&mut trailing, &prefixes, "a ");
        assert_eq!(trailing, "a<text:s/>");
    }
}
