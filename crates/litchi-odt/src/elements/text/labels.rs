//! Counter state shared by the text, sequential and ordered projections.
//! A list instance owns counters. A continuation can change the style used
//! to display them without changing which sequence is advanced.

use super::{TEXT_NAMESPACE, TextAttributeResolver, XML_NAMESPACE, attr};
use crate::elements::xml::{OFFICE_NAMESPACE, STYLE_NAMESPACE, is_bound};
use quick_xml::{
    NsReader, XmlVersion,
    events::{BytesStart, Event},
    name::ResolveResult,
};
use std::{
    collections::{HashMap, HashSet},
    fmt::Write,
};

/// The generated marker of a numbered or bulleted block, without indentation.
#[derive(Clone, Debug, PartialEq, Eq)]
pub struct ListLabel {
    /// Zero-based index in the visible sequence of paragraphs and headings.
    pub block_index: usize,
    /// One-based list or outline level.
    pub level: usize,
    /// Displayed label, including any prefix and suffix.
    pub text: String,
    /// Whether this is a bullet rather than a counter.
    pub bullet: bool,
}

impl ListLabel {
    /// Plain-text substitute for symbol-font bullets. Writer repeats its
    /// tenth level for deeper items.
    #[must_use]
    pub fn plain_marker(&self) -> &str {
        if self.bullet {
            ["•", "◦", "▪"][self.level.clamp(1, 10).saturating_sub(1) % 3]
        } else {
            &self.text
        }
    }

    pub(crate) fn prefix(mut self) -> String {
        // Symbol-font bullets frequently use private character codes.
        // Writer's plain-text filter substitutes a glyph by nesting level.
        if self.bullet {
            return format!("{} ", self.plain_marker());
        }
        if !self.text.ends_with(char::is_whitespace) {
            self.text.push(' ');
        }
        self.text
    }
}

struct Level {
    format: String,
    prefix: String,
    suffix: String,
    bullet: bool,
    sync: bool,
    start: u32,
    display: usize,
}

impl Level {
    fn parse(reader: &NsReader<&[u8]>, e: &BytesStart<'_>, bullet: bool) -> Option<(usize, Self)> {
        let mut level = None;
        let mut template = None;
        let mut format = None;
        let mut properties = Self {
            format: String::new(),
            bullet,
            prefix: String::new(),
            suffix: String::new(),
            sync: false,
            start: 1,
            display: 1,
        };
        for a in e.attributes().with_checks(false).flatten() {
            let (ResolveResult::Bound(ns), local) = reader.resolver().resolve_attribute(a.key)
            else {
                continue;
            };
            let value = || {
                let v = a
                    .decoded_and_normalized_value(XmlVersion::Implicit1_0, reader.decoder())
                    .ok()?;
                (v.len() <= crate::list_style::MAX_VALUE).then_some(v)
            };
            match (ns.as_ref(), local.as_ref()) {
                (ns, b"num-list-format")
                    if ns == litchi_odf_common::namespace::LOEXTNS.as_bytes() =>
                {
                    template = Some(value()?.into_owned());
                },
                (TEXT_NAMESPACE, b"level") => level = value()?.parse::<usize>().ok(),
                (TEXT_NAMESPACE, b"bullet-char") if bullet => format = Some(value()?.into_owned()),
                (STYLE_NAMESPACE, b"num-format") if !bullet => format = Some(value()?.into_owned()),
                (STYLE_NAMESPACE, b"num-prefix") => properties.prefix = value()?.into_owned(),
                (STYLE_NAMESPACE, b"num-suffix") => properties.suffix = value()?.into_owned(),
                (STYLE_NAMESPACE, b"num-letter-sync") => {
                    properties.sync = matches!(value()?.as_ref(), "true" | "1")
                },
                (TEXT_NAMESPACE, b"start-value") => {
                    properties.start = value()?.parse::<u32>().unwrap_or(1).min(32767)
                },
                (TEXT_NAMESPACE, b"display-levels") => {
                    properties.display = value()?.parse().unwrap_or(1)
                },
                _ => {},
            }
        }
        properties.format = if bullet {
            format?
        } else {
            format.unwrap_or_else(|| "1".into())
        };
        // Writer can store a single placeholder despite display-levels
        // including the ancestors of an imported Word list.
        if properties.display > 1
            && let Some(number) = template
                .as_deref()
                .and_then(|v| v.strip_prefix(&properties.prefix))
                .and_then(|v| v.strip_suffix(&properties.suffix))
                .and_then(|v| v.strip_prefix('%'))
                .and_then(|v| v.strip_suffix('%'))
                .and_then(|v| v.parse::<usize>().ok())
            && Some(number) == level
        {
            properties.display = 1;
        }
        Some((
            level.filter(|i| (1..=usize::from(crate::list_style::MAX_LEVEL)).contains(i))?,
            properties,
        ))
    }
}

#[derive(Default)]
struct Style {
    levels: HashMap<usize, Level>,
    consecutive: bool,
    outline: bool,
    bullets: bool,
}

impl Style {
    fn start(&self, level: usize) -> u32 {
        self.levels.get(&level).map_or(1, |l| l.start)
    }
}

/// The numeric state of one list, including any later continuations.
/// Use a separate state for each independent list and for the outline.
#[derive(Default)]
pub struct ListCounters {
    first: Option<u32>,
    deeper: Vec<u32>,
    last: Option<u32>,
}

impl ListCounters {
    /// Restart this one-based level and discard its descendants.
    pub fn reset(&mut self, level: usize) {
        if level <= 1 {
            self.first = None;
            self.last = None;
            self.deeper.clear();
        } else {
            self.deeper.truncate(level - 2);
        }
    }

    /// The current counter at the given one-based level, if visited.
    #[must_use]
    pub fn value(&self, level: usize) -> Option<u32> {
        if level == 1 {
            return self.first;
        }
        self.deeper.get(level.checked_sub(2)?).copied()
    }

    fn advance(&mut self, style: &Style, level: usize, start: Option<u32>) {
        let previous = if style.consecutive {
            self.last
        } else {
            self.value(level)
        };
        let next = start
            .or_else(|| previous?.checked_add(1))
            .unwrap_or_else(|| style.start(level));
        // Skipping a level consumes its initial counter. The display
        // depth is bounded and single-level sequences stay inline.
        if level == 1 {
            self.first = Some(next);
            self.deeper.clear();
        } else {
            self.first.get_or_insert_with(|| style.start(1));
            self.reset(level);
            for i in self.deeper.len() + 2..level {
                self.deeper.push(style.start(i));
            }
            self.deeper.push(next);
        }
        self.last = Some(next);
    }

    fn label(&self, style: &Style, level: usize, block_index: usize) -> Option<ListLabel> {
        let current = style.levels.get(&level);
        if current.is_none() && style.outline {
            return None;
        }
        let mut text = String::new();
        let bullet = current.map_or(style.bullets, |l| l.bullet);
        if bullet {
            text.push_str(current.map_or("•", |l| l.format.as_str()));
        } else if let Some(current) = current {
            text.reserve(current.prefix.len() + current.suffix.len() + 12);
            text.push_str(&current.prefix);
            if !current.format.is_empty() {
                let first = level.saturating_sub(current.display.max(1)) + 1;
                let mut separator = "";
                for i in first..=level {
                    let part = if i == level {
                        Some(current)
                    } else {
                        style.levels.get(&i)
                    };
                    let Some(part) = part else {
                        if !style.outline {
                            write!(text, "{separator}{}", self.value(i)?).ok()?;
                            separator = ".";
                        }
                        continue;
                    };
                    if part.format.is_empty() {
                        continue;
                    }
                    text.push_str(separator);
                    if !part.bullet {
                        number(
                            &mut text,
                            self.value(i).unwrap_or(part.start),
                            &part.format,
                            part.sync,
                        )?;
                    }
                    if text.len() > crate::list_style::MAX_VALUE {
                        return None;
                    }
                    separator = ".";
                }
            }
            text.push_str(&current.suffix);
        } else {
            write!(text, "{}.", self.value(level)?).ok()?;
        }
        (!text.trim().is_empty()).then_some(ListLabel {
            block_index,
            level,
            text,
            bullet,
        })
    }
}

fn number(out: &mut String, mut n: u32, format: &str, sync: bool) -> Option<()> {
    match format {
        _ if n == 0 => out.push('0'),
        "A" | "a" => {
            let base = format.as_bytes()[0];
            if sync {
                let repeats = (n - 1) / 26 + 1;
                if repeats > crate::list_style::MAX_VALUE as u32 {
                    return None;
                }
                out.extend(std::iter::repeat_n(
                    char::from(base + ((n - 1) % 26) as u8),
                    repeats as usize,
                ));
            } else {
                let mut digits = [0u8; 7];
                let mut pos = digits.len();
                while n > 0 {
                    pos -= 1;
                    n -= 1;
                    digits[pos] = base + (n % 26) as u8;
                    n /= 26;
                }
                out.push_str(std::str::from_utf8(&digits[pos..]).ok()?);
            }
        },
        "I" | "i" => {
            if n / 1000 > crate::list_style::MAX_VALUE as u32 {
                return None;
            }
            let start = out.len();
            for (value, digit) in [
                (1000, "M"),
                (900, "CM"),
                (500, "D"),
                (400, "CD"),
                (100, "C"),
                (90, "XC"),
                (50, "L"),
                (40, "XL"),
                (10, "X"),
                (9, "IX"),
                (5, "V"),
                (4, "IV"),
                (1, "I"),
            ] {
                while n >= value {
                    out.push_str(digit);
                    n -= value;
                }
            }
            if format == "i" {
                out[start..].make_ascii_lowercase();
            }
        },
        _ => write!(out, "{n}").ok()?,
    }
    Some(())
}

fn yes(v: Option<String>) -> bool {
    matches!(v.as_deref(), Some("true" | "1"))
}

fn valid_level(v: Option<String>) -> Option<usize> {
    v?.parse()
        .ok()
        .filter(|i| (1..=usize::from(crate::list_style::MAX_LEVEL)).contains(i))
}

#[derive(Clone, Copy)]
struct Active {
    depth: usize,
    style: usize,
    instance: usize,
    level: usize,
    item: Option<(usize, Option<u32>, usize)>,
}

// Writer often gives each continuation a fresh ID and refers only to the
// preceding one. Keep those aliases in one buffer. An out-of-order reference
// indexes each older name once, so forks never require a backwards scan.
#[derive(Default)]
struct ListIds {
    indexed: HashMap<Box<str>, usize>,
    names: String,
    starts: Vec<usize>,
    sequence: usize,
}

impl ListIds {
    fn len(&self) -> usize {
        self.indexed.len() + self.starts.len()
    }

    fn index(&mut self) {
        let ends = self
            .starts
            .iter()
            .copied()
            .skip(1)
            .chain(std::iter::once(self.names.len()));
        for (&start, end) in self.starts.iter().zip(ends) {
            self.indexed
                .insert(self.names[start..end].into(), self.sequence);
        }
        self.starts.clear();
        self.names.clear();
    }

    fn lookup(&mut self, id: &str) -> Option<usize> {
        if let Some(&start) = self.starts.last() {
            if &self.names[start..] == id {
                return Some(self.sequence);
            }
            self.index();
        }
        self.indexed.get(id).copied()
    }

    fn insert(&mut self, id: &str, sequence: usize) {
        if self.sequence != sequence {
            self.index();
            self.sequence = sequence;
        } else if self
            .starts
            .last()
            .is_some_and(|&start| &self.names[start..] == id)
        {
            return;
        }
        self.starts.push(self.names.len());
        self.names.push_str(id);
    }
}

/// The last list eligible for implicit continuation. A document body
/// and its notes share list identities, but count their items separately.
/// The caller assigns indices to styles and identities.
#[derive(Clone, Copy, Default)]
pub struct ListContinuation {
    previous: Option<(usize, usize)>,
}

impl ListContinuation {
    /// Select an identity before looking up its story-local counters.
    /// Pass `implicit` only for a continuation without an explicit ID.
    /// A resolved ID can restore an older list, even when the current
    /// story has not yet used it.
    #[must_use]
    pub fn resolve(self, style: usize, implicit: bool, named: Option<usize>) -> Option<usize> {
        if implicit {
            self.previous
                .filter(|&(prior, _)| prior == style)
                .map(|(_, id)| id)
        } else {
            named
        }
    }

    /// Make the selected or newly allocated identity eligible for the next list.
    pub fn remember(&mut self, style: usize, identity: usize) {
        self.previous = Some((style, identity));
    }
}

#[derive(Default)]
struct ListHistory {
    // Each identity indexes a body counter. Most lists never appear in a
    // note, so allocate their note counters only when needed.
    instances: Vec<ListCounters>,
    note_counters: HashMap<usize, ListCounters>,
    ids: ListIds,
    continuation: ListContinuation,
    // An identity can be open in both a body list and its notes. Count
    // open lists across suspensions, even after an implicit continuation.
    anonymous: Vec<(usize, usize)>,
}

impl ListHistory {
    fn counters(&mut self, identity: usize, note: bool) -> &mut ListCounters {
        if note {
            self.note_counters.entry(identity).or_default()
        } else {
            &mut self.instances[identity]
        }
    }

    fn fresh(&mut self, named: bool) -> usize {
        if !named && let Some(&(i, _)) = self.anonymous.iter().find(|(_, users)| *users == 0) {
            self.instances[i].reset(1);
            if let Some(counters) = self.note_counters.get_mut(&i) {
                counters.reset(1);
            }
            return i;
        }
        let i = self.instances.len();
        self.instances.push(ListCounters::default());
        if !named {
            self.anonymous.push((i, 0));
        }
        i
    }

    fn enter(&mut self, identity: usize) {
        if let Some((_, users)) = self.anonymous.iter_mut().find(|(i, _)| *i == identity) {
            *users += 1;
        }
    }

    fn leave(&mut self, identity: usize) {
        if let Some((_, users)) = self.anonymous.iter_mut().find(|(i, _)| *i == identity) {
            *users -= 1;
        }
    }
}

#[derive(Default)]
struct Story {
    headings: ListCounters,
    in_note: bool,
    first_note_block: bool,
    lists: ListHistory,
    active: Vec<Active>,
    header: Option<usize>,
}

#[derive(Default)]
struct ListAttrs<'a> {
    style: Option<std::borrow::Cow<'a, str>>,
    id: Option<std::borrow::Cow<'a, str>>,
    reference: Option<std::borrow::Cow<'a, str>>,
    resume: Option<bool>,
}

impl<'a> ListAttrs<'a> {
    fn read(r: &impl TextAttributeResolver, e: &'a BytesStart<'_>, numbered: bool) -> Self {
        let mut attrs = Self::default();
        for a in e.attributes().with_checks(false).flatten() {
            let Ok((ResolveResult::Bound(ns), key)) = r.resolve_attribute(a.key) else {
                continue;
            };
            let value = || {
                a.decoded_and_normalized_value(XmlVersion::Implicit1_0, r.decoder())
                    .ok()
                    .filter(|v| v.len() <= crate::list_style::MAX_VALUE)
            };
            match (ns.as_ref(), key.as_ref()) {
                (TEXT_NAMESPACE, b"style-name") => attrs.style = value(),
                (XML_NAMESPACE, b"id") if !numbered => attrs.id = value(),
                (TEXT_NAMESPACE, b"list-id") if numbered => attrs.id = value(),
                (TEXT_NAMESPACE, b"continue-list") => attrs.reference = value(),
                (TEXT_NAMESPACE, b"continue-numbering") => {
                    attrs.resume = value().map(|v| matches!(v.as_ref(), "true" | "1"))
                },
                _ => {},
            }
        }
        attrs
    }
}

/// Numbered and bulleted level definitions from ODT style declarations.
/// A style can be applied to multiple independent sequences.
#[derive(Default)]
pub struct ListStyles<'a> {
    roots: Vec<NsReader<&'a [u8]>>,
    pending: HashMap<usize, (usize, &'a str)>,
    styles: Vec<Style>,
    names: HashMap<String, usize>,
    unnumbered: HashSet<String>,
    outline: Option<usize>,
    default_list: Option<usize>,
}

impl<'a> ListStyles<'a> {
    pub(crate) fn needed(content: &str) -> bool {
        use crate::elements::xml::possible_element;
        let bytes = content.as_bytes();
        // Outline configurations in automatic styles can mention
        // text:outline-level even when there are no headings.
        possible_element(bytes, [b":list", b"<list"])
            || memchr::memmem::find(bytes, b"numbered-paragraph").is_some()
            || possible_element(bytes, [b":h", b"<h"])
    }

    /// Read the list styles used by a flat or packaged text document.
    #[must_use]
    pub fn from_xml(content: &'a str, styles: Option<&'a str>) -> Self {
        let mut this = Self::default();
        if Self::needed(content) {
            if let Some(xml) = styles {
                this.definitions(xml);
            }
            this.definitions(content);
            // Writer defaults a list with a missing style to bullets.
            // Standalone text fragments have no style context.
            if styles.is_some()
                || !this.styles.is_empty()
                || memchr::memmem::find(content.as_bytes(), b":styles").is_some()
                || memchr::memmem::find(content.as_bytes(), b":mimetype").is_some()
            {
                this.fallback();
            }
        }
        this
    }

    fn definitions(&mut self, xml: &'a str) {
        if memchr::memmem::find(xml.as_bytes(), b"level-style").is_none()
            && memchr::memmem::find(xml.as_bytes(), b"list-style").is_none()
        {
            return;
        }
        if self.index_definitions(xml) {
            return;
        }
        let mut reader = NsReader::from_str(xml);
        reader.config_mut().expand_empty_elements = true;
        let mut current = None;
        while let Ok(event) = reader.read_event() {
            let e = match event {
                Event::Eof => break,
                Event::End(e)
                    if matches!(e.local_name().as_ref(), b"list-style" | b"outline-style") =>
                {
                    current = None;
                    continue;
                },
                Event::Start(e) => e,
                _ => continue,
            };
            let name = e.local_name();
            if !matches!(
                name.as_ref(),
                b"body"
                    | b"style"
                    | b"text"
                    | b"list-style"
                    | b"outline-style"
                    | b"list-level-style-number"
                    | b"list-level-style-bullet"
                    | b"outline-level-style"
            ) {
                continue;
            }
            let ns = reader.resolver().resolve_element(e.name()).0;
            if is_bound(&ns, OFFICE_NAMESPACE) && matches!(name.as_ref(), b"body" | b"text") {
                break;
            }
            if name.as_ref() == b"style"
                && is_bound(&ns, STYLE_NAMESPACE)
                && memchr::memmem::find(e.attributes_raw(), b"list-style-name").is_some()
                && attr(&reader, &e, STYLE_NAMESPACE, b"list-style-name").as_deref() == Some("")
                && attr(&reader, &e, STYLE_NAMESPACE, b"family").as_deref() == Some("paragraph")
                && let Some(name) = attr(&reader, &e, STYLE_NAMESPACE, b"name")
            {
                self.unnumbered.insert(name);
            }
            if !is_bound(&ns, TEXT_NAMESPACE) {
                continue;
            }
            let t = |k: &[u8]| attr(&reader, &e, TEXT_NAMESPACE, k);
            let s = |k: &[u8]| attr(&reader, &e, STYLE_NAMESPACE, k);
            match name.as_ref() {
                b"list-style" | b"outline-style" => {
                    if self.styles.len() >= crate::list_style::MAX_STYLES {
                        break;
                    }
                    let id = self.styles.len();
                    if name.as_ref() == b"outline-style" {
                        self.outline = Some(id);
                    } else if let Some(name) = s(b"name") {
                        self.names.insert(name, id);
                    }
                    current = Some(id);
                    self.styles.push(Style {
                        outline: name.as_ref() == b"outline-style",
                        consecutive: yes(t(b"consecutive-numbering")),
                        ..Default::default()
                    });
                },
                b"list-level-style-number"
                | b"outline-level-style"
                | b"list-level-style-bullet" => {
                    let Some(id) = current else { continue };
                    let bullet = name.as_ref() == b"list-level-style-bullet";
                    if let Some((level, properties)) = Level::parse(&reader, &e, bullet) {
                        self.styles[id].levels.insert(level, properties);
                    }
                },
                _ => {},
            }
        }
    }

    // Writer emits many unused list styles, each containing ten levels.
    // When namespace bindings are fixed at the root and there is no markup
    // that can quote a start tag, index the lists by name and decode only
    // the levels visited by the body. Otherwise use the scoped XML reader.
    fn index_definitions(&mut self, xml: &'a str) -> bool {
        use memchr::memmem::{find, find_iter};
        use quick_xml::name::QName;
        let mut root = NsReader::from_str(xml);
        loop {
            match root.read_event() {
                Ok(Event::Decl(_) | Event::Text(_)) => {},
                Ok(Event::Start(e)) => {
                    if !is_bound(
                        &root.resolver().resolve_element(e.name()).0,
                        OFFICE_NAMESPACE,
                    ) {
                        return false;
                    }
                    // More than one spelling for an ODF name needs a scoped walk.
                    for a in e
                        .attributes()
                        .flatten()
                        .filter(|a| a.key.as_ref().starts_with(b"xmlns"))
                    {
                        if (a.value.as_ref() == TEXT_NAMESPACE && a.key.as_ref() != b"xmlns:text")
                            || (a.value.as_ref() == STYLE_NAMESPACE
                                && a.key.as_ref() != b"xmlns:style")
                        {
                            return false;
                        }
                    }
                    break;
                },
                _ => return false,
            }
        }
        let Ok(start) = crate::core::private::XmlOffsets::new(xml).position(root.buffer_position())
        else {
            return false;
        };
        let rest = &xml[start..];
        let part = find(rest.as_bytes(), b"<office:body").map_or(rest, |end| &rest[..end]);
        if !is_bound(
            &root.resolver().resolve_element(QName(b"text:list-style")).0,
            TEXT_NAMESPACE,
        ) || !is_bound(
            &root.resolver().resolve_attribute(QName(b"style:name")).0,
            STYLE_NAMESPACE,
        ) || ["xmlns", "<!", "<?"]
            .iter()
            .any(|m| find(part.as_bytes(), m.as_bytes()).is_some())
        {
            return false;
        }
        let read = |offset| match quick_xml::Reader::from_str(&part[offset..]).read_event() {
            Ok(Event::Start(e) | Event::Empty(e)) => Some(e),
            _ => None,
        };
        // Ignore explicit style opt-outs on non-paragraph families.
        let mut scanned = 0;
        for offset in find_iter(part.as_bytes(), b"list-style-name") {
            let Some(start) = memchr::memrchr(b'<', &part.as_bytes()[scanned..offset]) else {
                scanned = offset;
                continue;
            };
            scanned += start;
            if let Some(e) = read(scanned)
                && e.name().as_ref() == b"style:style"
                && attr(&root, &e, STYLE_NAMESPACE, b"list-style-name").as_deref() == Some("")
                && attr(&root, &e, STYLE_NAMESPACE, b"family").as_deref() == Some("paragraph")
                && let Some(name) = attr(&root, &e, STYLE_NAMESPACE, b"name")
            {
                self.unnumbered.insert(name);
            }
            scanned = offset;
        }
        for (tag, close, outline) in [
            ("<text:list-style", "</text:list-style", false),
            ("<text:outline-style", "</text:outline-style", true),
        ] {
            // Match the name first. XML permits whitespace before '>'.
            let closing = memchr::memmem::Finder::new(close.as_bytes());
            let mut end = 0;
            for offset in find_iter(part.as_bytes(), tag.as_bytes()) {
                if offset < end || self.styles.len() >= crate::list_style::MAX_STYLES {
                    continue;
                }
                let source = &part[offset..];
                let mut reader = quick_xml::Reader::from_str(source);
                let (e, empty) = match reader.read_event() {
                    Ok(Event::Start(e)) => (e, false),
                    Ok(Event::Empty(e)) => (e, true),
                    _ => continue,
                };
                if e.name().as_ref() != &tag.as_bytes()[1..] {
                    continue;
                }
                let Ok(end_tag) = crate::core::private::XmlOffsets::new(source)
                    .position(reader.buffer_position())
                else {
                    return false;
                };
                let body = offset + end_tag;
                let tail = &source[end_tag..];
                let len = if empty {
                    0
                } else if let Some(len) = closing.find_iter(tail.as_bytes()).find(|&at| {
                    tail.as_bytes()[at + close.len()..]
                        .trim_ascii_start()
                        .starts_with(b">")
                }) {
                    len
                } else {
                    break;
                };
                end = body + len;
                let id = self.styles.len();
                if outline {
                    self.outline = Some(id);
                } else if let Some(name) = attr(&root, &e, STYLE_NAMESPACE, b"name") {
                    self.names.insert(name, id);
                }
                self.styles.push(Style {
                    outline,
                    consecutive: yes(attr(&root, &e, TEXT_NAMESPACE, b"consecutive-numbering")),
                    ..Default::default()
                });
                self.pending.insert(id, (self.roots.len(), &tail[..len]));
            }
        }
        self.roots.push(root);
        true
    }

    fn resolve(&mut self, id: usize, level: usize) {
        let properties = &mut self.styles[id].levels;
        if self.pending.is_empty() || properties.contains_key(&level) {
            return;
        }
        let Some((source, remainder)) = self.pending.get_mut(&id) else {
            return;
        };
        while let Some(at) = memchr::memmem::find(remainder.as_bytes(), b"<text:") {
            let rest = &remainder[at..];
            *remainder = &rest[6..];
            let Ok(Event::Start(e) | Event::Empty(e)) =
                quick_xml::Reader::from_str(rest).read_event()
            else {
                continue;
            };
            let bullet = match e.name().as_ref() {
                b"text:list-level-style-number" | b"text:outline-level-style" => false,
                b"text:list-level-style-bullet" => true,
                _ => continue,
            };
            if let Some((i, definition)) = Level::parse(&self.roots[*source], &e, bullet) {
                properties.insert(i, definition);
                if i == level && (1..level).all(|n| properties.contains_key(&n)) {
                    return;
                }
            }
        }
        self.pending.remove(&id);
    }

    fn fallback(&mut self) -> usize {
        *self.default_list.get_or_insert_with(|| {
            self.styles.push(Style {
                bullets: true,
                ..Default::default()
            });
            self.styles.len() - 1
        })
    }

    /// Advance one numbered block. A missing style name selects the outline.
    /// Returns no marker for an unnumbered level or an unavailable outline.
    pub fn advance(
        &mut self,
        counters: &mut ListCounters,
        name: Option<&str>,
        level: usize,
        start: Option<u32>,
        block_index: usize,
    ) -> Option<ListLabel> {
        if !(1..=usize::from(crate::list_style::MAX_LEVEL)).contains(&level) {
            return None;
        }
        let id = match name {
            Some(name) => self
                .names
                .get(name)
                .copied()
                .unwrap_or_else(|| self.fallback()),
            None => self.outline?,
        };
        self.next(counters, id, level, start, block_index)
    }

    fn next(
        &mut self,
        counters: &mut ListCounters,
        id: usize,
        level: usize,
        start: Option<u32>,
        block_index: usize,
    ) -> Option<ListLabel> {
        // Writer continues the tenth counter for deeper list items.
        // Keep the actual nesting depth available to structural callers.
        let display_level = level.min(10);
        self.resolve(id, display_level);
        let style = &self.styles[id];
        counters.advance(style, display_level, start);
        let mut label = counters.label(style, display_level, block_index)?;
        label.level = level;
        Some(label)
    }
}

#[derive(Default)]
pub(crate) struct Numbering<'a> {
    catalog: ListStyles<'a>,
    story: Story,
    suspended: Vec<(usize, Story)>,
}

impl<'a> Numbering<'a> {
    pub(crate) fn new(content: &'a str, styles: Option<&'a str>) -> Self {
        Self {
            catalog: ListStyles::from_xml(content, styles),
            ..Default::default()
        }
    }

    pub(crate) fn enter_story(&mut self, depth: usize) {
        self.suspended
            .push((depth, std::mem::take(&mut self.story)));
    }

    pub(crate) fn end(&mut self, depth: usize) {
        if let Some(a) = self.story.active.last_mut() {
            if a.depth == depth {
                self.story.lists.leave(a.instance);
                self.story.active.pop();
            } else if a.item.is_some_and(|(d, _, _)| d == depth) {
                a.item = None;
            }
        }
        if self.story.header == Some(depth) {
            self.story.header = None;
        }
        if self.suspended.last().is_some_and(|(d, _)| *d == depth)
            && let Some((_, outer)) = self.suspended.pop()
        {
            let completed = std::mem::replace(&mut self.story, outer);
            if completed.in_note {
                self.story.lists = completed.lists;
            }
        }
    }

    pub(crate) fn start(
        &mut self,
        r: &impl TextAttributeResolver,
        e: &BytesStart<'_>,
        depth: usize,
        block: usize,
    ) -> Option<ListLabel> {
        let t = |k: &[u8]| attr(r, e, TEXT_NAMESPACE, k);
        let start = || t(b"start-value").and_then(|v| v.parse().ok());
        match e.local_name().as_ref() {
            b"list" | b"numbered-paragraph" => {
                let numbered = e.local_name().as_ref() == b"numbered-paragraph";
                let attrs = ListAttrs::read(r, e, numbered);
                let parent = self
                    .story
                    .active
                    .last()
                    .filter(|p| !numbered && p.depth + 2 == depth)
                    .copied();
                let level = if numbered {
                    valid_level(t(b"level")).unwrap_or(1)
                } else {
                    parent.map_or(1, |p| p.level + 1)
                };
                if level > usize::from(crate::list_style::MAX_LEVEL) {
                    return None;
                }
                let style = attrs
                    .style
                    .as_deref()
                    .and_then(|name| self.catalog.names.get(name).copied())
                    .or_else(|| parent.map(|p| p.style));
                let style = if let Some(style) = style {
                    style
                } else {
                    self.story.lists.continuation = ListContinuation::default();
                    self.catalog.default_list?
                };
                let story = &mut self.story;
                let reference = if numbered {
                    attrs.id.as_deref()
                } else {
                    attrs.reference.as_deref()
                };
                let named = if attrs.resume == Some(false) {
                    None
                } else {
                    reference.and_then(|v| story.lists.ids.lookup(v.trim_start_matches('#')))
                };
                let instance = if let Some(parent) = parent {
                    let i = parent.instance;
                    // A parent containing only a sublist is a structural
                    // wrapper. Only another sublist under the same item
                    // starts a fresh child sequence.
                    if parent.item.is_some() {
                        story.active.last_mut()?.item = None;
                    } else if attrs.resume != Some(true) {
                        story.lists.counters(i, story.in_note).reset(level);
                    }
                    i
                } else {
                    let continued = story.lists.continuation.resolve(
                        style,
                        attrs.resume == Some(true) && reference.is_none(),
                        named,
                    );
                    let i = continued.unwrap_or_else(|| {
                        let named =
                            attrs.id.is_some() && story.lists.ids.len() < super::MAX_TEXT_BLOCKS;
                        story.lists.fresh(named)
                    });
                    story.lists.continuation.remember(style, i);
                    i
                };
                if let Some(id) = attrs.id
                    && story.lists.ids.len() < super::MAX_TEXT_BLOCKS
                {
                    // An alias can promote a previously anonymous sequence.
                    story.lists.anonymous.retain(|&(i, _)| i != instance);
                    story.lists.ids.insert(&id, instance);
                } else {
                    story.lists.enter(instance);
                }
                let item = numbered.then(|| (depth, start(), style));
                story.active.push(Active {
                    depth,
                    style,
                    instance,
                    level,
                    item,
                });
            },
            b"list-header" => {
                self.story.header.get_or_insert(depth);
            },
            b"note-body" => {
                // Keep the note sequence history across citations, including
                // changes of note class. Paragraph scope stays local.
                let note = Story {
                    lists: std::mem::take(&mut self.story.lists),
                    in_note: true,
                    first_note_block: true,
                    ..Default::default()
                };
                self.suspended
                    .push((depth, std::mem::replace(&mut self.story, note)));
            },
            b"list-item" => {
                let a = self
                    .story
                    .active
                    .last_mut()
                    .filter(|p| p.depth + 1 == depth)?;
                if e.attributes_raw().trim_ascii().is_empty() {
                    a.item = Some((depth, None, a.style));
                    return None;
                }
                let style = t(b"style-override")
                    .and_then(|name| self.catalog.names.get(&name).copied())
                    .unwrap_or(a.style);
                a.item = Some((depth, start(), style));
            },
            b"p" | b"h" => {
                let cited = std::mem::take(&mut self.story.first_note_block);
                let heading = e.local_name().as_ref() == b"h";
                if let Some(a) = self.story.active.last_mut() {
                    // Only the first paragraph can consume an item. Later
                    // headings are continuations, outside the outline.
                    let (d, start, style_id) = a.item?;
                    if d + 1 != depth {
                        return None;
                    }
                    a.item = None;
                    if heading && yes(t(b"is-list-header")) {
                        return None;
                    }
                    let (level, instance) = (a.level, a.instance);
                    return self
                        .catalog
                        .next(
                            self.story.lists.counters(instance, self.story.in_note),
                            style_id,
                            level,
                            start,
                            block,
                        )
                        .filter(|_| !cited);
                }
                if heading && self.story.header.is_none() {
                    let outline = self.catalog.outline?;
                    let level = valid_level(t(b"outline-level"))?;
                    if yes(t(b"is-list-header"))
                        || t(b"style-name")
                            .is_some_and(|name| self.catalog.unnumbered.contains(&name))
                    {
                        return None;
                    }
                    let restart = if yes(t(b"restart-numbering")) {
                        Some(start().unwrap_or(0))
                    } else {
                        None
                    };
                    return self
                        .catalog
                        .next(&mut self.story.headings, outline, level, restart, block)
                        .filter(|_| !cited);
                }
            },
            _ => {},
        }
        None
    }
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn a_cross_story_reference_keeps_the_identity_and_uses_local_counters() {
        let mut lists = ListHistory::default();
        let style = Style::default();
        for first_in_note in [true, false] {
            let original = lists.fresh(true);
            lists.continuation.remember(1, original);
            lists
                .counters(original, first_in_note)
                .advance(&style, 1, Some(5));
            let named = lists
                .continuation
                .resolve(1, false, Some(original))
                .unwrap();
            lists
                .counters(named, !first_in_note)
                .advance(&style, 1, None);
            lists.continuation.remember(1, named);
            let resumed = lists.continuation.resolve(1, true, None).unwrap();
            lists
                .counters(resumed, first_in_note)
                .advance(&style, 1, None);
            assert_eq!(lists.counters(resumed, first_in_note).value(1), Some(6));
            assert_eq!(lists.counters(named, !first_in_note).value(1), Some(1));
        }
    }

    #[test]
    fn named_note_jump_restores_only_the_linked_body_sequence() {
        let mut lists = ListHistory::default();
        let style = Style::default();
        for linked in [true, false] {
            let note = lists.fresh(true);
            lists.continuation.remember(1, note);
            let body = lists
                .continuation
                .resolve(1, linked, None)
                .unwrap_or_else(|| lists.fresh(false));
            lists.counters(body, false).advance(&style, 1, Some(2));
            lists.continuation.remember(1, body);
            let intervening = lists.fresh(false);
            lists.continuation.remember(1, intervening);
            assert_eq!(lists.continuation.resolve(1, true, None), Some(intervening));
            let restored = lists.continuation.resolve(1, false, Some(note)).unwrap();
            lists.continuation.remember(1, restored);
            assert_eq!(lists.continuation.resolve(2, true, None), None);
            assert_eq!(lists.continuation.resolve(1, false, None), None);
            let resumed = lists.continuation.resolve(1, true, None).unwrap();
            lists.counters(resumed, false).advance(&style, 1, None);
            assert_eq!(
                lists.counters(resumed, false).value(1),
                Some(if linked { 3 } else { 1 })
            );
        }
    }

    #[test]
    fn numbering_scan_does_not_confuse_style_metadata_with_blocks() {
        assert!(!ListStyles::needed(
            r#"<text:heading-ref text:outline-level="1"/><text:list-style/><text:p>Body</text:p>"#
        ));
        for content in [
            "<t:h />",
            "<h />",
            "<other:list>",
            "<list/>",
            "<t:numbered-paragraph>",
        ] {
            assert!(ListStyles::needed(content));
        }
    }

    #[test]
    fn linear_continuations_only_build_an_index_when_forked() {
        let mut ids = ListIds::default();
        for i in 0..1000 {
            let key = format!("list{i}");
            ids.insert(&key, 1);
            assert_eq!(ids.lookup(&key), Some(1));
        }
        assert!(ids.indexed.is_empty());
        assert_eq!(ids.lookup("list19"), Some(1));
        assert_eq!(ids.indexed.len(), 1000);
        ids.insert("separate", 2);
        assert_eq!(ids.lookup("list999"), Some(1));
        assert_eq!(ids.lookup("separate"), Some(2));
    }

    #[test]
    fn only_idle_identities_are_reused_while_a_story_is_suspended() {
        let mut lists = ListHistory::default();
        let body = lists.fresh(false);
        lists.enter(body);
        lists.enter(body);
        lists.leave(body);
        for _ in 0..4096 {
            let note = lists.fresh(false);
            assert_ne!(body, note);
            lists.enter(note);
            lists.leave(note);
        }
        assert_eq!(lists.instances.len(), 2);
        lists.leave(body);
        assert_eq!(lists.fresh(false), body);
    }

    #[test]
    fn anonymous_lists_reuse_the_inline_counter_without_discarding_a_named_list() {
        let xml = include_str!("../../../../../test-data/odf/odt/list-counters.fodt");
        let mut reader = NsReader::from_str(xml);
        while !matches!(reader.read_event().unwrap(), Event::Start(_)) {}
        let mut numbering = Numbering::new(xml, None);
        let mut next = |source: &str| {
            let list = BytesStart::from_content(source, "text:list".len());
            numbering.start(&reader, &list, 1, 0);
            numbering.start(&reader, &BytesStart::new("text:list-item"), 2, 0);
            let label = numbering
                .start(&reader, &BytesStart::new("text:p"), 3, 0)
                .unwrap();
            for depth in (1..=3).rev() {
                numbering.end(depth);
            }
            label.text
        };
        assert_eq!(
            next(r#"text:list text:style-name="Numeric" xml:id="named""#),
            "1."
        );
        for _ in 0..1000 {
            assert_eq!(next(r#"text:list text:style-name="Numeric""#), "1.");
        }
        assert_eq!(
            next(r#"text:list text:style-name="Numeric" text:continue-list="named""#),
            "2."
        );
        let instances = &numbering.story.lists.instances;
        assert_eq!(instances.len(), 2);
        assert!(instances.iter().all(|c| c.deeper.capacity() == 0));
    }
}
