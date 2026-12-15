//! Counter state shared by the text, sequential and ordered projections.
//! A list instance owns counters. A continuation can change the style used
//! to display them without changing which sequence is advanced.

use super::{TEXT_NAMESPACE, TextAttributeResolver, XML_NAMESPACE};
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
    pub(crate) fn prefix(mut self) -> String {
        // Symbol-font bullets frequently use private character codes.
        // Writer's plain-text filter substitutes a glyph by nesting level.
        if self.bullet {
            return ["• ", "◦ ", "▪ "][(self.level - 1) % 3].to_owned();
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
                    properties.start = value()?.parse().unwrap_or(1)
                },
                (TEXT_NAMESPACE, b"display-levels") => {
                    properties.display = value()?.parse().unwrap_or(1)
                },
                _ => {},
            }
        }
        properties.format = format?;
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
}

#[derive(Default)]
struct Counters {
    values: Vec<(usize, u32)>,
}

impl Counters {
    fn advance(&mut self, style: &Style, level: usize, start: Option<u32>) {
        let index = if style.consecutive { 0 } else { level - 1 };
        // Keep only visited levels. A numbered paragraph can jump directly
        // to a high level without creating hundreds of ancestor counters.
        let at = self.values.partition_point(|&(i, _)| i < index);
        let next = start
            .or_else(|| {
                self.values
                    .get(at)
                    .filter(|(i, _)| *i == index)?
                    .1
                    .checked_add(1)
            })
            .unwrap_or_else(|| style.levels.get(&level).map_or(1, |l| l.start));
        self.values.truncate(at);
        self.values.push((index, next));
    }

    fn label(&self, style: &Style, level: usize, block_index: usize) -> Option<ListLabel> {
        let current = style.levels.get(&level)?;
        let mut text = current.prefix.clone();
        if current.bullet {
            text.push_str(&current.format);
        } else {
            let first = if style.consecutive {
                level
            } else {
                level.saturating_sub(current.display.max(1)) + 1
            };
            let mut separator = "";
            for i in first..=level {
                let Some(part) = style.levels.get(&i) else {
                    continue;
                };
                if part.bullet || part.format.is_empty() {
                    continue;
                }
                text.push_str(separator);
                let index = if style.consecutive { 0 } else { i - 1 };
                let value = self
                    .values
                    .binary_search_by_key(&index, |&(j, _)| j)
                    .map_or(part.start, |at| self.values[at].1);
                number(&mut text, value, &part.format, part.sync)?;
                if text.len() > crate::list_style::MAX_VALUE {
                    return None;
                }
                separator = ".";
            }
        }
        text.push_str(&current.suffix);
        (!text.trim().is_empty()).then_some(ListLabel {
            block_index,
            level,
            text,
            bullet: current.bullet,
        })
    }
}

fn number(out: &mut String, mut n: u32, format: &str, sync: bool) -> Option<()> {
    match format {
        "1" => write!(out, "{n}").ok()?,
        "A" | "a" if n > 0 => {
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
        "I" | "i" if (1..=3999).contains(&n) => {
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
        _ => return None,
    }
    Some(())
}

// Read only attributes relevant to the display. Extensions and unsupported
// formats must not prevent access to the underlying paragraph.
fn attr(
    r: &impl TextAttributeResolver,
    e: &BytesStart<'_>,
    ns: &[u8],
    key: &[u8],
) -> Option<String> {
    for a in e.attributes().with_checks(false).flatten() {
        if a.key.local_name().as_ref() != key {
            continue;
        }
        if is_bound(&r.resolve_attribute(a.key).ok()?.0, ns) {
            let v = a
                .decoded_and_normalized_value(XmlVersion::Implicit1_0, r.decoder())
                .ok()?;
            return (v.len() <= crate::list_style::MAX_VALUE).then(|| v.into_owned());
        }
    }
    None
}

fn yes(v: Option<String>) -> bool {
    matches!(v.as_deref(), Some("true" | "1"))
}

fn valid_level(v: Option<String>) -> Option<usize> {
    v?.parse()
        .ok()
        .filter(|i| (1..=usize::from(crate::list_style::MAX_LEVEL)).contains(i))
}

struct Active {
    depth: usize,
    style: usize,
    instance: usize,
    level: usize,
    item: Option<(usize, Option<u32>)>,
}

#[derive(Default)]
pub(crate) struct Numbering<'a> {
    roots: Vec<NsReader<&'a [u8]>>,
    pending: HashMap<usize, (usize, &'a str)>,
    styles: Vec<Style>,
    names: HashMap<String, usize>,
    unnumbered: HashSet<String>,
    outline: Option<usize>,
    headings: Counters,
    instances: Vec<Counters>,
    ids: HashMap<String, usize>,
    last: HashMap<usize, usize>,
    active: Vec<Active>,
}

impl<'a> Numbering<'a> {
    pub(crate) fn new(content: &'a str, styles: Option<&'a str>) -> Self {
        let mut this = Self::default();
        if content.contains("list-item")
            || content.contains("numbered-paragraph")
            || content.contains(":outline-level")
        {
            if let Some(xml) = styles {
                this.definitions(xml);
            }
            this.definitions(content);
        }
        this
    }

    fn definitions(&mut self, xml: &'a str) {
        if !xml.contains("level-style") && !xml.contains("list-style-name") {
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
        let rest = &xml[root.buffer_position() as usize..];
        let part = rest
            .split_once("<office:body")
            .map_or(rest, |(prefix, _)| prefix);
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
            ("<text:list-style", "</text:list-style>", false),
            ("<text:outline-style", "</text:outline-style>", true),
        ] {
            let mut end = 0;
            for offset in find_iter(part.as_bytes(), tag.as_bytes()) {
                if offset < end || self.styles.len() >= crate::list_style::MAX_STYLES {
                    continue;
                }
                let Ok(Event::Start(e)) = quick_xml::Reader::from_str(&part[offset..]).read_event()
                else {
                    continue;
                };
                if e.name().as_ref() != &tag.as_bytes()[1..] {
                    continue;
                }
                let body = offset + e.len() + 2;
                let Some(tail) = part.get(body..) else {
                    continue;
                };
                let Some(len) = find(tail.as_bytes(), close.as_bytes()) else {
                    break;
                };
                end = body + len + close.len();
                let id = self.styles.len();
                if outline {
                    self.outline = Some(id);
                } else if let Some(name) = attr(&root, &e, STYLE_NAMESPACE, b"name") {
                    self.names.insert(name, id);
                }
                self.styles.push(Style {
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
        let Some((source, remainder)) = self.pending.get_mut(&id) else {
            return;
        };
        let properties = &mut self.styles[id].levels;
        if properties.contains_key(&level) {
            return;
        }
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

    pub(crate) fn end(&mut self, depth: usize) {
        if let Some(a) = self.active.last_mut() {
            if a.depth == depth {
                self.active.pop();
            } else if a.item.is_some_and(|(d, _)| d == depth) {
                a.item = None;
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
                let parent = self
                    .active
                    .last()
                    .filter(|p| !numbered && p.depth + 2 == depth);
                let level = if numbered {
                    valid_level(t(b"level")).unwrap_or(1)
                } else {
                    parent.map_or(1, |p| p.level + 1)
                };
                if level > usize::from(crate::list_style::MAX_LEVEL) {
                    return None;
                }
                if self.instances.len() >= super::MAX_TEXT_BLOCKS
                    || self.ids.len() >= super::MAX_TEXT_BLOCKS
                {
                    return None;
                }
                let style = t(b"style-name")
                    .and_then(|n| self.names.get(&n).copied())
                    .or_else(|| parent.map(|p| p.style))?;
                let id = if numbered {
                    t(b"list-id")
                } else {
                    attr(r, e, XML_NAMESPACE, b"id")
                };
                let previous = if numbered {
                    id.as_deref().and_then(|v| self.ids.get(v))
                } else {
                    t(b"continue-list").and_then(|v| self.ids.get(v.trim_start_matches('#')))
                };
                let instance = previous
                    .copied()
                    .or_else(|| parent.map(|p| p.instance))
                    .or_else(|| {
                        yes(t(b"continue-numbering"))
                            .then(|| self.last.get(&style).copied())
                            .flatten()
                    })
                    .unwrap_or_else(|| {
                        self.instances.push(Counters::default());
                        self.instances.len() - 1
                    });
                if let Some(id) = id {
                    self.ids.insert(id, instance);
                }
                if parent.is_none() {
                    self.last.insert(style, instance);
                }
                let item = numbered.then(|| (depth, start()));
                self.active.push(Active {
                    depth,
                    style,
                    instance,
                    level,
                    item,
                });
            },
            b"list-item" => {
                let a = self.active.last_mut().filter(|p| p.depth + 1 == depth)?;
                a.item = Some((depth, start()));
            },
            b"p" | b"h" => {
                if let Some(a) = self.active.last_mut()
                    && let Some((d, start)) = a.item
                    && d + 1 == depth
                {
                    a.item = None;
                    let (style_id, level, instance) = (a.style, a.level, a.instance);
                    self.resolve(style_id, level);
                    let style = &self.styles[style_id];
                    let counters = &mut self.instances[instance];
                    counters.advance(style, level, start);
                    return counters.label(style, level, block);
                }
                if e.local_name().as_ref() == b"h" {
                    let outline = self.outline?;
                    let level = valid_level(t(b"outline-level"))?;
                    self.resolve(outline, level);
                    let style = &self.styles[outline];
                    if yes(t(b"is-list-header"))
                        || t(b"style-name").is_some_and(|name| self.unnumbered.contains(&name))
                    {
                        return None;
                    }
                    let restart = if yes(t(b"restart-numbering")) {
                        Some(start().unwrap_or(1))
                    } else {
                        None
                    };
                    self.headings.advance(style, level, restart);
                    return self.headings.label(style, level, block);
                }
            },
            _ => {},
        }
        None
    }
}
