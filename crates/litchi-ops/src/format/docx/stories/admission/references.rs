//! Same namespace-aware scan for collecting, validating and renumbering
//! references. Only the values which need new IDs are spliced.
use litchi_ooxml_common::xml::attributes::BytesStartExt as _;
use quick_xml::events::Event;
use quick_xml::name::ResolveResult;
use std::borrow::Cow;
use std::collections::HashMap;

use super::super::{PARTS, Stories, WORD, block_root};
use super::{Result, error, ncname};

const REL: &str = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
const STRICT_REL: &str = "http://purl.oclc.org/ooxml/officeDocument/relationships";
const STRICT_WORD: &str = "http://purl.oclc.org/ooxml/wordprocessingml/main";
const ART: &str = "http://schemas.openxmlformats.org/drawingml/2006/main";
const STRICT_ART: &str = "http://purl.oclc.org/ooxml/drawingml/main";
const VML: &str = "urn:schemas-microsoft-com:vml";
const OFFICE: &str = "urn:schemas-microsoft-com:office:office";
const SVG: &str = "http://schemas.microsoft.com/office/drawing/2016/SVG/main";

// Element namespace, local name, relationship attribute, property kind.
static EDGES: &[(&str, &str, &str, &str)] = &[
    (WORD, "headerReference", "id", "header"),
    (WORD, "footerReference", "id", "footer"),
    (WORD, "hyperlink", "id", "link"),
    (ART, "hlinkClick", "id", "link"),
    (ART, "hlinkHover", "id", "link"),
    (ART, "blip", "embed", "image"),
    (SVG, "svgBlip", "embed", "image"),
    (VML, "imagedata", "id", "image"),
    (VML, "fill", "id", "image"),
    (OFFICE, "OLEObject", "id", "object"),
];
static NOTES: &[(&str, &str, bool)] = &[
    ("footnote", "footnotes", true),
    ("footnoteReference", "footnotes", false),
    ("endnote", "endnotes", true),
    ("endnoteReference", "endnotes", false),
    ("comment", "comments", true),
    ("commentReference", "comments", false),
    ("commentRangeStart", "comments", false),
    ("commentRangeEnd", "comments", false),
];
static PREFIXES: &[&str] = &[
    "http://schemas.openxmlformats.org/drawingml/2006/",
    "http://purl.oclc.org/ooxml/drawingml/",
    "http://schemas.microsoft.com/office/word/",
    "http://schemas.microsoft.com/office/drawing/",
];
static NAMESPACES: &[&str] = &[
    VML,
    OFFICE,
    "urn:schemas-microsoft-com:office:word",
    "http://schemas.openxmlformats.org/markup-compatibility/2006",
    "http://schemas.openxmlformats.org/officeDocument/2006/math",
];
static FORBIDDEN: &[&str] = &[
    "altChunk",
    "control",
    "subDoc",
    "document",
    "body",
    "entryMacro",
    "exitMacro",
];

const DEFINED: u8 = 1;
const USED: u8 = 2;
/// The number of a separator, which nothing in the body may name.
const TAKEN: u8 = 4;
const STANDALONE: u8 = 8;
const REQUIRED: u8 = 16;
const REPEATED: u8 = 32;
#[derive(Default)]
pub(super) struct Graph<'a>(HashMap<String, (&'a str, u8)>);

enum Mode<'a> {
    Capture(&'a mut Stories, &'a mut dyn FnMut(u32) -> i64),
    Check(Option<&'a HashMap<i64, i64>>),
}

impl<'a> Graph<'a> {
    #[inline(never)]
    fn mark(&mut self, key: &'a str, name: String, flag: u8) -> Option<()> {
        let state = self.0.entry(name).or_insert((key, 0));
        const OWNED: u8 = DEFINED | TAKEN;
        if flag & OWNED != 0 && state.1 & OWNED != 0 {
            return None;
        }
        // An unresolved reference is the fault of the entry that refers, and of
        // several of the first key.
        if flag == USED && (state.1 & USED == 0 || key < state.0) {
            state.0 = key;
        }
        state.1 |= flag;
        Some(())
    }

    pub(super) fn define(&mut self, key: &'a str, kind: &str, id: &str) -> Result<()> {
        let name = if matches!(kind, "ole" | "package") {
            format!("object/{id}")
        } else {
            key.to_owned()
        };
        self.mark(key, name, DEFINED)
            .ok_or_else(|| error(key, "duplicate story definition"))
    }

    pub(super) fn payload(&mut self, key: &'a str, target: &str) {
        self.mark(key, target.to_owned(), USED);
    }

    // Old dumps could retain any subset of the nested markers. Only a
    // standalone boundary needs a unique match. Record that requirement
    // even when the partner's block comes later in the JSON object.
    fn boundary(
        &mut self,
        key: &'a str,
        name: &str,
        partner: &str,
        id: i64,
        standalone: bool,
    ) -> Option<()> {
        let own = self
            .0
            .entry(format!("move/{name}/{id}"))
            .or_insert((key, 0));
        if own.1 & DEFINED != 0 {
            own.1 |= REPEATED;
        }
        own.1 |= DEFINED | USED;
        if standalone {
            if own.1 & STANDALONE != 0 {
                return None;
            }
            own.0 = key;
            own.1 |= STANDALONE | REQUIRED;
            let other = self
                .0
                .entry(format!("move/{partner}/{id}"))
                .or_insert((key, 0));
            if other.1 & STANDALONE == 0 {
                other.0 = key;
            }
            other.1 |= REQUIRED | USED;
        }
        Some(())
    }

    pub(super) fn finish(self) -> Result<()> {
        // The map has no fixed order, so of several faults the first key counts.
        let first = |fault: fn(u8) -> bool| {
            let faults = self.0.values().filter(|(_, state)| fault(*state));
            faults.map(|(key, _)| *key).min()
        };
        if let Some(key) = first(|state| {
            state & (USED | DEFINED) == USED || state & (REQUIRED | REPEATED) == REQUIRED | REPEATED
        }) {
            return Err(error(key, "unresolved or mistyped story reference"));
        }
        if let Some(key) = first(|state| state == DEFINED) {
            return Err(error(key, "unused story part or relationship"));
        }
        Ok(())
    }

    pub(super) fn check<'v>(
        &mut self,
        key: &'a str,
        value: &'v str,
        lists: Option<&HashMap<i64, i64>>,
    ) -> Result<Cow<'v, str>> {
        let bad = || error(key, "invalid story XML or reference");
        litchi_opc::validate_source_xml_bytes(
            &super::part("document.xml")?,
            value.as_bytes(),
            Default::default(),
        )
        .map_err(|_| bad())?;
        self.scan(key, value, Mode::Check(lists)).ok_or_else(bad)
    }

    #[inline(never)]
    fn scan<'v>(&mut self, key: &'a str, xml: &'v str, mut mode: Mode<'_>) -> Option<Cow<'v, str>> {
        let (kind, id) = key.split_once('/').unwrap_or((key, ""));
        let owner = if matches!(kind, "block" | "section") {
            "body"
        } else {
            id
        };
        let mut reader = quick_xml::reader::NsReader::from_str(xml);
        let mut rewrite = String::new();
        let mut copied = 0;
        let mut first = true;
        let mut instruction = false;
        let mut entries = 0;
        let mut depth = 0usize;
        let mut move_marker = false;
        let capture = matches!(mode, Mode::Capture(..));
        loop {
            let start = reader.buffer_position() as usize;
            let event = reader.read_event().ok()?;
            // Word places these empty boundaries between paragraphs too.
            if move_marker && depth != 0 && !matches!(event, Event::End(_)) {
                return None;
            }
            let tag = match &event {
                Event::Start(t) | Event::Empty(t) => t,
                Event::Text(t) if instruction && first => {
                    let code = std::str::from_utf8(t).ok()?.trim();
                    if !code.is_empty() {
                        if !field(code) {
                            return None;
                        }
                        first = false;
                    }
                    continue;
                },
                Event::CData(_) | Event::GeneralRef(_) if instruction && first => return None,
                Event::End(_) => {
                    depth = depth.checked_sub(1)?;
                    instruction = false;
                    continue;
                },
                Event::Eof => break,
                _ => continue,
            };
            let (ResolveResult::Bound(uri), local) = reader.resolver().resolve_element(tag.name())
            else {
                return None;
            };
            let uri = namespace(uri.as_ref())?;
            let name = std::str::from_utf8(local.as_ref()).ok()?;
            if depth == 0
                && (uri != if key == "theme" { ART } else { WORD }
                    || !match kind {
                        "styles" | "theme" => key == name,
                        "block" => block_root(name),
                        "section" => key == "section" && name == "sectPr",
                        _ => PARTS.iter().any(|p| p.0 == kind && p.1 == name),
                    })
            {
                return None;
            }
            if uri != WORD
                && !(key == "theme" && uri == litchi_drawingml::theme::family::NAMESPACE)
                && !NAMESPACES.contains(&uri)
                && !PREFIXES.iter().any(|s| uri.starts_with(s))
            {
                return None;
            }
            if uri == WORD && FORBIDDEN.contains(&name) {
                return None;
            }
            if depth == 0 {
                move_marker = name.starts_with("move");
            }
            let start = start - copied + rewrite.len();
            instruction = uri == WORD && name == "instrText" && matches!(event, Event::Start(_));
            let mut record = None;
            let mut anchor = false;
            let mut separator = false;
            let mut rid = false;
            let rule = EDGES.iter().find(|r| r.1 == name && r.0 == uri);
            for attr in tag.checked_attributes() {
                let a = attr.ok()?;
                let (ns, local) = reader.resolver().resolve_attribute(a.key);
                let attr = std::str::from_utf8(local.as_ref()).ok()?;
                let ns = match ns {
                    ResolveResult::Bound(n) => namespace(n.into_inner())?,
                    _ => "",
                };
                // References in the text can spell any of the names below. Only
                // a splice needs the value as it is written.
                let written = std::str::from_utf8(&a.value).ok()?;
                let value = quick_xml::escape::unescape(written).ok()?;
                let value = &*value;
                let replacement = if ns == REL || ns == OFFICE && attr == "relid" {
                    if matches!(key, "styles" | "theme") {
                        return None;
                    }
                    let &(_, _, expected, edge) = rule?;
                    if rid || !ncname(value) || !(attr == expected || attr == "relid" && uri == VML)
                    {
                        return None;
                    }
                    rid = true;
                    let header = matches!(edge, "header" | "footer");
                    if header && owner != "body" {
                        return None;
                    }
                    match &mut mode {
                        Mode::Capture(stories, _) => {
                            stories.reference(value, header, owner == "body")
                        },
                        Mode::Check(_) => {
                            let target = if header {
                                format!("{edge}/{value}")
                            } else {
                                format!("{edge}/{owner}/{value}")
                            };
                            self.mark(key, target, USED)?;
                            None
                        },
                    }
                } else if ns == WORD && uri == WORD {
                    match attr {
                        "id" => record = value.parse::<i64>().ok(),
                        "anchor" => anchor = !value.is_empty(),
                        "type" => {
                            separator = matches!(
                                value,
                                "separator" | "continuationSeparator" | "continuationNotice"
                            )
                        },
                        "instr" if !field(value) => return None,
                        "fldCharType" if value == "begin" => first = true,
                        "name" if !capture && name == "bookmarkStart" => self.mark(
                            key,
                            format!("name/{owner}/{}", value.to_lowercase()),
                            DEFINED | USED,
                        )?,
                        "val" if name == "numId" => {
                            let n = value.parse::<u32>().ok()?;
                            let replacement = match &mut mode {
                                Mode::Capture(_, number) if n != 0 => Some(number(n)),
                                Mode::Check(Some(lists)) => lists.get(&i64::from(n)).copied(),
                                _ => None,
                            };
                            if let Some(new) = replacement {
                                splice(xml, written, &new.to_string(), &mut copied, &mut rewrite)?;
                            }
                        },
                        _ => {},
                    }
                    None
                } else if a.key.as_ref().starts_with(b"xmlns") {
                    match value {
                        STRICT_WORD => Some(WORD.to_owned()),
                        STRICT_REL => Some(REL.to_owned()),
                        _ => None,
                    }
                } else {
                    if matches!(attr, "src" | "href" | "altdoc") && !value.starts_with('#') {
                        return None;
                    }
                    None
                };
                if let Some(new) = replacement {
                    splice(xml, written, &new, &mut copied, &mut rewrite)?;
                }
            }
            if rule.is_some() && !(rid || name == "hyperlink" && anchor || name == "fill") {
                return None;
            }
            if !capture && move_marker && record.is_none() {
                return None;
            }
            if uri == WORD && kind == "block" && name.starts_with("move") {
                let partner = match name {
                    "moveFromRangeStart" => Some("moveFromRangeEnd"),
                    "moveFromRangeEnd" => Some("moveFromRangeStart"),
                    "moveToRangeStart" => Some("moveToRangeEnd"),
                    "moveToRangeEnd" => Some("moveToRangeStart"),
                    _ => None,
                };
                if let Some(partner) = partner {
                    // The range can cross blocks. Save offsets in the
                    // rewritten XML, including changes to namespace URLs.
                    if let Mode::Capture(stories, _) = &mut mode {
                        let empty = matches!(event, Event::Empty(_))
                            || reader.read_to_end(tag.name()).ok()?.is_empty();
                        let end = reader.buffer_position() as usize - copied + rewrite.len();
                        stories.boundary(name, record, start..end, empty);
                        continue;
                    }
                    if let Some(id) = record {
                        self.boundary(key, name, partner, id, move_marker)?;
                    }
                }
            }
            if !capture && uri == WORD {
                if name == "bookmarkStart" {
                    self.mark(key, format!("bookmark/{owner}/{}", record?), DEFINED | USED)?;
                } else if name == "bookmarkEnd" {
                    // Each end closes one start, which can be in another block.
                    self.mark(key, format!("end/{owner}/{}", record?), DEFINED | USED)?;
                    self.mark(key, format!("bookmark/{owner}/{}", record?), USED)?;
                }
                if let Some(&(_, note, define)) = NOTES.iter().find(|r| r.0 == name) {
                    let id = record?;
                    if define {
                        if depth != 1 || note != kind {
                            return None;
                        }
                        let ordinary = !separator || note == "comments";
                        entries += usize::from(ordinary);
                        let flags = if ordinary { DEFINED } else { TAKEN };
                        self.mark(key, format!("{note}:{id}"), flags)?;
                    } else {
                        if owner != "body" {
                            return None;
                        }
                        self.mark(key, format!("{note}:{id}"), USED)?;
                    }
                }
            }
            depth += usize::from(matches!(event, Event::Start(_)));
        }
        if !capture && entries == 0 && matches!(kind, "footnotes" | "endnotes" | "comments") {
            return None;
        }
        if copied == 0 {
            return Some(Cow::Borrowed(xml));
        }
        rewrite.push_str(&xml[copied..]);
        Some(Cow::Owned(rewrite))
    }
}

#[inline(never)]
fn namespace(uri: &[u8]) -> Option<&str> {
    Some(match std::str::from_utf8(uri).ok()? {
        STRICT_WORD => WORD,
        STRICT_REL => REL,
        STRICT_ART => ART,
        uri => uri,
    })
}
#[inline(never)]
fn splice(xml: &str, old: &str, new: &str, copied: &mut usize, out: &mut String) -> Option<()> {
    let start = (old.as_ptr() as usize).checked_sub(xml.as_ptr() as usize)?;
    out.push_str(xml.get(*copied..start)?);
    out.push_str(new);
    *copied = start + old.len();
    Some(())
}

pub(in crate::format::docx::stories) fn capture(
    key: &str,
    xml: &str,
    stories: &mut Stories,
    number: &mut dyn FnMut(u32) -> i64,
) -> Option<String> {
    Graph::default()
        .scan(key, xml, Mode::Capture(stories, number))
        .map(Cow::into_owned)
}

fn field(code: &str) -> bool {
    static EXTRA: &[&str] = &[
        "TOC",
        "LISTNUM",
        "CITATION",
        "BIBLIOGRAPHY",
        "FORMTEXT",
        "FORMCHECKBOX",
        "FORMDROPDOWN",
        "XE",
        "MERGEREC",
        "MERGESEQ",
        "=",
    ];
    let Some(word) = code.split_ascii_whitespace().next() else {
        return false;
    };
    match crate::format::field_code::field_word(word) {
        Some("HYPERLINK") => false,
        Some(_) => true,
        None => EXTRA.iter().any(|s| s.eq_ignore_ascii_case(word)),
    }
}
