//! Splice one direct property or a simple display run without serializing the control.

use super::{Change, Kind, unsupported};
use crate::{Code, Error, Result};
use litchi_ooxml_common::{mce::InScopeNamespaces, xml::attributes::BytesStartExt as _};
use quick_xml::{
    events::Event,
    name::{Namespace, PrefixDeclaration, ResolveResult},
    reader::NsReader,
};
use std::{fmt::Write as _, ops::Range};

const W14: &str = "http://schemas.microsoft.com/office/word/2010/wordml";
const STRICT: &str = "http://purl.oclc.org/ooxml/wordprocessingml/main";
const WORD: &str = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";

#[derive(Default)]
struct Slot {
    depth: usize,
    name: String,
    open: usize,
    empty: bool,
    close: usize,
    insert: Option<usize>,
    attr: Option<Range<usize>>,
    items: Vec<Range<usize>>,
    word: &'static str,
    formatting: bool,
}

impl Slot {
    fn insert(&self, xml: &mut Vec<u8>, child: &str) {
        if self.empty {
            xml.splice(
                self.open - 2..self.open,
                format!(">{child}</{}>", self.name).bytes(),
            );
        } else {
            let at = self.insert.unwrap_or(self.close);
            xml.splice(at..at, child.bytes());
        }
    }
}

fn order(local: &[u8]) -> usize {
    static NAMES: &[&[u8]] = &[
        b"sdtPr",
        b"sdtEndPr",
        b"sdtContent",
        b"rPr",
        b"alias",
        b"lock",
        b"placeholder",
        b"showingPlcHdr",
        b"dataBinding",
        b"temporary",
        b"id",
        b"tag",
        b"tabIndex",
        b"dateFormat",
        b"lid",
        b"storeMappedDataAs",
        b"calendar",
        b"checked",
    ];
    NAMES
        .iter()
        .position(|n| *n == local)
        .unwrap_or(NAMES.len())
}

// Follow only direct children along the selected path. The deepest match
// also supplies the insertion point when one or more children are absent.
fn locate(xml: &[u8], scope: &InScopeNamespaces, path: &[&str], attr: &str) -> Result<Slot> {
    let mut reader = NsReader::from_reader(xml);
    for (prefix, uri) in scope.iter() {
        let prefix = if prefix.is_empty() {
            PrefixDeclaration::Default
        } else {
            PrefixDeclaration::Named(prefix)
        };
        reader
            .resolver_mut()
            .add(prefix, Namespace(uri))
            .map_err(|_| unsupported("invalid content control namespace"))?;
    }
    let display = path.get(1) == Some(&"sdtContent");
    let mut slot = Slot::default();
    let (mut depth, mut matched) = (0, 0);
    loop {
        let begin = reader.buffer_position() as usize;
        let event = reader
            .read_event()
            .map_err(|e| litchi_docx::Error::Xml(e.to_string()))?;
        let end = reader.buffer_position() as usize;
        let empty = matches!(event, Event::Empty(_));
        match event {
            Event::Start(e) | Event::Empty(e) => {
                let (ns, local) = reader.resolver().resolve_element(e.name());
                let name = local.as_ref();
                if depth == 0 {
                    slot.word = match ns {
                        ResolveResult::Bound(n) if n.as_ref() == WORD.as_bytes() => WORD,
                        ResolveResult::Bound(n) if n.as_ref() == STRICT.as_bytes() => STRICT,
                        _ => return Err(unsupported("expected a Word element")),
                    };
                }
                let uri = if path.get(2) == Some(&"checkbox") && depth >= 2 {
                    W14
                } else {
                    slot.word
                };
                let same = matches!(&ns, ResolveResult::Bound(n) if n.as_ref() == uri.as_bytes());
                if depth == matched {
                    if matches!(
                        ns,
                        ResolveResult::Bound(Namespace(
                            b"http://schemas.openxmlformats.org/markup-compatibility/2006"
                        ))
                    ) && name == b"AlternateContent"
                        && depth >= 2
                        && !matches!(path.get(2).copied(), Some("alias" | "tag" | "lock"))
                    {
                        return Err(unsupported("the control uses alternate markup"));
                    }
                    let next = path.get(depth).map(|s| s.as_bytes());
                    if same && next == Some(name) {
                        if slot.depth > depth {
                            return Err(unsupported(
                                "the content control has multiple matching elements",
                            ));
                        }
                        slot.depth = depth + 1;
                        slot.open = end;
                        slot.empty = empty;
                        slot.name = String::from_utf8_lossy(e.name().as_ref()).into_owned();
                        slot.insert = None;
                        if slot.depth == path.len() {
                            for a in e.checked_attributes() {
                                let a = a.map_err(|_| unsupported("invalid control attribute"))?;
                                let (namespace, local) = reader.resolver().resolve_attribute(a.key);
                                if name == b"lock"
                                    && local.as_ref() == b"formattingAllowed"
                                    && matches!(namespace, ResolveResult::Bound(n) if n.as_ref() == litchi_docx::content_control::FORMATTING_ALLOWED_NAMESPACE.as_bytes())
                                {
                                    slot.formatting = true;
                                }
                                if local.as_ref() == attr.as_bytes()
                                    && if attr == "space" {
                                        a.key.as_ref() == b"xml:space"
                                    } else {
                                        namespace == ns
                                    }
                                {
                                    let start = a
                                        .value
                                        .as_ptr()
                                        .addr()
                                        .checked_sub(xml.as_ptr().addr())
                                        .filter(|at| {
                                            *at >= begin && at.saturating_add(a.value.len()) <= end
                                        })
                                        .ok_or_else(|| {
                                            unsupported("invalid control value range")
                                        })?;
                                    if slot.attr.replace(start..start + a.value.len()).is_some() {
                                        return Err(unsupported("duplicate control attribute"));
                                    }
                                }
                            }
                        }
                        if !empty {
                            matched += 1;
                        }
                    } else if display && depth >= 2 {
                        if !same
                            || !matches!(
                                (path[depth - 1], name),
                                (
                                    "p",
                                    b"pPr" | b"proofErr" | b"bookmarkStart" | b"bookmarkEnd"
                                ) | ("r", b"rPr")
                            )
                        {
                            return Err(unsupported("the control does not contain simple text"));
                        }
                    } else if same && depth == path.len() && attr == "items" && name == b"listItem"
                    {
                        if !empty
                            || e.checked_attributes().any(|a| {
                                a.map_or(true, |a| {
                                    let (namespace, key) =
                                        reader.resolver().resolve_attribute(a.key);
                                    a.key.as_ref() != b"xmlns:w"
                                        && (namespace != ns
                                            || !matches!(key.as_ref(), b"displayText" | b"value"))
                                })
                            })
                        {
                            return Err(unsupported("the list contains extended items"));
                        }
                        slot.items.push(begin..end);
                    } else if slot.depth == depth && next.is_some_and(|n| order(name) > order(n)) {
                        slot.insert.get_or_insert(begin);
                    }
                }
                if !empty {
                    depth += 1;
                }
            },
            Event::End(_) => {
                if depth == matched {
                    if slot.depth == depth {
                        slot.close = begin;
                    }
                    matched -= 1;
                }
                depth -= 1;
            },
            Event::Eof => break,
            Event::Comment(_) | Event::PI(_) if display && matched == path.len() => {
                return Err(unsupported("the control text contains other markup"));
            },
            _ => {},
        }
    }
    if slot.depth == 0 {
        return Err(unsupported("the selected control has no source element"));
    }
    Ok(slot)
}

pub(super) fn glyph(xml: &[u8], scope: &InScopeNamespaces, checked: bool) -> Result<String> {
    let state = if checked {
        "checkedState"
    } else {
        "uncheckedState"
    };
    let slot = locate(xml, scope, &["sdt", "sdtPr", "checkbox", state], "val")?;
    let Some(range) = slot.attr else {
        return Ok(if checked { "☒" } else { "☐" }.into());
    };
    std::str::from_utf8(&xml[range])
        .ok()
        .and_then(|v| u32::from_str_radix(v, 16).ok())
        .and_then(char::from_u32)
        .filter(|c| !c.is_control() && !matches!(c, '\u{fffe}' | '\u{ffff}'))
        .map(|c| c.to_string())
        .ok_or_else(|| unsupported("invalid checkbox symbol"))
}

pub(super) fn text(
    xml: &mut Vec<u8>,
    scope: &InScopeNamespaces,
    inline: bool,
    text: &str,
) -> Result<()> {
    let path: &[&str] = if inline {
        &["sdt", "sdtContent", "r", "t"]
    } else {
        &["sdt", "sdtContent", "p", "r", "t"]
    };
    let slot = locate(xml, scope, path, "space")?;
    let token = quick_xml::escape::escape(text);
    if slot.depth == path.len() {
        if slot.empty {
            slot.insert(xml, &token);
        } else {
            xml.splice(slot.open..slot.close, token.bytes());
        }
        if text.trim() != text {
            if let Some(range) = slot.attr {
                xml.splice(range, b"preserve".iter().copied());
            } else {
                let at = slot.open - if slot.empty { 2 } else { 1 };
                xml.splice(at..at, r#" xml:space="preserve""#.bytes());
            }
        }
    } else {
        let mut child = format!(r#"<w:t xml:space="preserve">{token}</w:t>"#);
        for name in path[slot.depth..path.len() - 1].iter().rev() {
            child = format!("<w:{name}>{child}</w:{name}>");
        }
        let tag = child
            .find('>')
            .expect("new content element has an opening tag");
        child.insert_str(tag, &format!(r#" xmlns:w="{}""#, slot.word));
        slot.insert(xml, &child);
    }
    Ok(())
}

pub(super) fn apply(
    xml: &mut Vec<u8>,
    scope: &InScopeNamespaces,
    kind: Kind,
    change: &Change,
    inline: bool,
) -> Result<()> {
    use super::{
        CALENDAR, CHECKED, COMBO_VALUE, DATE, DROPDOWN_VALUE, FORMAT, ITEMS, LANGUAGE, MAPPING,
        PLACEHOLDER, PLACEHOLDER_TEXT, TEXT,
    };
    let v = change.token.as_str();
    let (parent, key, attr) = match change.index {
        TEXT => return text(xml, scope, inline, v),
        CHECKED => ("checkbox", "checked", "val"),
        FORMAT => ("date", "dateFormat", "val"),
        CALENDAR => ("date", "calendar", "val"),
        LANGUAGE => ("date", "lid", "val"),
        MAPPING => ("date", "storeMappedDataAs", "val"),
        DATE => ("", "date", "fullDate"),
        PLACEHOLDER => ("", "showingPlcHdr", "val"),
        PLACEHOLDER_TEXT => ("placeholder", "docPart", "val"),
        COMBO_VALUE | DROPDOWN_VALUE => ("", kind.as_str(), "lastValue"),
        ITEMS => ("", kind.as_str(), "items"),
        _ => ("", super::SDT_PROPS[change.index].name, "val"),
    };
    let path: &[&str] = if parent.is_empty() {
        &["sdt", "sdtPr", key]
    } else {
        &["sdt", "sdtPr", parent, key]
    };
    let slot = locate(xml, scope, path, attr)?;
    if slot.formatting && !matches!(v, "contentLocked" | "sdtContentLocked") {
        return Err(unsupported(
            "the formatting permission requires a content lock",
        ));
    }
    if change.index == ITEMS {
        let mut list = String::new();
        if !v.is_empty() {
            for (i, pair) in v.split(',').enumerate() {
                if i >= litchi_docx::content_control::Limits::default().max_list_items_per_control {
                    return Err(Error::new(
                        Code::InvalidValue,
                        "too many content control list items",
                    ));
                }
                let (label, value) = pair.split_once('|').unwrap_or((pair, pair));
                write!(
                    list,
                    r#"<w:listItem xmlns:w="{}" w:displayText="{}" w:value="{}"/>"#,
                    slot.word,
                    quick_xml::escape::escape(label),
                    quick_xml::escape::escape(value)
                )
                .expect("writing to a string cannot fail");
            }
        }
        if slot.depth != path.len() {
            return Err(unsupported("missing list control"));
        }
        if slot.items.is_empty() {
            slot.insert(xml, &list);
        } else {
            let mut cursor = slot.items[0].start;
            let mut out = xml[..cursor].to_vec();
            out.extend_from_slice(list.as_bytes());
            for r in slot.items {
                out.extend_from_slice(&xml[cursor..r.start]);
                cursor = r.end;
            }
            out.extend_from_slice(&xml[cursor..]);
            *xml = out;
        }
        return Ok(());
    }
    let v = if matches!(change.index, CHECKED | PLACEHOLDER) {
        if v == "true" { "1" } else { "0" }
    } else {
        v
    };
    let token = quick_xml::escape::escape(v);
    if let Some(range) = slot.attr {
        xml.splice(range, token.bytes());
    } else if slot.depth == path.len() {
        let at = slot.open - if slot.empty { 2 } else { 1 };
        let attribute = if let Some((prefix, _)) = slot.name.split_once(':') {
            format!(r#" {prefix}:{attr}="{token}""#)
        } else {
            // A default namespace never qualifies attributes. Declare a fresh
            // prefix without changing the meaning of any existing names.
            let uri = if change.index == CHECKED {
                W14
            } else {
                slot.word
            };
            let prefix = ["sdtw", "sdtw1", "sdtw2"]
                .into_iter()
                .find(|p| {
                    scope.namespace(p.as_bytes()).is_none()
                        && memchr::memmem::find(xml, p.as_bytes()).is_none()
                })
                .ok_or_else(|| unsupported("no free prefix for the control attribute"))?;
            format!(r#" xmlns:{prefix}="{uri}" {prefix}:{attr}="{token}""#)
        };
        xml.splice(at..at, attribute.bytes());
    } else {
        let (prefix, uri) = if change.index == CHECKED {
            ("w14", W14)
        } else {
            ("w", slot.word)
        };
        let mut child =
            format!(r#"<{prefix}:{key} xmlns:{prefix}="{uri}" {prefix}:{attr}="{token}"/>"#);
        for name in path[slot.depth..path.len() - 1].iter().rev() {
            child = format!(r#"<w:{name} xmlns:w="{}">{child}</w:{name}>"#, slot.word);
        }
        slot.insert(xml, &child);
    }
    Ok(())
}

pub(super) fn append(
    xml: &[u8],
    range: Range<usize>,
    mut fragment: Vec<u8>,
) -> Result<(Range<usize>, Vec<u8>)> {
    let source = &xml[range.clone()];
    if source.ends_with(b"/>") {
        let name = source[1..]
            .split(|b| b.is_ascii_whitespace() || *b == b'/')
            .next()
            .unwrap_or_default();
        fragment.insert(0, b'>');
        fragment.extend_from_slice(b"</");
        fragment.extend_from_slice(name);
        fragment.push(b'>');
        return Ok((range.end - 2..range.end, fragment));
    }
    let at = range.start
        + memchr::memmem::rfind(source, b"</")
            .ok_or_else(|| unsupported("missing content control parent end tag"))?;
    Ok((at..at, fragment))
}

pub(super) fn next_id(xml: &[u8]) -> Result<i32> {
    let mut reader = quick_xml::Reader::from_reader(xml);
    let mut ids = std::collections::HashSet::new();
    loop {
        match reader
            .read_event()
            .map_err(|e| litchi_docx::Error::Xml(e.to_string()))?
        {
            Event::Start(e) | Event::Empty(e) if e.local_name().as_ref() == b"id" => {
                for a in e.checked_attributes().flatten() {
                    if a.key.local_name().as_ref() == b"val"
                        && let Ok(s) = a.decoded_and_normalized_value(
                            quick_xml::XmlVersion::Explicit1_0,
                            reader.decoder(),
                        )
                        && let Ok(id) = s.trim().parse::<i32>()
                    {
                        ids.insert(id);
                    }
                }
            },
            Event::Eof => break,
            _ => {},
        }
    }
    (1..=i32::MAX)
        .find(|id| !ids.contains(id))
        .ok_or_else(|| unsupported("no available content control id"))
}
