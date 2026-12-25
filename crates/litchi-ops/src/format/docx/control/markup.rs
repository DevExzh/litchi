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

pub(super) const W14: &str = "http://schemas.microsoft.com/office/word/2010/wordml";
pub(super) const STRICT: &str = "http://purl.oclc.org/ooxml/wordprocessingml/main";
pub(super) const WORD: &str = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";

// The same property splices populate a newly created control and an
// existing one. The checkbox extension must be ignorable for older readers.
pub(super) fn empty_control(uri: &str, id: i32, kind: Kind) -> Vec<u8> {
    let mut xml = format!(r#"<w:sdt xmlns:w="{uri}"><w:sdtPr"#);
    if kind == Kind::Checkbox {
        write!(xml, r#" xmlns:w14="{W14}" xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006" mc:Ignorable="w14""#).expect("string write");
    }
    write!(xml, r#"><w:id w:val="{id}"/>"#).expect("string write");
    if kind == Kind::Checkbox {
        xml.push_str(r#"<w14:checkbox><w14:checked w14:val="0"/></w14:checkbox>"#);
    } else {
        write!(xml, "<w:{}/>", kind.as_str()).expect("string write");
    }
    xml.push_str("</w:sdtPr><w:sdtContent/></w:sdt>");
    xml.into_bytes()
}

#[derive(Default)]
struct Slot {
    depth: usize,
    name: String,
    start: usize,
    end: usize,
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
        b"id",
        b"tag",
        b"lock",
        b"placeholder",
        b"showingPlcHdr",
        b"dataBinding",
        b"temporary",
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

pub(super) fn reader<'a>(xml: &'a [u8], scope: &InScopeNamespaces) -> Result<NsReader<&'a [u8]>> {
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
    Ok(reader)
}

// Follow only direct children along the selected path. The deepest match
// also supplies the insertion point when one or more children are absent.
fn locate(xml: &[u8], scope: &InScopeNamespaces, path: &[&str], attr: &str) -> Result<Slot> {
    let mut reader = reader(xml, scope)?;
    let display = path.get(1) == Some(&"sdtContent");
    let mut slot = Slot::default();
    let mut text_start = None;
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
                if attr == "remove"
                    && matched == path.len()
                    && !(depth == matched
                        && same
                        && name == b"docPart"
                        && path.last() == Some(&"placeholder"))
                {
                    return Err(unsupported("the prompt contains other markup"));
                }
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
                        slot.start = begin;
                        slot.end = end;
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
                    } else if attr == "runs"
                        && same
                        && depth == path.len()
                        && matches!(name, b"t" | b"br" | b"cr" | b"tab" | b"sym")
                    {
                        // The font and code of a symbol go with its text.
                        if name != b"sym"
                            && e.checked_attributes().any(|a| {
                                a.map_or(true, |a| {
                                    !matches!(a.key.as_ref(), b"xml:space" | b"xmlns:w")
                                })
                            })
                        {
                            return Err(unsupported("cannot flatten extended run content"));
                        }
                        if empty {
                            slot.items.push(begin..end);
                        } else {
                            text_start = Some(begin);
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
                } else if text_start.is_some() {
                    return Err(unsupported("the control text contains other markup"));
                }
                if !empty {
                    depth += 1;
                }
            },
            Event::End(_) => {
                if let Some(start) = text_start.take() {
                    slot.items.push(start..end);
                }
                if depth == matched {
                    if slot.depth == depth {
                        slot.end = end;
                        slot.close = begin;
                    }
                    matched -= 1;
                }
                depth -= 1;
            },
            Event::Eof => break,
            Event::Comment(_) | Event::PI(_) if attr == "remove" && matched == path.len() => {
                return Err(unsupported("the prompt contains other markup"));
            },
            Event::Comment(_) | Event::PI(_)
                if display && (matched == path.len() || text_start.is_some()) =>
            {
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

pub(super) fn word_uri(xml: &[u8], scope: &InScopeNamespaces) -> Result<&'static str> {
    Ok(locate(xml, scope, &["sdt"], "")?.word)
}

pub(super) fn remove(xml: &mut Vec<u8>, scope: &InScopeNamespaces, key: &str) -> Result<()> {
    let slot = locate(xml, scope, &["sdt", "sdtPr", key], "remove")?;
    if slot.depth == 3 {
        xml.drain(slot.start..slot.end);
    }
    Ok(())
}

fn replace_items(xml: &mut Vec<u8>, slot: Slot, data: &str) {
    if let Some(first) = slot.items.first() {
        let mut cursor = first.start;
        let mut out = xml[..cursor].to_vec();
        out.extend_from_slice(data.as_bytes());
        for r in slot.items {
            out.extend_from_slice(&xml[cursor..r.start]);
            cursor = r.end;
        }
        out.extend_from_slice(&xml[cursor..]);
        *xml = out;
    } else {
        slot.insert(xml, data);
    }
}

fn run_content(text: &str, prefix: &str) -> String {
    let mut result = String::new();
    let mut rest = text;
    while let Some(index) = rest.find(['\t', '\n']) {
        let tag = if rest.as_bytes()[index] == b'\t' {
            "tab"
        } else {
            "br"
        };
        write!(
            result,
            r#"<{prefix}t xml:space="preserve">{}</{prefix}t><{prefix}{tag}/>"#,
            quick_xml::escape::escape(&rest[..index])
        )
        .expect("string write");
        rest = &rest[index + 1..];
    }
    write!(
        result,
        r#"<{prefix}t xml:space="preserve">{}</{prefix}t>"#,
        quick_xml::escape::escape(rest)
    )
    .expect("string write");
    result
}

pub(super) fn text(
    xml: &mut Vec<u8>,
    scope: &InScopeNamespaces,
    inline: bool,
    text: &str,
    kind: Kind,
) -> Result<()> {
    if kind == Kind::Text && text.contains('\n') {
        attribute(xml, scope, &["sdt", "sdtPr", "text"], "multiLine", "1")?;
    }
    let path: &[&str] = if inline {
        &["sdt", "sdtContent", "r", "t"]
    } else {
        &["sdt", "sdtContent", "p", "r", "t"]
    };
    let structural = text.contains(['\t', '\n'])
        || [
            b":br".as_slice(),
            b":tab",
            b":cr",
            b":sym",
            b"<br",
            b"<tab",
            b"<cr",
            b"<sym",
        ]
        .iter()
        .any(|tag| memchr::memmem::find(xml, tag).is_some());
    let slot = if structural {
        let runs = &path[..path.len() - 1];
        let slot = locate(xml, scope, runs, "runs")?;
        if slot.depth == runs.len() {
            let prefix = slot.name.strip_suffix('r').unwrap_or("w:");
            let data = run_content(text, prefix);
            replace_items(xml, slot, &data);
            return Ok(());
        }
        slot
    } else {
        locate(xml, scope, path, "space")?
    };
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
        let mut child = run_content(text, "w:");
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
        TEXT => return text(xml, scope, inline, v, kind),
        PLACEHOLDER_TEXT if v.is_empty() => return remove(xml, scope, "placeholder"),
        PLACEHOLDER if v == "false" => return remove(xml, scope, "showingPlcHdr"),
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
    if change.index == ITEMS {
        let slot = locate(xml, scope, path, attr)?;
        let mut list = String::new();
        if !v.is_empty() {
            for (i, pair) in v
                .split(',')
                .map(str::trim)
                .filter(|s| !s.is_empty())
                .enumerate()
            {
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
                    quick_xml::escape::escape(label.trim_end()),
                    quick_xml::escape::escape(value.trim_start())
                )
                .expect("writing to a string cannot fail");
            }
        }
        if slot.depth != path.len() {
            return Err(unsupported("missing list control"));
        }
        replace_items(xml, slot, &list);
        return Ok(());
    }
    let v = if matches!(change.index, CHECKED | PLACEHOLDER) {
        if v == "true" { "1" } else { "0" }
    } else {
        v
    };
    attribute(xml, scope, path, attr, v)
}

fn attribute(
    xml: &mut Vec<u8>,
    scope: &InScopeNamespaces,
    path: &[&str],
    attr: &str,
    v: &str,
) -> Result<()> {
    let key = path[path.len() - 1];
    let checkbox = key == "checked";
    let slot = locate(xml, scope, path, attr)?;
    if slot.formatting && !matches!(v, "contentLocked" | "sdtContentLocked") {
        return Err(unsupported(
            "the formatting permission requires a content lock",
        ));
    }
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
            let uri = if checkbox { W14 } else { slot.word };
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
        let (prefix, uri) = if checkbox {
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
