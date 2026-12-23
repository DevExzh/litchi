//! Change only the selected content control's direct lock declaration.

use super::{
    Docx, DocxEditor, Node,
    element::{element_path, refusal},
    write::Commit,
};
use crate::{Result, props::Props, registry::Operation, value::Scalar};
use crate::{
    node::spec::PropSpec,
    registry::Constraint,
    value::{Tokens, ValueType},
};
use litchi_ooxml_common::mce::InScopeNamespaces;
use quick_xml::{
    events::Event,
    name::{Namespace, PrefixDeclaration, ResolveResult},
    reader::NsReader,
};
use std::ops::Range;

static SDT_LOCK: Tokens = Tokens::new(
    "content control lock",
    &["unlocked", "sdtLocked", "contentLocked", "sdtContentLocked"],
    &[],
);

// `SdtBlockToNode`: the content control's identity.
crate::registry::registry! {
    pub(crate) SDT_PROPS, SDT_REGISTRY: () {
    crate::registry::Entry::read(PropSpec::new("type", ValueType::Text)),
    crate::registry::Entry {spec: PropSpec::new("lock", ValueType::Token(&SDT_LOCK)), access:crate::registry::Access::Set(()), constraint:Constraint::None, clear:false},
    crate::registry::Entry::read(PropSpec::new("alias", ValueType::Text)),
    crate::registry::Entry::read(PropSpec::new("tag", ValueType::Text)),
    crate::registry::Entry::read(PropSpec::new("sdtId", ValueType::Int)),
    }
}

impl Docx {
    pub(super) fn set_controls(
        &self,
        editor: DocxEditor,
        nodes: &[Node<'_>],
        props: &Props<'_>,
        budget: usize,
    ) -> Result<Commit> {
        let mut lock = None;
        for (k, v) in props.iter() {
            let (_, entry) = SDT_REGISTRY.resolve(k.as_str())?;
            entry.prepare(Operation::Set, v, |(), val| {
                if let Some(Scalar::Token(token)) = val {
                    lock = Some(token);
                }
                Ok(())
            })?;
        }
        self.change_main(editor, budget, nodes.len(), |xml, _, snapshot, _| {
            let Some(lock) = lock else {
                return Ok(xml.clone());
            };
            let mut edits = Vec::new();
            for node in nodes {
                let span = snapshot.element_range(&element_path(node)?)?;
                if let Some(edit) = lock_edit(xml, span, lock)? {
                    edits.push(edit);
                }
            }
            if edits.is_empty() {
                Ok(xml.clone())
            } else {
                super::main_part::splice(xml, edits, budget)
            }
        })
    }
}

fn lock_edit(
    xml: &[u8],
    span: Range<usize>,
    token: &str,
) -> Result<Option<(Range<usize>, Vec<u8>)>> {
    let scope = InScopeNamespaces::at_offset(xml, span.start, &Default::default())
        .map_err(litchi_docx::Error::from)?;
    let fragment = &xml[span.clone()];
    let mut reader = NsReader::from_reader(fragment);
    for (prefix, uri) in scope.iter() {
        let prefix = if prefix.is_empty() {
            PrefixDeclaration::Default
        } else {
            PrefixDeclaration::Named(prefix)
        };
        reader
            .resolver_mut()
            .add(prefix, Namespace(uri))
            .map_err(|_| refusal("invalid content control namespace"))?;
    }
    let mut depth = 0;
    let mut container = None;
    let mut properties = false;
    let mut insertion = None;
    let mut has_properties = false;
    let mut existing = None;
    let mut seen_lock = false;
    let mut word_uri = None;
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
                let word = match ns {
                    ResolveResult::Bound(n)
                        if n.as_ref()
                            == b"http://schemas.openxmlformats.org/wordprocessingml/2006/main" =>
                    {
                        Some("http://schemas.openxmlformats.org/wordprocessingml/2006/main")
                    },
                    ResolveResult::Bound(n)
                        if n.as_ref() == b"http://purl.oclc.org/ooxml/wordprocessingml/main" =>
                    {
                        Some("http://purl.oclc.org/ooxml/wordprocessingml/main")
                    },
                    _ => None,
                };
                if depth == 0 {
                    word_uri = word.filter(|_| local.as_ref() == b"sdt");
                    container = Some((end, empty, e.name().as_ref().to_vec()));
                } else if depth == 1 && word.is_some() && local.as_ref() == b"sdtPr" {
                    if has_properties {
                        return Err(refusal("the control has duplicate property containers"));
                    }
                    has_properties = true;
                    properties = !empty;
                    container = Some((end, empty, e.name().as_ref().to_vec()));
                } else if depth == 2 && properties && word.is_some() && local.as_ref() == b"lock" {
                    if seen_lock {
                        return Err(refusal("the control has duplicate lock properties"));
                    }
                    seen_lock = true;
                    for attr in e.attributes() {
                        let attr = attr.map_err(|_| refusal("invalid lock attribute"))?;
                        let (ns, local) = reader.resolver().resolve_attribute(attr.key);
                        if local.as_ref() == b"formattingAllowed"
                            && !matches!(token, "contentLocked" | "sdtContentLocked")
                        {
                            return Err(refusal(
                                "the formatting permission requires a content lock",
                            ));
                        }
                        if !matches!(ns,ResolveResult::Bound(n) if Some(n.as_ref())==word.map(str::as_bytes))
                            || local.as_ref() != b"val"
                        {
                            continue;
                        }
                        if existing.is_some() {
                            return Err(refusal("the lock has duplicate values"));
                        }
                        let at = attr
                            .value
                            .as_ptr()
                            .addr()
                            .checked_sub(fragment.as_ptr().addr())
                            .filter(|offset| {
                                (*offset >= begin) && offset.saturating_add(attr.value.len()) <= end
                            })
                            .ok_or_else(|| refusal("the lock value is outside its source tag"))?;
                        existing = Some(span.start + at..span.start + at + attr.value.len());
                    }
                    if existing.is_none() {
                        return Err(refusal("the lock value is missing"));
                    }
                }
                if depth == 2
                    && properties
                    && insertion.is_none()
                    && !(word.is_some()
                        && matches!(local.as_ref(), b"rPr" | b"alias" | b"tag" | b"id"))
                {
                    insertion = Some(begin);
                }
                if !empty {
                    depth += 1;
                }
            },
            Event::End(_) => {
                if depth == 2 && properties {
                    insertion.get_or_insert(begin);
                    properties = false;
                }
                depth -= 1;
            },
            Event::Eof => break,
            _ => {},
        }
    }
    let uri =
        word_uri.ok_or_else(|| refusal("the selected element is not a Word content control"))?;
    if let Some(range) = existing {
        return Ok(
            (xml[range.clone()] != *token.as_bytes()).then(|| (range, token.as_bytes().to_vec()))
        );
    }
    if token == "unlocked" {
        return Ok(None);
    }
    let (end, empty, name) = container.ok_or_else(|| refusal("empty content-control fragment"))?;
    let lock = format!(r#"<w:lock xmlns:w="{uri}" w:val="{token}"/>"#);
    let mut child = if has_properties {
        lock
    } else {
        format!(r#"<w:sdtPr xmlns:w="{uri}">{lock}</w:sdtPr>"#)
    }
    .into_bytes();
    let at = span.start + end;
    if empty {
        let mut opened = vec![b'>'];
        opened.append(&mut child);
        opened.extend_from_slice(b"</");
        opened.extend(name);
        opened.push(b'>');
        Ok(Some((at - 2..at, opened)))
    } else {
        let offset = span.start + insertion.unwrap_or(end);
        Ok(Some((offset..offset, child)))
    }
}
