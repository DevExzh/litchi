//! Read and change direct properties of a block content control.

use super::spec::index_of;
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
use litchi_ooxml_common::xml::attributes::BytesStartExt as _;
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
    read("type", ValueType::Text),
    writable("lock", ValueType::Token(&SDT_LOCK)),
    writable("alias", ValueType::Text),
    writable("tag", ValueType::Text),
    read("sdtId", ValueType::Int),
    read("checked", ValueType::Bool),
    read("format", ValueType::Text),
    read("items", ValueType::Text),
    read("placeholder", ValueType::Bool),
    read("placeholderText", ValueType::Text),
    read("date.fullDate", ValueType::Text),
    read("date.calendar", ValueType::Text),
    read("date.lid", ValueType::Text),
    read("date.storeMappedDataAs", ValueType::Text),
    read("comboBox.lastValue", ValueType::Text),
    read("dropDown.lastValue", ValueType::Text),
    read("editable", ValueType::Bool),
    }
}

const fn read(name: &'static str, ty: ValueType) -> crate::registry::Entry<()> {
    crate::registry::Entry::read(PropSpec::new(name, ty))
}

const fn writable(name: &'static str, ty: ValueType) -> crate::registry::Entry<()> {
    crate::registry::Entry {
        spec: PropSpec::new(name, ty),
        access: crate::registry::Access::Set(()),
        constraint: Constraint::None,
        clear: false,
    }
}

pub(super) fn value(
    details: &litchi_docx::document::ControlDetails,
    kind: litchi_docx::content_control::Kind,
    lock: litchi_docx::content_control::Lock,
    index: usize,
) -> Option<crate::node::Value<'static>> {
    use crate::node::Value;
    use litchi_docx::content_control::Kind;
    let text = |s: &Option<String>| s.clone().map(|s| Value::Text(s.into()));
    const EDITABLE: usize = index_of(SDT_PROPS, "editable");
    const PLACEHOLDER: usize = index_of(SDT_PROPS, "placeholder");
    const PLACEHOLDER_TEXT: usize = index_of(SDT_PROPS, "placeholderText");
    const CHECKED: usize = index_of(SDT_PROPS, "checked");
    const FORMAT: usize = index_of(SDT_PROPS, "format");
    const DATE: usize = index_of(SDT_PROPS, "date.fullDate");
    const CALENDAR: usize = index_of(SDT_PROPS, "date.calendar");
    const LANGUAGE: usize = index_of(SDT_PROPS, "date.lid");
    const MAPPING: usize = index_of(SDT_PROPS, "date.storeMappedDataAs");
    const COMBO_VALUE: usize = index_of(SDT_PROPS, "comboBox.lastValue");
    const DROPDOWN_VALUE: usize = index_of(SDT_PROPS, "dropDown.lastValue");
    const ITEMS: usize = index_of(SDT_PROPS, "items");
    match index {
        EDITABLE => Some(Value::Bool(!lock.locks_content())),
        PLACEHOLDER => Some(Value::Bool(details.showing_placeholder)),
        PLACEHOLDER_TEXT => text(&details.placeholder),
        CHECKED => details.checked.map(Value::Bool),
        FORMAT => text(&details.format),
        DATE => text(&details.date),
        CALENDAR => text(&details.calendar),
        LANGUAGE => text(&details.language),
        MAPPING => text(&details.mapping),
        COMBO_VALUE if kind == Kind::ComboBox => text(&details.last_value),
        DROPDOWN_VALUE if kind == Kind::Dropdown => text(&details.last_value),
        ITEMS if matches!(kind, Kind::ComboBox | Kind::Dropdown) => {
            let mut result = String::new();
            for (i, (label, stored)) in details.items.iter().enumerate() {
                if i > 0 {
                    result.push(',');
                }
                result.push_str(label);
                if label != stored {
                    result.push('|');
                    result.push_str(stored);
                }
            }
            Some(Value::Text(result.into()))
        },
        _ => None,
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
        let mut changes = Vec::new();
        for (k, v) in props.iter() {
            let property_error = |error| super::structure::property_error(error, k);
            let (_, entry) = SDT_REGISTRY.resolve(k.as_str()).map_err(property_error)?;
            let key = entry.spec.name;
            if changes.iter().any(|(name, _)| *name == key) {
                return Err(crate::Error::new(
                    crate::Code::InvalidValue,
                    "repeated content control property",
                )
                .with_property_wire(key));
            }
            entry
                .prepare(Operation::Set, v, |(), val| {
                    let Some(Scalar::Text(s) | Scalar::Token(s)) = val else {
                        return Err(refusal("expected a content control value"));
                    };
                    if s.chars()
                        .any(|ch| ch < ' ' || matches!(ch, '\u{fffe}' | '\u{ffff}'))
                    {
                        return Err(crate::Error::new(
                            crate::Code::InvalidValue,
                            "invalid control property character",
                        )
                        .with_property_wire(key));
                    }
                    changes.push((key, s.to_owned()));
                    Ok(())
                })
                .map_err(property_error)?;
        }
        self.change_main(editor, budget, nodes.len(), |xml, _, snapshot, _| {
            let mut edits = Vec::new();
            for node in nodes {
                let super::node::Value::Sdt(block) = &node.value else {
                    return Err(refusal("expected a content control"));
                };
                let control = block
                    .indexed()?
                    .content_control()
                    .ok_or_else(|| refusal("missing content control"))?;
                let span = snapshot.element_range(&element_path(node)?)?;
                let scope = InScopeNamespaces::at_offset(xml, span.start, &Default::default())
                    .map_err(litchi_docx::Error::from)?;
                let mut fragment = std::borrow::Cow::Borrowed(&xml[span.clone()]);
                for (key, value) in &changes {
                    if *key != "lock" {
                        let old = if *key == "tag" {
                            control.tag()?
                        } else {
                            control.alias()?
                        };
                        if old == Some(value.as_str()) {
                            continue;
                        }
                        if control.lock()? != litchi_docx::content_control::Lock::Unlocked {
                            return Err(
                                refusal("the content control is locked").with_property_wire(*key)
                            );
                        }
                        if control.details()?.bound {
                            return Err(refusal("the content control is data-bound")
                                .with_property_wire(*key));
                        }
                    }
                    let token = quick_xml::escape::escape(value);
                    if let Some((range, replacement)) =
                        property_edit(&fragment, &scope, key, &token)?
                    {
                        fragment.to_mut().splice(range, replacement);
                    }
                }
                if let std::borrow::Cow::Owned(bytes) = fragment {
                    edits.push((span, bytes));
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

fn property_edit(
    fragment: &[u8],
    scope: &InScopeNamespaces,
    key: &str,
    token: &str,
) -> Result<Option<(Range<usize>, Vec<u8>)>> {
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
    let mut seen_property = false;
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
                } else if depth == 2
                    && properties
                    && word.is_some()
                    && local.as_ref() == key.as_bytes()
                {
                    if seen_property {
                        return Err(refusal("the control repeats a property"));
                    }
                    seen_property = true;
                    for attr in e.checked_attributes() {
                        let attr = attr.map_err(|_| refusal("invalid control attribute"))?;
                        let (ns, local) = reader.resolver().resolve_attribute(attr.key);
                        if key == "lock"
                            && local.as_ref() == b"formattingAllowed"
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
                            return Err(refusal("the control property has duplicate values"));
                        }
                        let at = attr
                            .value
                            .as_ptr()
                            .addr()
                            .checked_sub(fragment.as_ptr().addr())
                            .filter(|offset| {
                                (*offset >= begin) && offset.saturating_add(attr.value.len()) <= end
                            })
                            .ok_or_else(|| {
                                refusal("the control property value is outside its source tag")
                            })?;
                        existing = Some(at..at + attr.value.len());
                    }
                    if existing.is_none() {
                        return Err(refusal("the control property value is missing"));
                    }
                }
                if depth == 2
                    && properties
                    && insertion.is_none()
                    && !(word.is_some()
                        && match local.as_ref() {
                            b"rPr" => true,
                            b"alias" => key != "alias",
                            b"tag" | b"id" => key == "lock",
                            _ => false,
                        })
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
        return Ok((fragment[range.clone()] != *token.as_bytes())
            .then(|| (range, token.as_bytes().to_vec())));
    }
    if key == "lock" && token == "unlocked" {
        return Ok(None);
    }
    let (end, empty, name) = container.ok_or_else(|| refusal("empty content-control fragment"))?;
    let lock = format!(r#"<w:{key} xmlns:w="{uri}" w:val="{token}"/>"#);
    let mut child = if has_properties {
        lock
    } else {
        format!(r#"<w:sdtPr xmlns:w="{uri}">{lock}</w:sdtPr>"#)
    }
    .into_bytes();
    let at = end;
    if empty {
        let mut opened = vec![b'>'];
        opened.append(&mut child);
        opened.extend_from_slice(b"</");
        opened.extend(name);
        opened.push(b'>');
        Ok(Some((at - 2..at, opened)))
    } else {
        let offset = insertion.unwrap_or(end);
        Ok(Some((offset..offset, child)))
    }
}
