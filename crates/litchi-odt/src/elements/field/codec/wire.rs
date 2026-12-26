use super::super::model::*;
use super::super::{
    FORM_NAMESPACE, MAX_DATABASE_VALUE, MAX_DROP_DOWN_LABELS, MAX_FIELD_DEPTH, MAX_FIELDS,
    MAX_META_FIELD_ATTRIBUTES, MAX_META_FIELD_DEPTH, MAX_META_FIELD_NODES,
    MAX_META_FIELD_XML_BYTES, STYLE_NAMESPACE, TEXT_DATABASE_NAMESPACE, XLINK_NAMESPACE,
    XML_NAMESPACE,
};
use super::validation::{
    DatabaseAttributes, append_database_size, checked_field_depth, reject_database_attributes,
    reject_drop_down_attributes, validate_database_field, validate_database_parent,
    validate_drop_down_parent, validate_meta_field_parent, validate_note_body_attributes,
};
use crate::elements::xml::decode_reference;
use litchi_core::{Error, Result};
use quick_xml::XmlVersion;
use quick_xml::events::Event;
use quick_xml::reader::NsReader;
use std::borrow::Cow;
use std::collections::{HashMap, HashSet};

fn try_push<T>(items: &mut Vec<T>, value: T, resource: &'static str) -> Result<()> {
    items
        .try_reserve(1)
        .map_err(|source| Error::Allocation { resource, source })?;
    items.push(value);
    Ok(())
}

fn try_copy_string(value: &str, resource: &'static str) -> Result<String> {
    let mut output = String::new();
    output
        .try_reserve(value.len())
        .map_err(|source| Error::Allocation { resource, source })?;
    output.push_str(value);
    Ok(output)
}

fn try_clone_meta_attributes(attributes: &[MetaFieldAttribute]) -> Result<Vec<MetaFieldAttribute>> {
    let mut output = Vec::new();
    output
        .try_reserve_exact(attributes.len())
        .map_err(|source| Error::Allocation {
            resource: "ODT note-body attribute projection",
            source,
        })?;
    for attribute in attributes {
        output.push(MetaFieldAttribute {
            namespace_uri: try_copy_string(
                &attribute.namespace_uri,
                "ODT note-body attribute namespace",
            )?,
            local_name: try_copy_string(&attribute.local_name, "ODT note-body attribute name")?,
            value: try_copy_string(&attribute.value, "ODT note-body attribute value")?,
        });
    }
    Ok(output)
}

struct ActiveDatabaseField {
    depth: usize,
    field: DatabaseField,
    connection_depth: Option<usize>,
}

struct ActiveDropDownField {
    depth: usize,
    label_depth: Option<usize>,
    display_started: bool,
    aggregate: usize,
    name: String,
    labels: Vec<DropDownLabel>,
    display_text: String,
}

#[derive(Debug)]
struct ActiveMetaField {
    depth: usize,
    order: usize,
    xml_id: String,
    data_style_name: Option<String>,
    builder: MetaContentBuilder,
}

#[derive(Debug)]
struct ActiveNoteBody {
    depth: usize,
    order: usize,
    builder: MetaContentBuilder,
}

#[derive(Debug)]
struct MetaContentBuilder {
    roots: Vec<MetaFieldNode>,
    stack: Vec<MetaFieldElement>,
    nodes: usize,
    aggregate: usize,
    root_grammar: MetaContentGrammar,
    root_name: &'static str,
}

impl Default for MetaContentBuilder {
    fn default() -> Self {
        Self::new(MetaContentGrammar::ParagraphOrHyperlink, "text:meta-field")
    }
}

impl MetaContentBuilder {
    fn new(root_grammar: MetaContentGrammar, root_name: &'static str) -> Self {
        Self {
            roots: Vec::new(),
            stack: Vec::new(),
            nodes: 0,
            aggregate: 0,
            root_grammar,
            root_name,
        }
    }

    fn note_body() -> Self {
        Self::new(MetaContentGrammar::NoteBody, "text:note-body")
    }

    fn push_text(&mut self, value: &str) -> Result<()> {
        if self.stack.is_empty() && self.root_grammar == MetaContentGrammar::NoteBody {
            if value.chars().all(char::is_whitespace) {
                return Ok(());
            }
            return Err(Error::InvalidFormat(
                "text:note-body cannot contain direct character data".to_string(),
            ));
        }
        add_meta_size(&mut self.aggregate, value.len())?;
        if let Some(MetaFieldNode::Text(text)) = self.current_nodes_mut().last_mut() {
            text.try_reserve(value.len())
                .map_err(|source| Error::Allocation {
                    resource: "ODT note-body text projection",
                    source,
                })?;
            text.push_str(value);
        } else {
            self.add_node()?;
            let text = try_copy_string(value, "ODT note-body text projection")?;
            self.push_node(MetaFieldNode::Text(text))?;
        }
        Ok(())
    }

    fn start_element(
        &mut self,
        namespace_uri: String,
        local_name: String,
        attributes: Vec<MetaFieldAttribute>,
    ) -> Result<()> {
        if self.stack.is_empty()
            && meta_child_grammar(self.root_grammar, &namespace_uri, &local_name).is_err()
        {
            return Err(Error::InvalidFormat(format!(
                "{}:{local_name} is not permitted directly in {}",
                namespace_uri, self.root_name
            )));
        }
        validate_meta_element_parts(
            &namespace_uri,
            &local_name,
            &attributes,
            &mut self.aggregate,
        )?;
        if self.stack.len() >= MAX_META_FIELD_DEPTH {
            return Err(Error::InvalidFormat(format!(
                "text:meta-field content exceeds {MAX_META_FIELD_DEPTH} levels"
            )));
        }
        self.add_node()?;
        try_push(
            &mut self.stack,
            MetaFieldElement {
                namespace_uri,
                local_name,
                attributes,
                children: Vec::new(),
            },
            "ODT note-body element stack",
        )?;
        Ok(())
    }

    fn empty_element(
        &mut self,
        namespace_uri: String,
        local_name: String,
        attributes: Vec<MetaFieldAttribute>,
    ) -> Result<()> {
        self.start_element(namespace_uri, local_name, attributes)?;
        self.end_element()
    }

    fn end_element(&mut self) -> Result<()> {
        let element = self.stack.pop().ok_or_else(|| {
            Error::InvalidFormat("text:meta-field content stack underflow".to_string())
        })?;
        self.push_node(MetaFieldNode::Element(element))?;
        Ok(())
    }

    fn finish_meta_field(self) -> Result<MetaFieldContent> {
        if !self.stack.is_empty() {
            return Err(Error::InvalidFormat(
                "incomplete text:meta-field content".to_string(),
            ));
        }
        MetaFieldContent::new(self.roots)
    }

    fn finish_note_body(self) -> Result<NoteBodyContent> {
        if !self.stack.is_empty() {
            return Err(Error::InvalidFormat(
                "incomplete text:note-body content".to_string(),
            ));
        }
        NoteBodyContent::new(self.roots)
    }

    fn push_node(&mut self, node: MetaFieldNode) -> Result<()> {
        let nodes = self.current_nodes_mut();
        // Most note paragraphs have just one text run, and list items
        // just one paragraph. These vectors live until all notes validate.
        if nodes.is_empty() {
            nodes.try_reserve_exact(1)
        } else {
            nodes.try_reserve(1)
        }
        .map_err(|source| Error::Allocation {
            resource: "ODT note-body node projection",
            source,
        })?;
        nodes.push(node);
        Ok(())
    }

    fn current_nodes_mut(&mut self) -> &mut Vec<MetaFieldNode> {
        if let Some(element) = self.stack.last_mut() {
            &mut element.children
        } else {
            &mut self.roots
        }
    }

    fn add_node(&mut self) -> Result<()> {
        self.nodes = self.nodes.checked_add(1).ok_or_else(|| {
            Error::InvalidFormat("text:meta-field node count overflow".to_string())
        })?;
        if self.nodes > MAX_META_FIELD_NODES {
            return Err(Error::InvalidFormat(format!(
                "text:meta-field exceeds {MAX_META_FIELD_NODES} content nodes"
            )));
        }
        Ok(())
    }
}

pub(in crate::elements::field) fn parse_meta_fields(xml: &str) -> Result<Vec<DynamicTextField>> {
    if xml.len() > MAX_META_FIELD_XML_BYTES {
        return Err(Error::InvalidFormat(format!(
            "field XML exceeds {MAX_META_FIELD_XML_BYTES} bytes"
        )));
    }
    let mut reader = NsReader::from_str(xml);
    reader.config_mut().check_end_names = true;
    reader.config_mut().trim_text(false);
    let mut buffer = Vec::new();
    let mut depth = 0usize;
    let mut stack: Vec<(Option<String>, String)> = Vec::new();
    let mut active: Vec<ActiveMetaField> = Vec::new();
    let mut completed = Vec::new();
    let mut next_order = 0usize;
    let mut document_xml_ids = HashSet::new();

    loop {
        let (namespace, event) = reader
            .read_resolved_event_into(&mut buffer)
            .map_err(|error| Error::InvalidFormat(format!("invalid meta-field XML: {error}")))?;
        match event {
            Event::Start(ref source) => {
                let namespace_uri = resolved_namespace(&namespace)?;
                collect_document_xml_id(&reader, source, &mut document_xml_ids)?;
                let local = utf8(source.local_name().as_ref(), "meta-field element name")?;
                if !active.is_empty() {
                    let attributes = parse_meta_node_attributes(&reader, source)?;
                    for field in &mut active {
                        field.builder.start_element(
                            try_copy_string(
                                namespace_uri.as_deref().ok_or_else(|| {
                                    Error::InvalidFormat(
                                        "unqualified meta-field child element".to_string(),
                                    )
                                })?,
                                "ODT meta-field child namespace",
                            )?,
                            try_copy_string(&local, "ODT meta-field child name")?,
                            try_clone_meta_attributes(&attributes)?,
                        )?;
                    }
                }
                depth = depth.checked_add(1).ok_or_else(|| {
                    Error::InvalidFormat("meta-field XML depth overflow".to_string())
                })?;
                if namespace_uri.as_deref() == Some(TEXT_DATABASE_NAMESPACE)
                    && local == "meta-field"
                {
                    validate_meta_field_parent(stack.last())?;
                    let (xml_id, data_style_name) = parse_meta_root_attributes(&reader, source)?;
                    if next_order >= MAX_FIELDS {
                        return Err(Error::InvalidFormat(
                            "too many text:meta-field elements".to_string(),
                        ));
                    }
                    try_push(
                        &mut active,
                        ActiveMetaField {
                            depth,
                            order: next_order,
                            xml_id,
                            data_style_name,
                            builder: MetaContentBuilder::default(),
                        },
                        "ODT active meta-field projection",
                    )?;
                    next_order += 1;
                }
                try_push(
                    &mut stack,
                    (namespace_uri, local),
                    "ODT meta-field XML stack",
                )?;
            },
            Event::Empty(ref source) => {
                let namespace_uri = resolved_namespace(&namespace)?;
                collect_document_xml_id(&reader, source, &mut document_xml_ids)?;
                let local = utf8(source.local_name().as_ref(), "meta-field element name")?;
                if !active.is_empty() {
                    let attributes = parse_meta_node_attributes(&reader, source)?;
                    for field in &mut active {
                        field.builder.empty_element(
                            try_copy_string(
                                namespace_uri.as_deref().ok_or_else(|| {
                                    Error::InvalidFormat(
                                        "unqualified meta-field child element".to_string(),
                                    )
                                })?,
                                "ODT meta-field child namespace",
                            )?,
                            try_copy_string(&local, "ODT meta-field child name")?,
                            try_clone_meta_attributes(&attributes)?,
                        )?;
                    }
                }
                if namespace_uri.as_deref() == Some(TEXT_DATABASE_NAMESPACE)
                    && local == "meta-field"
                {
                    validate_meta_field_parent(stack.last())?;
                    let (xml_id, data_style_name) = parse_meta_root_attributes(&reader, source)?;
                    try_push(
                        &mut completed,
                        (
                            next_order,
                            DynamicTextField::MetaField {
                                xml_id,
                                data_style_name,
                                content: MetaFieldContent::new(Vec::new())?,
                            },
                        ),
                        "ODT completed meta-field projection",
                    )?;
                    next_order += 1;
                }
            },
            Event::Text(ref value) => {
                let value = value
                    .xml_content(XmlVersion::Explicit1_0)
                    .map_err(|error| {
                        Error::InvalidFormat(format!("invalid meta-field text: {error}"))
                    })?;
                for field in &mut active {
                    field.builder.push_text(&value)?;
                }
            },
            Event::CData(ref value) => {
                let value = value
                    .xml_content(XmlVersion::Explicit1_0)
                    .map_err(|error| {
                        Error::InvalidFormat(format!("invalid meta-field CDATA: {error}"))
                    })?;
                for field in &mut active {
                    field.builder.push_text(&value)?;
                }
            },
            Event::GeneralRef(ref reference) => {
                let value = decode_reference(reference, "meta-field")?;
                for field in &mut active {
                    field.builder.push_text(&value)?;
                }
            },
            Event::End(_) => {
                for field in &mut active {
                    if field.depth < depth {
                        field.builder.end_element()?;
                    }
                }
                if let Some(field) = active.pop_if(|field| field.depth == depth) {
                    try_push(
                        &mut completed,
                        (
                            field.order,
                            DynamicTextField::MetaField {
                                xml_id: field.xml_id,
                                data_style_name: field.data_style_name,
                                content: field.builder.finish_meta_field()?,
                            },
                        ),
                        "ODT completed meta-field projection",
                    )?;
                }
                stack.pop().ok_or_else(|| {
                    Error::InvalidFormat("meta-field XML stack underflow".to_string())
                })?;
                depth = depth.checked_sub(1).ok_or_else(|| {
                    Error::InvalidFormat("meta-field XML depth underflow".to_string())
                })?;
            },
            Event::DocType(_) => {
                return Err(Error::InvalidFormat(
                    "DOCTYPE is not permitted in ODF field XML".to_string(),
                ));
            },
            Event::PI(_) if !active.is_empty() => {
                return Err(Error::InvalidFormat(
                    "processing instructions are not permitted in text:meta-field".to_string(),
                ));
            },
            Event::Eof => break,
            _ => {},
        }
        buffer.clear();
    }
    if depth != 0 || !stack.is_empty() || !active.is_empty() {
        return Err(Error::InvalidFormat(
            "incomplete meta-field XML".to_string(),
        ));
    }
    litchi_core::sort::by_key(&mut completed, |(order, _)| *order);
    let mut fields = Vec::new();
    fields
        .try_reserve_exact(completed.len())
        .map_err(|source| Error::Allocation {
            resource: "ODT sorted meta-field projection",
            source,
        })?;
    for (_, field) in completed {
        fields.push(field);
    }
    Ok(fields)
}

/// Parse every direct `text:note-body` child of an ODF `text:note` into the
/// shared inert mixed-content model. This does not evaluate fields, links,
/// event listeners, scripts, or macros represented by the nodes.
pub(in crate::elements::field) fn parse_note_body_contents(
    xml: &str,
) -> Result<Vec<NoteBodyContent>> {
    let mut reader = NsReader::from_str(xml);
    reader.config_mut().check_end_names = true;
    reader.config_mut().trim_text(false);
    let mut scan = NoteBodies::default();
    loop {
        let event = reader
            .read_event()
            .map_err(|error| Error::InvalidFormat(format!("invalid note-body XML: {error}")))?;
        let (namespace, event) = reader.resolver().resolve_event(event);
        if matches!(event, Event::Eof) {
            break;
        }
        scan.event(&reader, &namespace, &event)?;
    }
    scan.finish()
}

#[derive(Default)]
pub(crate) struct NoteBodies {
    depth: usize,
    // Only the immediate parent decides whether a note body starts.
    note_parents: Vec<bool>,
    active: Vec<ActiveNoteBody>,
    completed: Vec<(usize, NoteBodyContent)>,
    next_order: usize,
}

impl NoteBodies {
    pub(crate) fn event(
        &mut self,
        reader: &NsReader<&[u8]>,
        namespace: &quick_xml::name::ResolveResult<'_>,
        event: &Event<'_>,
    ) -> Result<()> {
        match event {
            Event::Start(source) => {
                let namespace_uri = namespace_str(namespace)?;
                let local_name = source.local_name();
                let local = utf8_str(local_name.as_ref(), "note-body element name")?;
                let is_note_body = namespace_uri == Some(TEXT_DATABASE_NAMESPACE)
                    && local == "note-body"
                    && self.note_parents.last() == Some(&true);
                if is_note_body {
                    validate_note_body_attributes(source)?;
                }
                if !self.active.is_empty() {
                    let attributes = parse_meta_node_attributes(reader, source)?;
                    let namespace_uri = namespace_uri.ok_or_else(|| {
                        Error::InvalidFormat("unqualified note-body child element".to_string())
                    })?;
                    for body in &mut self.active {
                        body.builder.start_element(
                            try_copy_string(namespace_uri, "ODT note-body element namespace")?,
                            try_copy_string(local, "ODT note-body element name")?,
                            try_clone_meta_attributes(&attributes)?,
                        )?;
                    }
                }
                self.depth = self.depth.checked_add(1).ok_or_else(|| {
                    Error::InvalidFormat("note-body XML depth overflow".to_string())
                })?;
                if self.depth > MAX_FIELD_DEPTH {
                    return Err(Error::InvalidFormat(format!(
                        "note-body XML exceeds {MAX_FIELD_DEPTH} levels"
                    )));
                }
                if is_note_body {
                    if self.next_order >= MAX_FIELDS {
                        return Err(Error::InvalidFormat(
                            "document exceeds note-body limit".to_string(),
                        ));
                    }
                    try_push(
                        &mut self.active,
                        ActiveNoteBody {
                            depth: self.depth,
                            order: self.next_order,
                            builder: MetaContentBuilder::note_body(),
                        },
                        "ODT active note-body projection",
                    )?;
                    self.next_order += 1;
                }
                try_push(
                    &mut self.note_parents,
                    namespace_uri == Some(TEXT_DATABASE_NAMESPACE) && local == "note",
                    "ODT note-body XML stack",
                )?;
            },
            Event::Empty(source) => {
                let namespace_uri = namespace_str(namespace)?;
                let local_name = source.local_name();
                let local = utf8_str(local_name.as_ref(), "note-body element name")?;
                let is_note_body = namespace_uri == Some(TEXT_DATABASE_NAMESPACE)
                    && local == "note-body"
                    && self.note_parents.last() == Some(&true);
                if is_note_body {
                    validate_note_body_attributes(source)?;
                }
                if !self.active.is_empty() {
                    let attributes = parse_meta_node_attributes(reader, source)?;
                    let namespace_uri = namespace_uri.ok_or_else(|| {
                        Error::InvalidFormat("unqualified note-body child element".to_string())
                    })?;
                    for body in &mut self.active {
                        body.builder.empty_element(
                            try_copy_string(namespace_uri, "ODT note-body element namespace")?,
                            try_copy_string(local, "ODT note-body element name")?,
                            try_clone_meta_attributes(&attributes)?,
                        )?;
                    }
                }
                if is_note_body {
                    if self.next_order >= MAX_FIELDS {
                        return Err(Error::InvalidFormat(
                            "document exceeds note-body limit".to_string(),
                        ));
                    }
                    try_push(
                        &mut self.completed,
                        (self.next_order, NoteBodyContent::new(Vec::new())?),
                        "ODT completed note-body projection",
                    )?;
                    self.next_order += 1;
                }
            },
            Event::Text(value) if !self.active.is_empty() => {
                let value = value
                    .xml_content(XmlVersion::Explicit1_0)
                    .map_err(|error| {
                        Error::InvalidFormat(format!("invalid note-body text: {error}"))
                    })?;
                for body in &mut self.active {
                    body.builder.push_text(&value)?;
                }
            },
            Event::CData(value) if !self.active.is_empty() => {
                let value = value
                    .xml_content(XmlVersion::Explicit1_0)
                    .map_err(|error| {
                        Error::InvalidFormat(format!("invalid note-body CDATA: {error}"))
                    })?;
                for body in &mut self.active {
                    body.builder.push_text(&value)?;
                }
            },
            Event::GeneralRef(reference) if !self.active.is_empty() => {
                let value = decode_reference(reference, "note-body")?;
                for body in &mut self.active {
                    body.builder.push_text(&value)?;
                }
            },
            Event::End(_) => {
                for body in &mut self.active {
                    if body.depth < self.depth {
                        body.builder.end_element()?;
                    }
                }
                if let Some(body) = self.active.pop_if(|body| body.depth == self.depth) {
                    try_push(
                        &mut self.completed,
                        (body.order, body.builder.finish_note_body()?),
                        "ODT completed note-body projection",
                    )?;
                }
                self.note_parents.pop().ok_or_else(|| {
                    Error::InvalidFormat("note-body XML stack underflow".to_string())
                })?;
                self.depth = self.depth.checked_sub(1).ok_or_else(|| {
                    Error::InvalidFormat("note-body XML depth underflow".to_string())
                })?;
            },
            Event::DocType(_) => {
                return Err(Error::InvalidFormat(
                    "DOCTYPE is not permitted in ODF note-body XML".to_string(),
                ));
            },
            Event::PI(_) if !self.active.is_empty() => {
                return Err(Error::InvalidFormat(
                    "processing instructions are not permitted in text:note-body".to_string(),
                ));
            },
            _ => {},
        }
        Ok(())
    }
    pub(crate) fn finish(mut self) -> Result<Vec<NoteBodyContent>> {
        if self.depth != 0 || !self.note_parents.is_empty() || !self.active.is_empty() {
            return Err(Error::InvalidFormat("incomplete note-body XML".to_string()));
        }
        litchi_core::sort::by_key(&mut self.completed, |(order, _)| *order);
        let mut bodies = Vec::new();
        bodies
            .try_reserve_exact(self.completed.len())
            .map_err(|source| Error::Allocation {
                resource: "ODT sorted note-body projection",
                source,
            })?;
        for (_, body) in self.completed {
            bodies.push(body);
        }
        Ok(bodies)
    }
}

fn collect_document_xml_id(
    reader: &NsReader<&[u8]>,
    source: &quick_xml::events::BytesStart<'_>,
    ids: &mut HashSet<String>,
) -> Result<()> {
    for attribute in source.attributes().with_checks(true) {
        let attribute = attribute.map_err(|error| {
            Error::InvalidFormat(format!(
                "invalid XML attribute while collecting xml:id: {error}"
            ))
        })?;
        let (namespace, local) = reader.resolver().resolve_attribute(attribute.key);
        if resolved_namespace(&namespace)?.as_deref() != Some(XML_NAMESPACE)
            || local.as_ref() != b"id"
        {
            continue;
        }
        let value = attribute
            .decoded_and_normalized_value(XmlVersion::Explicit1_0, reader.decoder())
            .map_err(|error| Error::InvalidFormat(format!("invalid xml:id value: {error}")))?;
        validate_xml_id(&value)?;
        if ids.contains(value.as_ref()) {
            return Err(Error::InvalidFormat(format!(
                "duplicate document xml:id '{value}'"
            )));
        }
        ids.try_reserve(1).map_err(|source| Error::Allocation {
            resource: "ODT document xml:id index",
            source,
        })?;
        let value = match value {
            Cow::Owned(value) => value,
            Cow::Borrowed(value) => try_copy_string(value, "ODT document xml:id")?,
        };
        ids.insert(value);
    }
    Ok(())
}

fn parse_meta_root_attributes(
    reader: &NsReader<&[u8]>,
    source: &quick_xml::events::BytesStart<'_>,
) -> Result<(String, Option<String>)> {
    let mut xml_id = None;
    let mut data_style_name = None;
    for attribute in source.attributes() {
        let attribute = attribute.map_err(|error| {
            Error::InvalidFormat(format!("invalid meta-field attribute: {error}"))
        })?;
        let raw = attribute.key.as_ref();
        if raw == b"xmlns" || raw.starts_with(b"xmlns:") {
            continue;
        }
        let (namespace, local) = reader.resolver().resolve_attribute(attribute.key);
        let namespace = resolved_namespace(&namespace)?;
        let local = utf8(local.as_ref(), "meta-field attribute name")?;
        let value = attribute
            .decoded_and_normalized_value(XmlVersion::Explicit1_0, reader.decoder())
            .map_err(|error| {
                Error::InvalidFormat(format!("invalid meta-field attribute: {error}"))
            })?
            .into_owned();
        match (namespace.as_deref(), local.as_str()) {
            (Some(XML_NAMESPACE), "id") => xml_id = Some(value),
            (Some(STYLE_NAMESPACE), "data-style-name") => data_style_name = Some(value),
            _ => {
                return Err(Error::InvalidFormat(format!(
                    "unexpected text:meta-field attribute {}:{local}",
                    namespace.as_deref().unwrap_or("unqualified")
                )));
            },
        }
    }
    let xml_id = xml_id
        .ok_or_else(|| Error::InvalidFormat("text:meta-field requires xml:id".to_string()))?;
    validate_xml_id(&xml_id)?;
    Ok((xml_id, data_style_name))
}

fn parse_meta_node_attributes(
    reader: &NsReader<&[u8]>,
    source: &quick_xml::events::BytesStart<'_>,
) -> Result<Vec<MetaFieldAttribute>> {
    let mut attributes = Vec::new();
    for attribute in source.attributes() {
        let attribute = attribute.map_err(|error| {
            Error::InvalidFormat(format!("invalid meta-field child attribute: {error}"))
        })?;
        let raw = attribute.key.as_ref();
        if raw == b"xmlns" || raw.starts_with(b"xmlns:") {
            continue;
        }
        if attributes.len() >= MAX_META_FIELD_ATTRIBUTES {
            return Err(Error::InvalidFormat(format!(
                "meta-field child exceeds {MAX_META_FIELD_ATTRIBUTES} attributes"
            )));
        }
        let (namespace, local) = reader.resolver().resolve_attribute(attribute.key);
        let namespace_uri = resolved_namespace(&namespace)?.ok_or_else(|| {
            Error::InvalidFormat("unqualified meta-field child attribute".to_string())
        })?;
        if !is_allowed_meta_namespace(&namespace_uri) {
            return Err(Error::InvalidFormat(format!(
                "foreign meta-field attribute namespace '{namespace_uri}'"
            )));
        }
        let decoded = attribute
            .decoded_and_normalized_value(XmlVersion::Explicit1_0, reader.decoder())
            .map_err(|error| {
                Error::InvalidFormat(format!("invalid meta-field attribute: {error}"))
            })?;
        try_push(
            &mut attributes,
            MetaFieldAttribute {
                namespace_uri,
                local_name: utf8(local.as_ref(), "meta-field attribute name")?,
                value: try_copy_string(&decoded, "ODT meta-field attribute value")?,
            },
            "ODT meta-field attribute projection",
        )?;
    }
    Ok(attributes)
}

pub(in crate::elements::field) fn parse_database_fields(xml: &str) -> Result<Vec<DatabaseField>> {
    if xml.len() > MAX_META_FIELD_XML_BYTES {
        return Err(Error::InvalidFormat(
            "database field XML exceeds 64 MiB".to_string(),
        ));
    }
    let mut reader = NsReader::from_str(xml);
    reader.config_mut().check_end_names = true;
    let mut buffer = Vec::new();
    let mut depth = 0usize;
    let mut active: Option<ActiveDatabaseField> = None;
    let mut fields = Vec::new();
    let mut aggregate = 0usize;
    let mut stack: Vec<(Option<String>, String)> = Vec::new();

    loop {
        let (namespace, event) = reader
            .read_resolved_event_into(&mut buffer)
            .map_err(|error| {
                Error::InvalidFormat(format!("invalid database field XML: {error}"))
            })?;
        let namespace_uri = resolved_namespace(&namespace)?;
        match event {
            Event::Start(ref element) => {
                let local = utf8(element.local_name().as_ref(), "database field element")?;
                if let Some(field) = active.as_mut() {
                    if namespace_uri.as_deref() != Some(FORM_NAMESPACE)
                        || local != "connection-resource"
                        || depth != field.depth
                        || field.connection_depth.is_some()
                        || field.field.source.connection_resource.is_some()
                        || !field.field.display_text.is_empty()
                    {
                        return Err(Error::InvalidFormat(
                            "database fields may contain only one form:connection-resource"
                                .to_string(),
                        ));
                    }
                    field.field.source.connection_resource =
                        Some(parse_connection_resource(&reader, element, &mut aggregate)?);
                    field.connection_depth = Some(depth + 1);
                } else if namespace_uri.as_deref() == Some(TEXT_DATABASE_NAMESPACE)
                    && let Some(kind) = database_field_kind(&local)
                {
                    validate_database_parent(stack.last())?;
                    if fields.len() >= MAX_FIELDS {
                        return Err(Error::InvalidFormat(format!(
                            "document exceeds {MAX_FIELDS} database fields"
                        )));
                    }
                    active = Some(ActiveDatabaseField {
                        depth: depth + 1,
                        field: parse_database_field(&reader, element, kind, &mut aggregate)?,
                        connection_depth: None,
                    });
                }
                depth = checked_field_depth(depth)?;
                try_push(
                    &mut stack,
                    (namespace_uri, local),
                    "ODT database-field XML stack",
                )?;
            },
            Event::Empty(ref element) => {
                let local = utf8(element.local_name().as_ref(), "database field element")?;
                if let Some(field) = active.as_mut() {
                    if namespace_uri.as_deref() != Some(FORM_NAMESPACE)
                        || local != "connection-resource"
                        || depth != field.depth
                        || field.field.source.connection_resource.is_some()
                        || !field.field.display_text.is_empty()
                    {
                        return Err(Error::InvalidFormat(
                            "database fields may contain only one form:connection-resource"
                                .to_string(),
                        ));
                    }
                    field.field.source.connection_resource =
                        Some(parse_connection_resource(&reader, element, &mut aggregate)?);
                } else if namespace_uri.as_deref() == Some(TEXT_DATABASE_NAMESPACE)
                    && let Some(kind) = database_field_kind(&local)
                {
                    validate_database_parent(stack.last())?;
                    if fields.len() >= MAX_FIELDS {
                        return Err(Error::InvalidFormat(format!(
                            "document exceeds {MAX_FIELDS} database fields"
                        )));
                    }
                    let field = parse_database_field(&reader, element, kind, &mut aggregate)?;
                    try_push(
                        &mut fields,
                        validate_database_field(field)?,
                        "ODT database-field projection",
                    )?;
                }
            },
            Event::End(_) => {
                if let Some(field) = active.as_mut()
                    && field
                        .connection_depth
                        .is_some_and(|connection_depth| connection_depth == depth)
                {
                    field.connection_depth = None;
                }
                if active.as_ref().is_some_and(|field| field.depth == depth) {
                    let field = active
                        .take()
                        .ok_or_else(|| {
                            Error::InvalidFormat("missing completed database field".to_string())
                        })?
                        .field;
                    try_push(
                        &mut fields,
                        validate_database_field(field)?,
                        "ODT database-field projection",
                    )?;
                }
                stack.pop().ok_or_else(|| {
                    Error::InvalidFormat("database field XML stack underflow".to_string())
                })?;
                depth = depth.checked_sub(1).ok_or_else(|| {
                    Error::InvalidFormat("database field XML depth underflow".to_string())
                })?;
            },
            Event::Text(ref text) if active.is_some() => {
                let value = text.decode().map_err(|error| {
                    Error::InvalidFormat(format!("invalid database field text: {error}"))
                })?;
                append_database_text(
                    active.as_mut().ok_or_else(|| {
                        Error::InvalidFormat("missing active database field".to_string())
                    })?,
                    &value,
                    &mut aggregate,
                )?;
            },
            Event::CData(ref text) if active.is_some() => {
                let value = text.decode().map_err(|error| {
                    Error::InvalidFormat(format!("invalid database field CDATA: {error}"))
                })?;
                append_database_text(
                    active.as_mut().ok_or_else(|| {
                        Error::InvalidFormat("missing active database field".to_string())
                    })?,
                    &value,
                    &mut aggregate,
                )?;
            },
            Event::GeneralRef(ref reference) if active.is_some() => {
                let name = std::str::from_utf8(reference.as_ref()).map_err(|_error| {
                    Error::InvalidFormat("invalid database field entity reference".to_string())
                })?;
                let value = resolve_database_reference(name)?;
                append_database_text(
                    active.as_mut().ok_or_else(|| {
                        Error::InvalidFormat("missing active database field".to_string())
                    })?,
                    &value,
                    &mut aggregate,
                )?;
            },
            Event::DocType(_) | Event::PI(_) => {
                return Err(Error::InvalidFormat(
                    "DTDs and processing instructions are prohibited in database field XML"
                        .to_string(),
                ));
            },
            Event::Eof => break,
            _ => {},
        }
        buffer.clear();
    }
    if depth != 0 || active.is_some() || !stack.is_empty() {
        return Err(Error::InvalidFormat(
            "incomplete database field XML structure".to_string(),
        ));
    }
    Ok(fields)
}

pub(in crate::elements::field) fn parse_drop_down_fields(
    xml: &str,
) -> Result<Vec<DynamicTextField>> {
    if xml.len() > MAX_META_FIELD_XML_BYTES {
        return Err(Error::InvalidFormat(
            "drop-down field XML exceeds 64 MiB".to_string(),
        ));
    }
    let mut reader = NsReader::from_str(xml);
    reader.config_mut().check_end_names = true;
    reader.config_mut().trim_text(false);
    let mut buffer = Vec::new();
    let mut depth = 0usize;
    let mut active: Option<ActiveDropDownField> = None;
    let mut fields = Vec::new();
    let mut stack: Vec<(Option<String>, String)> = Vec::new();

    loop {
        let (namespace, event) = reader
            .read_resolved_event_into(&mut buffer)
            .map_err(|error| {
                Error::InvalidFormat(format!("invalid drop-down field XML: {error}"))
            })?;
        let namespace_uri = resolved_namespace(&namespace)?;
        match event {
            Event::Start(ref element) => {
                let local = utf8(element.local_name().as_ref(), "drop-down field element")?;
                if let Some(field) = active.as_mut() {
                    begin_drop_down_label(
                        &reader,
                        element,
                        namespace_uri.as_deref(),
                        &local,
                        depth,
                        field,
                    )?;
                } else if namespace_uri.as_deref() == Some(TEXT_DATABASE_NAMESPACE)
                    && local == "drop-down"
                {
                    validate_drop_down_parent(stack.last())?;
                    if fields.len() >= MAX_FIELDS {
                        return Err(Error::InvalidFormat(format!(
                            "document exceeds {MAX_FIELDS} drop-down fields"
                        )));
                    }
                    let mut field = parse_drop_down_field(&reader, element)?;
                    field.depth = depth.checked_add(1).ok_or_else(|| {
                        Error::InvalidFormat("drop-down field depth overflow".to_string())
                    })?;
                    active = Some(field);
                }
                depth = checked_field_depth(depth)?;
                try_push(
                    &mut stack,
                    (namespace_uri, local),
                    "ODT drop-down field XML stack",
                )?;
            },
            Event::Empty(ref element) => {
                let local = utf8(element.local_name().as_ref(), "drop-down field element")?;
                if let Some(field) = active.as_mut() {
                    push_drop_down_label(
                        &reader,
                        element,
                        namespace_uri.as_deref(),
                        &local,
                        depth,
                        field,
                    )?;
                } else if namespace_uri.as_deref() == Some(TEXT_DATABASE_NAMESPACE)
                    && local == "drop-down"
                {
                    validate_drop_down_parent(stack.last())?;
                    if fields.len() >= MAX_FIELDS {
                        return Err(Error::InvalidFormat(format!(
                            "document exceeds {MAX_FIELDS} drop-down fields"
                        )));
                    }
                    let field = finish_drop_down_field(parse_drop_down_field(&reader, element)?)?;
                    try_push(&mut fields, field, "ODT drop-down field projection")?;
                }
            },
            Event::End(_) => {
                if let Some(field) = active.as_mut() {
                    if field.label_depth == Some(depth) {
                        field.label_depth = None;
                    } else if field.depth == depth {
                        let field = active.take().ok_or_else(|| {
                            Error::InvalidFormat("missing completed drop-down field".to_string())
                        })?;
                        let field = finish_drop_down_field(field)?;
                        try_push(&mut fields, field, "ODT drop-down field projection")?;
                    }
                }
                stack.pop().ok_or_else(|| {
                    Error::InvalidFormat("drop-down field XML stack underflow".to_string())
                })?;
                depth = depth.checked_sub(1).ok_or_else(|| {
                    Error::InvalidFormat("drop-down field XML depth underflow".to_string())
                })?;
            },
            Event::Text(ref text) if active.is_some() => {
                let value = text.xml_content(XmlVersion::Explicit1_0).map_err(|error| {
                    Error::InvalidFormat(format!("invalid drop-down field text: {error}"))
                })?;
                append_drop_down_text(
                    active.as_mut().ok_or_else(|| {
                        Error::InvalidFormat("missing active drop-down field".to_string())
                    })?,
                    depth,
                    &value,
                )?;
            },
            Event::CData(ref text) if active.is_some() => {
                let value = text.xml_content(XmlVersion::Explicit1_0).map_err(|error| {
                    Error::InvalidFormat(format!("invalid drop-down field CDATA: {error}"))
                })?;
                append_drop_down_text(
                    active.as_mut().ok_or_else(|| {
                        Error::InvalidFormat("missing active drop-down field".to_string())
                    })?,
                    depth,
                    &value,
                )?;
            },
            Event::GeneralRef(ref reference) if active.is_some() => {
                let value = decode_reference(reference, "drop-down field")?;
                append_drop_down_text(
                    active.as_mut().ok_or_else(|| {
                        Error::InvalidFormat("missing active drop-down field".to_string())
                    })?,
                    depth,
                    &value,
                )?;
            },
            Event::DocType(_) => {
                return Err(Error::InvalidFormat(
                    "DOCTYPE is not permitted in ODF drop-down field XML".to_string(),
                ));
            },
            Event::PI(_) if active.is_some() => {
                return Err(Error::InvalidFormat(
                    "processing instructions are not permitted in text:drop-down".to_string(),
                ));
            },
            Event::Eof => break,
            _ => {},
        }
        buffer.clear();
    }
    if depth != 0 || active.is_some() || !stack.is_empty() {
        return Err(Error::InvalidFormat(
            "incomplete drop-down field XML structure".to_string(),
        ));
    }
    Ok(fields)
}

fn parse_drop_down_field(
    reader: &NsReader<&[u8]>,
    element: &quick_xml::events::BytesStart<'_>,
) -> Result<ActiveDropDownField> {
    let mut aggregate = 0usize;
    let attributes = drop_down_attributes(reader, element, &mut aggregate)?;
    reject_drop_down_attributes(&attributes, &[(TEXT_DATABASE_NAMESPACE, "name")])?;
    let name = required_drop_down_attribute(&attributes, TEXT_DATABASE_NAMESPACE, "name")?;
    Ok(ActiveDropDownField {
        depth: 0,
        label_depth: None,
        display_started: false,
        aggregate,
        name,
        labels: Vec::new(),
        display_text: String::new(),
    })
}

fn begin_drop_down_label(
    reader: &NsReader<&[u8]>,
    element: &quick_xml::events::BytesStart<'_>,
    namespace: Option<&str>,
    local: &str,
    depth: usize,
    field: &mut ActiveDropDownField,
) -> Result<()> {
    push_drop_down_label(reader, element, namespace, local, depth, field)?;
    field.label_depth = Some(
        depth
            .checked_add(1)
            .ok_or_else(|| Error::InvalidFormat("drop-down field depth overflow".to_string()))?,
    );
    Ok(())
}

fn push_drop_down_label(
    reader: &NsReader<&[u8]>,
    element: &quick_xml::events::BytesStart<'_>,
    namespace: Option<&str>,
    local: &str,
    depth: usize,
    field: &mut ActiveDropDownField,
) -> Result<()> {
    if namespace != Some(TEXT_DATABASE_NAMESPACE)
        || local != "label"
        || field.depth != depth
        || field.label_depth.is_some()
        || field.display_started
    {
        return Err(Error::InvalidFormat(
            "text:drop-down permits only leading empty text:label children".to_string(),
        ));
    }
    if field.labels.len() >= MAX_DROP_DOWN_LABELS {
        return Err(Error::InvalidFormat(format!(
            "text:drop-down exceeds {MAX_DROP_DOWN_LABELS} labels"
        )));
    }
    let label = parse_drop_down_label(reader, element, &mut field.aggregate)?;
    try_push(&mut field.labels, label, "ODT drop-down label projection")?;
    Ok(())
}

fn parse_drop_down_label(
    reader: &NsReader<&[u8]>,
    element: &quick_xml::events::BytesStart<'_>,
    aggregate: &mut usize,
) -> Result<DropDownLabel> {
    let attributes = drop_down_attributes(reader, element, aggregate)?;
    reject_drop_down_attributes(
        &attributes,
        &[
            (TEXT_DATABASE_NAMESPACE, "value"),
            (TEXT_DATABASE_NAMESPACE, "current-selected"),
        ],
    )?;
    Ok(DropDownLabel {
        value: drop_down_attribute(&attributes, TEXT_DATABASE_NAMESPACE, "value")
            .map(str::to_string),
        current_selected: drop_down_attribute(
            &attributes,
            TEXT_DATABASE_NAMESPACE,
            "current-selected",
        )
        .map(parse_drop_down_boolean)
        .transpose()?,
    })
}

fn append_drop_down_text(field: &mut ActiveDropDownField, depth: usize, value: &str) -> Result<()> {
    if field.label_depth.is_some() || field.depth != depth {
        return Err(Error::InvalidFormat(
            "text:label must be empty in text:drop-down".to_string(),
        ));
    }
    field.display_started = true;
    validate_dynamic_value(
        "drop-down display text",
        Some(value),
        false,
        &mut field.aggregate,
    )?;
    field.display_text.push_str(value);
    Ok(())
}

fn finish_drop_down_field(field: ActiveDropDownField) -> Result<DynamicTextField> {
    if field.label_depth.is_some() {
        return Err(Error::InvalidFormat(
            "unterminated text:label in text:drop-down".to_string(),
        ));
    }
    let field = DynamicTextField::DropDown {
        name: field.name,
        labels: field.labels,
        display_text: field.display_text,
    };
    field.validate()?;
    Ok(field)
}

fn parse_database_field(
    reader: &NsReader<&[u8]>,
    element: &quick_xml::events::BytesStart<'_>,
    kind: DatabaseFieldKind,
    aggregate: &mut usize,
) -> Result<DatabaseField> {
    let attributes = database_attributes(reader, element, aggregate)?;
    let allowed = match kind {
        DatabaseFieldKind::Display => &[
            (TEXT_DATABASE_NAMESPACE, "database-name"),
            (TEXT_DATABASE_NAMESPACE, "table-name"),
            (TEXT_DATABASE_NAMESPACE, "table-type"),
            (TEXT_DATABASE_NAMESPACE, "column-name"),
            (STYLE_NAMESPACE, "data-style-name"),
        ][..],
        DatabaseFieldKind::Next => &[
            (TEXT_DATABASE_NAMESPACE, "database-name"),
            (TEXT_DATABASE_NAMESPACE, "table-name"),
            (TEXT_DATABASE_NAMESPACE, "table-type"),
            (TEXT_DATABASE_NAMESPACE, "condition"),
        ][..],
        DatabaseFieldKind::RowSelect => &[
            (TEXT_DATABASE_NAMESPACE, "database-name"),
            (TEXT_DATABASE_NAMESPACE, "table-name"),
            (TEXT_DATABASE_NAMESPACE, "table-type"),
            (TEXT_DATABASE_NAMESPACE, "condition"),
            (TEXT_DATABASE_NAMESPACE, "row-number"),
        ][..],
        DatabaseFieldKind::RowNumber => &[
            (TEXT_DATABASE_NAMESPACE, "database-name"),
            (TEXT_DATABASE_NAMESPACE, "table-name"),
            (TEXT_DATABASE_NAMESPACE, "table-type"),
            (TEXT_DATABASE_NAMESPACE, "value"),
            (STYLE_NAMESPACE, "num-format"),
            (STYLE_NAMESPACE, "num-letter-sync"),
        ][..],
        DatabaseFieldKind::Name => &[
            (TEXT_DATABASE_NAMESPACE, "database-name"),
            (TEXT_DATABASE_NAMESPACE, "table-name"),
            (TEXT_DATABASE_NAMESPACE, "table-type"),
        ][..],
    };
    reject_database_attributes(&attributes, allowed)?;
    let table_name =
        required_database_attribute(&attributes, TEXT_DATABASE_NAMESPACE, "table-name")?;
    let table_type = database_attribute(&attributes, TEXT_DATABASE_NAMESPACE, "table-type")
        .map(DatabaseTableType::parse)
        .transpose()?;
    let row_number = database_attribute(&attributes, TEXT_DATABASE_NAMESPACE, "row-number")
        .map(NonNegativeInteger::new)
        .transpose()?;
    let value = database_attribute(&attributes, TEXT_DATABASE_NAMESPACE, "value")
        .map(NonNegativeInteger::new)
        .transpose()?;
    let number_letter_sync = database_attribute(&attributes, STYLE_NAMESPACE, "num-letter-sync")
        .map(parse_database_bool)
        .transpose()?;
    Ok(DatabaseField {
        kind,
        source: DatabaseSource {
            database_name: database_attribute(
                &attributes,
                TEXT_DATABASE_NAMESPACE,
                "database-name",
            )
            .map(str::to_string),
            table_name,
            table_type,
            connection_resource: None,
        },
        column_name: database_attribute(&attributes, TEXT_DATABASE_NAMESPACE, "column-name")
            .map(str::to_string),
        condition: database_attribute(&attributes, TEXT_DATABASE_NAMESPACE, "condition")
            .map(str::to_string),
        row_number,
        value,
        data_style_name: database_attribute(&attributes, STYLE_NAMESPACE, "data-style-name")
            .map(str::to_string),
        number_format: database_attribute(&attributes, STYLE_NAMESPACE, "num-format")
            .map(crate::line_numbering::Format::parse)
            .transpose()?,
        number_letter_sync,
        display_text: String::new(),
    })
}

fn parse_connection_resource(
    reader: &NsReader<&[u8]>,
    element: &quick_xml::events::BytesStart<'_>,
    aggregate: &mut usize,
) -> Result<DatabaseConnectionResource> {
    let attributes = database_attributes(reader, element, aggregate)?;
    reject_database_attributes(&attributes, &[(XLINK_NAMESPACE, "href")])?;
    let href = required_database_attribute(&attributes, XLINK_NAMESPACE, "href")?;
    Ok(DatabaseConnectionResource {
        href,
        simple_link: true,
    })
}

fn drop_down_attributes(
    reader: &NsReader<&[u8]>,
    element: &quick_xml::events::BytesStart<'_>,
    aggregate: &mut usize,
) -> Result<DatabaseAttributes> {
    let mut attributes = HashMap::new();
    for attribute in element.attributes().with_checks(true) {
        let attribute = attribute.map_err(|error| {
            Error::InvalidFormat(format!("invalid drop-down field attribute: {error}"))
        })?;
        let raw = attribute.key.as_ref();
        if raw == b"xmlns" || raw.starts_with(b"xmlns:") {
            continue;
        }
        let (namespace, local) = reader.resolver().resolve_attribute(attribute.key);
        let namespace = resolved_namespace(&namespace)?.unwrap_or_default();
        let local = utf8(local.as_ref(), "drop-down field attribute")?;
        let value = attribute
            .decoded_and_normalized_value(XmlVersion::Explicit1_0, reader.decoder())
            .map_err(|error| {
                Error::InvalidFormat(format!("invalid drop-down field attribute value: {error}"))
            })?
            .into_owned();
        validate_dynamic_value("drop-down field attribute", Some(&value), false, aggregate)?;
        if attributes.insert((namespace, local), value).is_some() {
            return Err(Error::InvalidFormat(
                "duplicate expanded drop-down field attribute".to_string(),
            ));
        }
    }
    Ok(attributes)
}

fn drop_down_attribute<'a>(
    attributes: &'a DatabaseAttributes,
    namespace: &str,
    local: &str,
) -> Option<&'a str> {
    attributes
        .get(&(namespace.to_string(), local.to_string()))
        .map(String::as_str)
}

fn required_drop_down_attribute(
    attributes: &DatabaseAttributes,
    namespace: &str,
    local: &str,
) -> Result<String> {
    drop_down_attribute(attributes, namespace, local)
        .map(str::to_string)
        .ok_or_else(|| Error::InvalidFormat(format!("text:drop-down requires text:{local}")))
}

fn database_attributes(
    reader: &NsReader<&[u8]>,
    element: &quick_xml::events::BytesStart<'_>,
    aggregate: &mut usize,
) -> Result<DatabaseAttributes> {
    let mut attributes = HashMap::new();
    for attribute in element.attributes().with_checks(true) {
        let attribute = attribute.map_err(|error| {
            Error::InvalidFormat(format!("invalid database field attribute: {error}"))
        })?;
        let raw = attribute.key.as_ref();
        if raw == b"xmlns" || raw.starts_with(b"xmlns:") {
            continue;
        }
        let (namespace, local) = reader.resolver().resolve_attribute(attribute.key);
        let namespace = resolved_namespace(&namespace)?.unwrap_or_default();
        let local = utf8(local.as_ref(), "database field attribute")?;
        let value = attribute
            .decoded_and_normalized_value(XmlVersion::Explicit1_0, reader.decoder())
            .map_err(|error| {
                Error::InvalidFormat(format!("invalid database field attribute value: {error}"))
            })?
            .into_owned();
        append_database_size(aggregate, value.len())?;
        if attributes.insert((namespace, local), value).is_some() {
            return Err(Error::InvalidFormat(
                "duplicate expanded database field attribute".to_string(),
            ));
        }
    }
    Ok(attributes)
}

fn append_database_text(
    active: &mut ActiveDatabaseField,
    value: &str,
    aggregate: &mut usize,
) -> Result<()> {
    if active.connection_depth.is_some() {
        if value.is_empty() {
            return Ok(());
        }
        return Err(Error::InvalidFormat(
            "form:connection-resource must be empty".to_string(),
        ));
    }
    if active.field.display_text.len().saturating_add(value.len()) > MAX_DATABASE_VALUE {
        return Err(Error::InvalidFormat(
            "ODF database field display text exceeds the supported limit".to_string(),
        ));
    }
    append_database_size(aggregate, value.len())?;
    active.field.display_text.push_str(value);
    Ok(())
}

fn database_field_kind(local: &str) -> Option<DatabaseFieldKind> {
    match local {
        "database-display" => Some(DatabaseFieldKind::Display),
        "database-next" => Some(DatabaseFieldKind::Next),
        "database-row-select" => Some(DatabaseFieldKind::RowSelect),
        "database-row-number" => Some(DatabaseFieldKind::RowNumber),
        "database-name" => Some(DatabaseFieldKind::Name),
        _ => None,
    }
}

fn database_attribute<'a>(
    attributes: &'a DatabaseAttributes,
    namespace: &str,
    local: &str,
) -> Option<&'a str> {
    attributes
        .get(&(namespace.to_string(), local.to_string()))
        .map(String::as_str)
}

fn required_database_attribute(
    attributes: &DatabaseAttributes,
    namespace: &str,
    local: &str,
) -> Result<String> {
    database_attribute(attributes, namespace, local)
        .map(str::to_string)
        .ok_or_else(|| Error::InvalidFormat(format!("database field requires {local}")))
}

fn parse_database_bool(value: &str) -> Result<bool> {
    match value {
        "true" | "1" => Ok(true),
        "false" | "0" => Ok(false),
        _ => Err(Error::InvalidFormat(format!(
            "invalid database field boolean '{value}'"
        ))),
    }
}

fn resolved_namespace(namespace: &quick_xml::name::ResolveResult<'_>) -> Result<Option<String>> {
    namespace_str(namespace)?
        .map(|value| try_copy_string(value, "ODT field wire string"))
        .transpose()
}

fn namespace_str<'a>(namespace: &quick_xml::name::ResolveResult<'a>) -> Result<Option<&'a str>> {
    match namespace {
        quick_xml::name::ResolveResult::Bound(quick_xml::name::Namespace(value)) => {
            Ok(Some(utf8_str(value, "namespace URI")?))
        },
        quick_xml::name::ResolveResult::Unbound => Ok(None),
        quick_xml::name::ResolveResult::Unknown(prefix) => Err(Error::InvalidFormat(format!(
            "unbound namespace prefix '{}'",
            String::from_utf8_lossy(prefix)
        ))),
    }
}

fn utf8(value: &[u8], description: &str) -> Result<String> {
    try_copy_string(utf8_str(value, description)?, "ODT field wire string")
}

fn utf8_str<'a>(value: &'a [u8], description: &str) -> Result<&'a str> {
    std::str::from_utf8(value)
        .map_err(|_error| Error::InvalidFormat(format!("invalid UTF-8 {description}")))
}

fn resolve_database_reference(name: &str) -> Result<String> {
    if let Some(value) = quick_xml::escape::resolve_xml_entity(name) {
        return Ok(value.to_string());
    }
    let codepoint =
        if let Some(value) = name.strip_prefix("#x").or_else(|| name.strip_prefix("#X")) {
            u32::from_str_radix(value, 16)
        } else if let Some(value) = name.strip_prefix('#') {
            value.parse::<u32>()
        } else {
            return Err(Error::InvalidFormat(
                "undeclared entity in database field".to_string(),
            ));
        }
        .map_err(|_error| {
            Error::InvalidFormat("invalid database field character reference".to_string())
        })?;
    char::from_u32(codepoint)
        .filter(|value| {
            matches!(*value, '\u{9}' | '\u{a}' | '\u{d}')
                || matches!(*value as u32, 0x20..=0xd7ff | 0xe000..=0xfffd | 0x10000..=0x10ffff)
        })
        .map(|value| value.to_string())
        .ok_or_else(|| Error::InvalidFormat("invalid XML character reference".to_string()))
}

#[cfg(test)]
mod note_body_tests {
    use super::*;

    #[test]
    fn note_body_requires_an_immediate_text_note_parent() {
        let xml = format!(
            r#"<root xmlns:t="{TEXT_DATABASE_NAMESPACE}" xmlns:f="urn:foreign">
            <f:note><t:note-body/></f:note>
            <t:note><t:section><t:note-body/></t:section>
                <t:note-body><t:p>First</t:p></t:note-body>
            </t:note>
            <t:note><t:note-body/></t:note>
            </root>"#
        );
        let bodies = parse_note_body_contents(&xml).unwrap();
        assert_eq!(bodies.len(), 2);
        assert_eq!(bodies[0].display_text(), "First");
        assert!(bodies[1].display_text().is_empty());
    }
}
