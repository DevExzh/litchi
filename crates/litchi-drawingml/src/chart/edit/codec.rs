//! Bounded XML ranges used by the chart editor.
//!
//! This is intentionally a byte-range editor rather than a second chart
//! serializer. Changed records are rebuilt only at the selected semantic
//! leaf/container; every other byte, including unknown extensions, prefixes,
//! attribute order, whitespace, and cached values, remains untouched.

pub(crate) mod axis;
mod chartex;
pub(super) mod layout;
mod order;
mod paint;
pub(super) mod plot;
pub(super) mod reference;
pub(crate) mod series;
use super::model::DataLabelFlag;
use super::validation;
use crate::chart::data::TitleText;
use crate::chart::reader;
use crate::chart::types::{AxisPosition, DisplayBlanks, LegendPosition};
use crate::{Error, Result};
use litchi_core::xml::ReaderOrigin;
use litchi_core::xml::{escape_xml, unescape_xml};
use order::Update;
use quick_xml::events::Event;
use quick_xml::reader::Reader;
use std::io::Cursor;
use std::ops::Range;

const CHART_TRANSITIONAL: &[u8] = b"http://schemas.openxmlformats.org/drawingml/2006/chart";
const CHART_STRICT: &[u8] = b"http://purl.oclc.org/ooxml/drawingml/chart";
const DRAWING_TRANSITIONAL: &[u8] = b"http://schemas.openxmlformats.org/drawingml/2006/main";
const DRAWING_STRICT: &[u8] = b"http://purl.oclc.org/ooxml/drawingml/main";

#[derive(Debug, Clone, Copy, PartialEq, Eq)]
enum NamespaceKind {
    Chart,
    Drawing,
}

#[derive(Debug, Clone)]
struct Attribute {
    name_start: usize,
    name: Vec<u8>,
    value: Vec<u8>,
    value_range: Range<usize>,
}

#[derive(Debug, Clone)]
struct Node {
    qname: Vec<u8>,
    local: Vec<u8>,
    start: usize,
    open_end: usize,
    close_start: Option<usize>,
    end: usize,
    parent: Option<usize>,
}

impl Node {
    fn is_empty(&self) -> bool {
        self.close_start.is_none()
    }
}

#[derive(Debug, Clone)]
pub(crate) struct Document {
    nodes: Vec<Node>,
    count: usize,
    root: usize,
    extended: bool,
    namespaces: Vec<(Vec<u8>, Vec<u8>)>,
}

impl Document {
    pub(crate) fn parse(xml: &[u8]) -> Result<Self> {
        Self::index(xml, false)
    }

    // Keep counting all XML nodes and checking nesting, but do not allocate
    // offsets or copy names for series caches when only axes can be edited.
    fn index(xml: &[u8], axes_only: bool) -> Result<Self> {
        if xml.len() > validation::MAX_XML_BYTES {
            return Err(validation::limit(
                crate::LimitKind::XmlBytes,
                xml.len(),
                validation::MAX_XML_BYTES,
            ));
        }

        let mut reader = Reader::from_reader(xml);
        let origin = ReaderOrigin::of(xml);
        reader.config_mut().trim_text(false);
        let mut stack = Vec::new();
        let mut nodes = Vec::new();
        let mut count = 0;
        let mut skipped = 0;

        loop {
            let event = reader
                .read_event()
                .map_err(|error| Error::Xml(error.to_string()))?;
            let end = origin
                .offset(reader.buffer_position())
                .ok_or_else(|| Error::Invalid("chart XML position exceeds usize".into()))?;
            if matches!(event, Event::Start(_) | Event::Empty(_)) {
                count += 1;
                if count > validation::MAX_XML_NODES {
                    return Err(validation::limit(
                        crate::LimitKind::XmlNodes,
                        count,
                        validation::MAX_XML_NODES,
                    ));
                }
            }
            match event {
                Event::Start(element) => {
                    if stack.len() + skipped >= validation::MAX_XML_DEPTH {
                        return Err(validation::limit(
                            crate::LimitKind::XmlDepth,
                            stack.len() + skipped + 1,
                            validation::MAX_XML_DEPTH,
                        ));
                    }
                    if skipped > 0
                        || (axes_only
                            && stack.len() >= 4
                            && element.local_name().as_ref() == b"ser")
                    {
                        skipped += 1;
                        continue;
                    }
                    let start = tag_start(xml, end)?;
                    let index = nodes.len();
                    nodes.push(Node {
                        qname: element.name().as_ref().to_vec(),
                        local: element.local_name().as_ref().to_vec(),
                        start,
                        open_end: end,
                        close_start: None,
                        end: 0,
                        parent: stack.last().copied(),
                    });
                    stack.push(index);
                },
                Event::Empty(_) if skipped > 0 => {},
                Event::End(_) if skipped > 0 => skipped -= 1,
                Event::Empty(element) => {
                    let start = tag_start(xml, end)?;
                    nodes.push(Node {
                        qname: element.name().as_ref().to_vec(),
                        local: element.local_name().as_ref().to_vec(),
                        start,
                        open_end: end,
                        close_start: None,
                        end,
                        parent: stack.last().copied(),
                    });
                },
                Event::End(element) => {
                    let Some(index) = stack.pop() else {
                        return Err(Error::Invalid(
                            "chart editor XML has an unmatched closing element".into(),
                        ));
                    };
                    if nodes[index].local != element.local_name().as_ref() {
                        return Err(Error::Invalid(
                            "chart editor XML closing element does not match its opener".into(),
                        ));
                    }
                    nodes[index].close_start = Some(tag_start(xml, end)?);
                    nodes[index].end = end;
                },
                Event::DocType(_) => {
                    return Err(Error::Invalid(
                        "chart editor XML cannot contain a document type".into(),
                    ));
                },
                Event::Eof => break,
                Event::Text(_)
                | Event::CData(_)
                | Event::Comment(_)
                | Event::Decl(_)
                | Event::PI(_)
                | Event::GeneralRef(_) => {},
            }
        }

        if !stack.is_empty() || skipped != 0 {
            return Err(Error::Invalid("chart editor XML is not closed".into()));
        }
        let roots: Vec<_> = nodes
            .iter()
            .enumerate()
            .filter(|(_, node)| node.parent.is_none())
            .map(|(index, _)| index)
            .collect();
        if roots.len() != 1 || nodes[roots[0]].local != b"chartSpace" {
            return Err(Error::Invalid(
                "chart editor XML must have one chartSpace root".into(),
            ));
        }
        let root = roots[0];
        let namespaces = parse_namespace_attributes(xml, &nodes[root])?;
        Ok(Self {
            extended: false,
            nodes,
            count,
            root,
            namespaces,
        })
    }

    pub(crate) fn root(&self) -> usize {
        self.root
    }

    fn node(&self, index: usize) -> &Node {
        &self.nodes[index]
    }

    fn children(&self, parent: usize, local: &[u8], kind: NamespaceKind) -> Vec<usize> {
        self.nodes
            .iter()
            .enumerate()
            .filter(|(_, node)| {
                node.parent == Some(parent)
                    && node.local == local
                    && self.matches_namespace(node, kind)
            })
            .map(|(index, _)| index)
            .collect()
    }

    fn child(&self, parent: usize, local: &[u8], kind: NamespaceKind) -> Result<Option<usize>> {
        let children = self.children(parent, local, kind);
        if children.len() > 1 {
            return Err(Error::Invalid(format!(
                "chart contains duplicate {} elements",
                String::from_utf8_lossy(local)
            )));
        }
        Ok(children.into_iter().next())
    }

    fn descendants(&self, parent: usize, local: &[u8], kind: NamespaceKind) -> Vec<usize> {
        self.nodes
            .iter()
            .enumerate()
            .filter(|(index, node)| {
                *index != parent
                    && node.local == local
                    && self.is_descendant(*index, parent)
                    && self.matches_namespace(node, kind)
            })
            .map(|(index, _)| index)
            .collect()
    }

    fn is_descendant(&self, mut child: usize, parent: usize) -> bool {
        while let Some(ancestor) = self.nodes[child].parent {
            if ancestor == parent {
                return true;
            }
            child = ancestor;
        }
        false
    }

    fn matches_namespace(&self, node: &Node, kind: NamespaceKind) -> bool {
        match kind {
            NamespaceKind::Chart if self.extended => {
                self.namespace_uri(&node.qname) == Some(crate::chart::chartex::NAMESPACE.as_bytes())
            },
            NamespaceKind::Chart => {
                self.namespace_uri(&node.qname) == Some(CHART_TRANSITIONAL)
                    || self.namespace_uri(&node.qname) == Some(CHART_STRICT)
            },
            NamespaceKind::Drawing => {
                self.namespace_uri(&node.qname) == Some(DRAWING_TRANSITIONAL)
                    || self.namespace_uri(&node.qname) == Some(DRAWING_STRICT)
            },
        }
    }

    fn namespace_uri(&self, qname: &[u8]) -> Option<&[u8]> {
        let prefix = qname
            .iter()
            .position(|byte| *byte == b':')
            .map(|position| &qname[..position])
            .unwrap_or_default();
        self.namespaces
            .iter()
            .find(|(name, _)| name.as_slice() == prefix)
            .map(|(_, value)| value.as_slice())
    }

    fn prefix(&self, index: usize) -> Vec<u8> {
        self.node(index)
            .qname
            .iter()
            .position(|byte| *byte == b':')
            .map(|position| self.node(index).qname[..position].to_vec())
            .unwrap_or_default()
    }

    fn namespace_prefix(&self, kind: NamespaceKind) -> Option<Vec<u8>> {
        self.namespaces
            .iter()
            .find(|(_, uri)| match kind {
                NamespaceKind::Chart => {
                    uri.as_slice() == CHART_TRANSITIONAL || uri.as_slice() == CHART_STRICT
                },
                NamespaceKind::Drawing => {
                    uri.as_slice() == DRAWING_TRANSITIONAL || uri.as_slice() == DRAWING_STRICT
                },
            })
            .map(|(prefix, _)| prefix.clone())
    }

    fn chart(&self) -> Result<usize> {
        self.child(self.root, b"chart", NamespaceKind::Chart)?
            .ok_or_else(|| Error::Invalid("chart XML has no chart element".into()))
    }

    fn plot_area(&self) -> Result<usize> {
        self.child(self.chart()?, b"plotArea", NamespaceKind::Chart)?
            .ok_or_else(|| Error::Invalid("chart XML has no plotArea element".into()))
    }

    fn series(&self, xml: &[u8], index: u32) -> Result<usize> {
        let plot_area = self.plot_area()?;
        let mut matches = Vec::new();
        for (candidate, node) in self.nodes.iter().enumerate() {
            if node.local != b"ser"
                || !self.matches_namespace(node, NamespaceKind::Chart)
                || !self.is_descendant(candidate, plot_area)
            {
                continue;
            }
            let Some(idx) = self.child(candidate, b"idx", NamespaceKind::Chart)? else {
                continue;
            };
            if self
                .attribute_from(xml, idx, b"val")?
                .and_then(|value| parse_u32(&value).ok())
                == Some(index)
            {
                matches.push(candidate);
            }
        }
        match matches.as_slice() {
            [] => Err(Error::Invalid(format!(
                "chart series index {index} was not found"
            ))),
            [series] => Ok(*series),
            _ => Err(Error::Invalid(format!(
                "chart contains duplicate series index {index}"
            ))),
        }
    }

    fn axis(&self, xml: &[u8], axis_id: u32) -> Result<usize> {
        let plot_area = self.plot_area()?;
        let mut matches = Vec::new();
        for (candidate, node) in self.nodes.iter().enumerate() {
            if !matches!(
                node.local.as_slice(),
                b"catAx" | b"dateAx" | b"serAx" | b"valAx"
            ) || !self.matches_namespace(node, NamespaceKind::Chart)
                || node.parent != Some(plot_area)
            {
                continue;
            }
            let Some(id) = self.child(candidate, b"axId", NamespaceKind::Chart)? else {
                continue;
            };
            if self.attribute_from(xml, id, b"val")?.and_then(|value| {
                std::str::from_utf8(&value)
                    .ok()
                    .and_then(crate::chart::axis::parse_axis_id)
            }) == Some(axis_id)
            {
                matches.push(candidate);
            }
        }
        match matches.as_slice() {
            [] => Err(Error::Invalid(format!(
                "chart axis ID {axis_id} was not found"
            ))),
            [axis] => Ok(*axis),
            _ => Err(Error::Invalid(format!(
                "chart contains duplicate axis ID {axis_id}"
            ))),
        }
    }

    fn attribute_from(&self, xml: &[u8], index: usize, name: &[u8]) -> Result<Option<Vec<u8>>> {
        let node = self.node(index);
        Ok(
            parse_attributes_with_base(&xml[node.start..node.open_end], node.start)?
                .into_iter()
                .find(|attribute| attribute.name == name)
                .map(|attribute| decode_attribute(&attribute.value)),
        )
    }

    fn find_attribute(&self, xml: &[u8], index: usize, name: &[u8]) -> Result<Option<Attribute>> {
        let node = self.node(index);
        Ok(
            parse_attributes_with_base(&xml[node.start..node.open_end], node.start)?
                .into_iter()
                .find(|attribute| attribute.name == name),
        )
    }
}

pub(crate) fn read(xml: &[u8]) -> Result<crate::chart::Chart> {
    Document::parse(xml)?;
    reader::read(Cursor::new(xml), &crate::chart::Limits::DEFAULT)
}

pub(crate) fn set_style(xml: &[u8], style: Option<u32>) -> Result<Vec<u8>> {
    validation::validate_style(style)?;
    let document = Document::parse(xml)?;
    let node = document.child(document.root(), b"style", NamespaceKind::Chart)?;
    if node.is_none()
        && let Some(updated) = paint::alternate_style(xml, &document, style)?
    {
        return Ok(updated);
    }
    match (node, style) {
        (Some(node), Some(style)) => {
            replace_attribute_if_changed(xml, &document, node, b"val", &style.to_string())
        },
        (Some(node), None) => remove_node(xml, &document, node),
        (None, Some(style)) => {
            let prefix = document.prefix(document.root());
            let fragment = element(&prefix, "style", &format!(r#" val="{style}""#), "");
            Update {
                xml,
                doc: &document,
                worksheet: false,
            }
            .insert(document.root(), "style", NamespaceKind::Chart, fragment)
        },
        (None, None) => Ok(xml.to_vec()),
    }
}

pub(crate) fn set_language(xml: &[u8], language: Option<&str>) -> Result<Vec<u8>> {
    if let Some(language) = language {
        validation::validate_text(language, "language text")?;
    }
    let document = Document::parse(xml)?;
    let node = document.child(document.root(), b"lang", NamespaceKind::Chart)?;
    match (node, language) {
        (Some(node), Some(language)) => {
            replace_attribute_if_changed(xml, &document, node, b"val", language)
        },
        (Some(node), None) => remove_node(xml, &document, node),
        (None, Some(language)) => {
            let prefix = document.prefix(document.root());
            let fragment = element(
                &prefix,
                "lang",
                &format!(r#" val="{}""#, escape_xml(language)),
                "",
            );
            insert_before_child(xml, &document, document.root(), b"chart", &fragment)
        },
        (None, None) => Ok(xml.to_vec()),
    }
}

pub(crate) fn set_display_blanks(xml: &[u8], mode: DisplayBlanks) -> Result<Vec<u8>> {
    let document = Document::parse(xml)?;
    let chart = document.chart()?;
    let node = document.child(chart, b"dispBlanksAs", NamespaceKind::Chart)?;
    let value = mode.xml_value();
    if let Some(node) = node {
        replace_attribute_if_changed(xml, &document, node, b"val", value)
    } else {
        let prefix = document.prefix(chart);
        let fragment = element(&prefix, "dispBlanksAs", &format!(r#" val="{value}""#), "");
        append_to_parent(xml, &document, chart, &fragment)
    }
}

pub(crate) fn set_chart_title(xml: &[u8], title: Option<&TitleText>) -> Result<Vec<u8>> {
    let mut source = xml.to_vec();
    let mut document = Document::parse(&source)?;
    let chart = document.chart()?;
    let title_node = document.child(chart, b"title", NamespaceKind::Chart)?;
    match (title_node, title) {
        (Some(node), None) => remove_node(&source, &document, node),
        (node, Some(title)) => {
            if let Some(node) = node
                && let Some(tx) = document.child(node, b"tx", NamespaceKind::Chart)?
            {
                return set_title_in_node(&source, &document, tx, title);
            }
            // A title without tx displays automatic text but reads back as empty.
            if node.is_some() && matches!(title, TitleText::Literal(value) if value.text.is_empty())
            {
                return Ok(source);
            }
            if matches!(title, TitleText::Literal(_))
                && document.namespace_prefix(NamespaceKind::Drawing).is_none()
            {
                if let Some(amended) = order::drawing_prefix(&mut document, &source)?.1 {
                    source = amended;
                }
            }
            let prefix = document.prefix(chart);
            let drawing = document
                .namespace_prefix(NamespaceKind::Drawing)
                .unwrap_or_else(|| b"a".to_vec());
            let update = Update {
                xml: &source,
                doc: &document,
                worksheet: false,
            };
            if let Some(node) = node {
                // An automatic title can already have layout and text properties.
                let tx = title_text_fragment(&document.prefix(node), &drawing, title);
                return update.insert(node, "tx", NamespaceKind::Chart, tx);
            }
            let fragment = title_fragment(&prefix, &drawing, title);
            update.insert(chart, "title", NamespaceKind::Chart, fragment)
        },
        (None, None) => Ok(source),
    }
}

pub(crate) fn set_series_title(
    xml: &[u8],
    index: u32,
    title: Option<&TitleText>,
) -> Result<Vec<u8>> {
    let document = Document::parse(xml)?;
    let series = document.series(xml, index)?;
    let tx = document.child(series, b"tx", NamespaceKind::Chart)?;
    match (tx, title) {
        (Some(tx), None) => remove_node(xml, &document, tx),
        (Some(tx), Some(title)) => {
            match (title, document.child(tx, b"strRef", NamespaceKind::Chart)?) {
                (TitleText::Literal(value), Some(reference)) => {
                    replace_series_reference(xml, &document, reference, index, &value.text)
                },
                _ => set_title_in_node(xml, &document, tx, title),
            }
        },
        (None, Some(title)) => {
            let prefix = document.prefix(series);
            let fragment = match title {
                TitleText::Literal(value) => element(
                    &prefix,
                    "tx",
                    "",
                    &element(&prefix, "v", "", &escape_xml(&value.text)),
                ),
                TitleText::Reference(value) => element(
                    &prefix,
                    "tx",
                    "",
                    &element(&prefix, "f", "", &escape_xml(&value.formula)),
                ),
            };
            insert_after_child(xml, &document, series, b"order", &fragment)
        },
        (None, None) => Ok(xml.to_vec()),
    }
}

/// Put a typed name in the place of a series' reference to a cell, as Excel
/// does. The name that the reference already shows changes nothing.
fn replace_series_reference(
    xml: &[u8],
    document: &Document,
    reference: usize,
    index: u32,
    name: &str,
) -> Result<Vec<u8>> {
    validation::validate_text(name, "title text")?;
    let (_, header) = reader::read_with_header(xml, &crate::chart::Limits::DEFAULT)?;
    let cached = header.series_names.iter().rfind(|(at, _)| *at == index);
    let same = if let Some((_, cached)) = cached {
        cached == name
    } else {
        // Without a cache the formula is all there is to show.
        document
            .child(reference, b"f", NamespaceKind::Chart)?
            .map(|at| document.node(at))
            .and_then(|node| xml.get(node.open_end..node.close_start?))
            .and_then(|formula| std::str::from_utf8(formula).ok())
            .is_some_and(|formula| unescape_xml(formula) == name)
    };
    if same {
        return Ok(xml.to_vec());
    }
    let node = document.node(reference);
    let literal = element(&document.prefix(reference), "v", "", &escape_xml(name));
    replace_range(xml, node.start..node.end, literal.as_bytes())
}

pub(crate) fn set_series_data_label_flag(
    xml: &[u8],
    index: u32,
    flag: DataLabelFlag,
    value: bool,
) -> Result<Vec<u8>> {
    let document = Document::parse(xml)?;
    let series = document.series(xml, index)?;
    let labels = document.child(series, b"dLbls", NamespaceKind::Chart)?;
    let name = flag.element().as_bytes();
    if let Some(labels) = labels {
        if let Some(node) = document.child(labels, name, NamespaceKind::Chart)? {
            let lexical = if value { "1" } else { "0" };
            replace_attribute_if_changed(xml, &document, node, b"val", lexical)
        } else {
            let prefix = document.prefix(labels);
            let fragment = element(
                &prefix,
                flag.element(),
                &format!(r#" val="{}""#, i32::from(value)),
                "",
            );
            append_to_parent(xml, &document, labels, &fragment)
        }
    } else {
        let prefix = document.prefix(series);
        let child = element(
            &prefix,
            flag.element(),
            &format!(r#" val="{}""#, i32::from(value)),
            "",
        );
        let labels = element(&prefix, "dLbls", "", &child);
        append_to_parent(xml, &document, series, &labels)
    }
}

pub(crate) fn clear_series_data_label_flag(
    xml: &[u8],
    index: u32,
    flag: DataLabelFlag,
) -> Result<Vec<u8>> {
    let document = Document::parse(xml)?;
    let series = document.series(xml, index)?;
    let Some(labels) = document.child(series, b"dLbls", NamespaceKind::Chart)? else {
        return Ok(xml.to_vec());
    };
    let Some(node) = document.child(labels, flag.element().as_bytes(), NamespaceKind::Chart)?
    else {
        return Ok(xml.to_vec());
    };
    remove_node(xml, &document, node)
}

pub(crate) fn set_series_data_label_separator(
    xml: &[u8],
    index: u32,
    separator: Option<&str>,
) -> Result<Vec<u8>> {
    if let Some(separator) = separator {
        validation::validate_text(separator, "data-label separator")?;
    }
    let document = Document::parse(xml)?;
    let series = document.series(xml, index)?;
    let labels = document.child(series, b"dLbls", NamespaceKind::Chart)?;
    match (labels, separator) {
        (None, None) => Ok(xml.to_vec()),
        (Some(labels), None) => match document.child(labels, b"separator", NamespaceKind::Chart)? {
            Some(node) => remove_node(xml, &document, node),
            None => Ok(xml.to_vec()),
        },
        (Some(labels), Some(separator)) => {
            let fragment = escape_xml(separator);
            if let Some(node) = document.child(labels, b"separator", NamespaceKind::Chart)? {
                replace_text(xml, &document, node, &fragment)
            } else {
                let prefix = document.prefix(labels);
                let element = element(&prefix, "separator", "", &fragment);
                append_to_parent(xml, &document, labels, &element)
            }
        },
        (None, Some(separator)) => {
            let prefix = document.prefix(series);
            let separator = element(&prefix, "separator", "", &escape_xml(separator));
            let labels = element(&prefix, "dLbls", "", &separator);
            append_to_parent(xml, &document, series, &labels)
        },
    }
}

pub(crate) fn set_axis_position(
    xml: &[u8],
    axis_id: u32,
    position: AxisPosition,
) -> Result<Vec<u8>> {
    let document = Document::parse(xml)?;
    let axis = document.axis(xml, axis_id)?;
    let value = position.xml_value();
    if let Some(node) = document.child(axis, b"axPos", NamespaceKind::Chart)? {
        replace_attribute_if_changed(xml, &document, node, b"val", value)
    } else {
        let prefix = document.prefix(axis);
        let fragment = element(&prefix, "axPos", &format!(r#" val="{value}""#), "");
        Update {
            xml,
            doc: &document,
            worksheet: false,
        }
        .insert(axis, "axPos", NamespaceKind::Chart, fragment)
    }
}

pub(crate) fn set_axis_range(
    xml: &[u8],
    axis_id: u32,
    min: Option<f64>,
    max: Option<f64>,
) -> Result<Vec<u8>> {
    validation::validate_axis_range(min, max)?;
    let document = Document::index(xml, true)?;
    let axis = document.axis(xml, axis_id)?;
    let scaling = document
        .child(axis, b"scaling", NamespaceKind::Chart)?
        .ok_or_else(|| Error::Invalid("chart axis has no scaling element".into()))?;

    let update = Update {
        xml,
        doc: &document,
        worksheet: false,
    };
    let prefix = document.prefix(scaling);
    let mut patches = Vec::new();
    let mut missing = String::new();
    for (name, value) in [("max", max), ("min", min)] {
        let child = document.child(scaling, name.as_bytes(), NamespaceKind::Chart)?;
        match (child, value) {
            (Some(i), Some(n)) => {
                if document
                    .attribute_from(xml, i, b"val")?
                    .and_then(|v| parse_f64(&v).ok())
                    != Some(n)
                {
                    patches.push(update.attribute(i, "val", &n.to_string(), false)?);
                }
            },
            (Some(i), None) => {
                let node = document.node(i);
                patches.push((node.start..node.end, String::new()));
            },
            (None, Some(n)) => {
                let leaf = element(&prefix, name, &format!(r#" val="{n}""#), "");
                if document.node(scaling).is_empty() {
                    missing.push_str(&leaf);
                } else {
                    patches.push(update.insert_ordered(
                        scaling,
                        name,
                        NamespaceKind::Chart,
                        leaf,
                    )?);
                }
            },
            (None, None) => {},
        }
    }
    if !missing.is_empty() {
        return update.insert(scaling, "max", NamespaceKind::Chart, missing);
    }
    apply_ranges(xml, patches)
}

/// Apply disjoint edits at offsets in the original document. Stable ordering
/// keeps adjacent insertions in schema order, including before a removed node.
fn apply_ranges(xml: &[u8], mut patches: Vec<(Range<usize>, String)>) -> Result<Vec<u8>> {
    patches.sort_by_key(|(range, _)| (range.start, range.end));
    let size = patches.iter().fold(xml.len(), |size, (range, text)| {
        size + text.len() - range.len()
    });
    if size > validation::MAX_XML_BYTES {
        return Err(validation::limit(
            crate::LimitKind::XmlBytes,
            size,
            validation::MAX_XML_BYTES,
        ));
    }
    let mut out = Vec::with_capacity(size);
    let mut cursor = 0;
    for (range, text) in patches {
        out.extend_from_slice(&xml[cursor..range.start]);
        out.extend_from_slice(text.as_bytes());
        cursor = range.end;
    }
    out.extend_from_slice(&xml[cursor..]);
    Ok(out)
}

pub(crate) fn set_legend(xml: &[u8], position: Option<LegendPosition>) -> Result<Vec<u8>> {
    let document = Document::parse(xml)?;
    let chart = document.chart()?;
    let legend = document.child(chart, b"legend", NamespaceKind::Chart)?;
    match (legend, position) {
        (None, None) => Ok(xml.to_vec()),
        (Some(legend), None) => remove_node(xml, &document, legend),
        (Some(legend), Some(position)) => {
            let value = position.xml_value();
            if let Some(node) = document.child(legend, b"legendPos", NamespaceKind::Chart)? {
                replace_attribute_if_changed(xml, &document, node, b"val", value)
            } else {
                let prefix = document.prefix(legend);
                let fragment = element(&prefix, "legendPos", &format!(r#" val="{value}""#), "");
                let node = document.node(legend);
                match node.close_start {
                    Some(_) => insert_at(xml, node.open_end, fragment.as_bytes()),
                    None => append_to_parent(xml, &document, legend, &fragment),
                }
            }
        },
        (None, Some(position)) => {
            let prefix = document.prefix(chart);
            let fragment = format!(
                "<{legend}><{pos} val=\"{}\"/><{overlay} val=\"0\"/></{legend}>",
                position.xml_value(),
                legend = qname(&prefix, "legend"),
                pos = qname(&prefix, "legendPos"),
                overlay = qname(&prefix, "overlay"),
            );
            insert_after_child(xml, &document, chart, b"plotArea", &fragment)
        },
    }
}

pub(crate) fn set_axis_title(
    xml: &[u8],
    axis_id: u32,
    title: Option<&TitleText>,
) -> Result<Vec<u8>> {
    let mut source = xml.to_vec();
    let mut document = Document::parse(&source)?;
    let axis = document.axis(&source, axis_id)?;
    let title_node = document.child(axis, b"title", NamespaceKind::Chart)?;
    match (title_node, title) {
        (Some(node), None) => remove_node(&source, &document, node),
        (Some(node), Some(title)) => set_title_in_node(&source, &document, node, title),
        (None, None) => Ok(source),
        (None, Some(title)) => {
            if matches!(title, TitleText::Literal(_))
                && document.namespace_prefix(NamespaceKind::Drawing).is_none()
            {
                if let Some(amended) = order::drawing_prefix(&mut document, &source)?.1 {
                    source = amended;
                }
            }
            let axis = document.axis(&source, axis_id)?;
            let prefix = document.prefix(axis);
            let drawing = document
                .namespace_prefix(NamespaceKind::Drawing)
                .unwrap_or_else(|| b"a".to_vec());
            let fragment = title_fragment(&prefix, &drawing, title);
            Update {
                xml: &source,
                doc: &document,
                worksheet: false,
            }
            .insert(axis, "title", NamespaceKind::Chart, fragment)
        },
    }
}

const FILLS: [&[u8]; 6] = [
    b"noFill",
    b"solidFill",
    b"gradFill",
    b"blipFill",
    b"pattFill",
    b"grpFill",
];

/// The fill child of a shape-properties or line element, if any.
fn fill_child(document: &Document, parent: usize) -> Result<Option<usize>> {
    let mut found = None;
    for fill in FILLS {
        if let Some(node) = document.child(parent, fill, NamespaceKind::Drawing)? {
            if found.is_some() {
                return Err(Error::Invalid("chart shape has more than one fill".into()));
            }
            found = Some(node);
        }
    }
    Ok(found)
}

/// Set or clear the fill color of a series: its area fill, or for a
/// line, scatter, radar or stock series its line color.
pub(crate) fn set_series_color(
    xml: &[u8],
    index: u32,
    color: Option<crate::color::Argb>,
) -> Result<Vec<u8>> {
    let mut source = xml.to_vec();
    let mut document = Document::parse(&source)?;
    let drawing = if color.is_some() {
        let (prefix, amended) = order::drawing_prefix(&mut document, &source)?;
        if let Some(xml) = amended {
            source = xml;
        }
        prefix
    } else {
        Vec::new()
    };
    let update = Update {
        xml: &source,
        doc: &document,
        worksheet: false,
    };
    let fill = color.map(|c| update.solid_fill(&drawing, c));
    let series = document.series(&source, index)?;
    let target = update.color_target(series)?;
    let lined = matches!(target, series::ColorTarget::Line);
    let series = if matches!(target, series::ColorTarget::Marker) {
        if let Some(marker) = document.child(series, b"marker", NamespaceKind::Chart)? {
            marker
        } else {
            let Some(fill) = fill else { return Ok(source) };
            let prefix = document.prefix(series);
            let shape = element(&prefix, "spPr", "", &fill);
            let marker = element(&prefix, "marker", "", &shape);
            return update.insert(series, "marker", NamespaceKind::Chart, marker);
        }
    } else {
        series
    };
    let shape = document.child(series, b"spPr", NamespaceKind::Chart)?;
    if let (Some(shape), Some(color)) = (shape, color) {
        let painted = if lined {
            document.child(shape, b"ln", NamespaceKind::Drawing)?
        } else {
            Some(shape)
        };
        if let Some(painted) = painted
            && update.shows(painted, color)?
        {
            return Ok(source);
        }
    }
    match shape {
        None => {
            let Some(fill) = fill else { return Ok(source) };
            let body = if lined {
                element(&drawing, "ln", "", &fill)
            } else {
                fill
            };
            let fragment = element(&document.prefix(series), "spPr", "", &body);
            update.insert(series, "spPr", NamespaceKind::Chart, fragment)
        },
        Some(shape) if lined => match document.child(shape, b"ln", NamespaceKind::Drawing)? {
            Some(ln) => update.fill(ln, fill),
            None => {
                if let Some(fill) = fill {
                    update.insert(
                        shape,
                        "ln",
                        NamespaceKind::Drawing,
                        element(&drawing, "ln", "", &fill),
                    )
                } else {
                    Ok(source)
                }
            },
        },
        Some(shape) => update.fill(shape, fill),
    }
}

/// The value element of a series: `c:val`, or `c:yVal` for X/Y series.
fn series_values_node(document: &Document, series: usize) -> Result<usize> {
    if let Some(node) = document.child(series, b"val", NamespaceKind::Chart)? {
        return Ok(node);
    }
    document
        .child(series, b"yVal", NamespaceKind::Chart)?
        .ok_or_else(|| Error::Invalid("chart series has no values".into()))
}

pub(crate) fn set_series_values(xml: &[u8], index: u32, values: &[f64]) -> Result<Vec<u8>> {
    if values.iter().any(|value| !value.is_finite()) {
        return Err(Error::Invalid("chart series values must be finite".into()));
    }
    if values.is_empty() {
        return Err(Error::Invalid("chart series values cannot be empty".into()));
    }
    let document = Document::parse(xml)?;
    let series = document.series(xml, index)?;
    let container = series_values_node(&document, series)?;
    let points: Vec<String> = values.iter().map(f64::to_string).collect();
    rewrite_data(xml, &document, container, &points, Kind::Number)
}

pub(crate) fn set_categories(xml: &[u8], labels: &[String]) -> Result<Vec<u8>> {
    for label in labels {
        validation::validate_text(label, "category label")?;
    }
    if labels.is_empty() {
        return Err(Error::Invalid("chart categories cannot be empty".into()));
    }
    let mut source = xml.to_vec();
    loop {
        let document = Document::parse(&source)?;
        let plot_area = document.plot_area()?;
        let mut pending = None;
        for (candidate, node) in document.nodes.iter().enumerate() {
            if node.local != b"ser"
                || !document.matches_namespace(node, NamespaceKind::Chart)
                || !document.is_descendant(candidate, plot_area)
            {
                continue;
            }
            let next = match document.child(candidate, b"cat", NamespaceKind::Chart)? {
                Some(cat) => rewrite_data(&source, &document, cat, labels, Kind::Text)?,
                None => match document.child(candidate, b"xVal", NamespaceKind::Chart)? {
                    Some(x) => rewrite_data(&source, &document, x, labels, Kind::Auto)?,
                    None => {
                        let prefix = document.prefix(candidate);
                        let fragment =
                            element(&prefix, "cat", "", &literal(&prefix, labels, Kind::Text));
                        let anchor = series_values_node(&document, candidate)?;
                        insert_at(&source, document.node(anchor).start, fragment.as_bytes())?
                    },
                },
            };
            if next != source {
                pending = Some(next);
                break;
            }
        }
        match pending {
            Some(next) => source = next,
            None => return Ok(source),
        }
    }
}

#[derive(Debug, Clone, Copy, PartialEq, Eq)]
enum Kind {
    Number,
    Text,
    /// Numbers when every point parses as one, text otherwise.
    Auto,
}

fn literal(prefix: &[u8], points: &[String], kind: Kind) -> String {
    let numeric = match kind {
        Kind::Number => true,
        Kind::Text => false,
        Kind::Auto => points
            .iter()
            .all(|point| point.trim().parse::<f64>().is_ok()),
    };
    let local = if numeric { "numLit" } else { "strLit" };
    format!(
        "<{name}>{}</{name}>",
        cache_body(prefix, points, numeric, None, None),
        name = qname(prefix, local)
    )
}

fn cache_body(
    prefix: &[u8],
    points: &[String],
    numeric: bool,
    format: Option<&str>,
    formats: Option<&[String]>,
) -> String {
    let code = |index| {
        formats
            .and_then(|codes| codes.get(index))
            .map(String::as_str)
            .filter(|v| !v.is_empty())
            .unwrap_or("General")
    };
    let default =
        format.unwrap_or_else(|| code(points.iter().position(|p| !p.is_empty()).unwrap_or(0)));
    let mut body = String::new();
    if numeric {
        body.push_str(&element(prefix, "formatCode", "", &escape_xml(default)));
    }
    body.push_str(&element(
        prefix,
        "ptCount",
        &format!(r#" val="{}""#, points.len()),
        "",
    ));
    for (index, point) in points.iter().enumerate() {
        if formats.is_some() && point.is_empty() {
            continue;
        }
        let value = if numeric {
            point.trim().to_owned()
        } else {
            escape_xml(point)
        };
        let extra = if numeric && formats.is_some() && code(index) != default {
            format!(
                r#" formatCode="{}""#,
                crate::lexical::escape_attribute(code(index))
            )
        } else {
            String::new()
        };
        body.push_str(&format!(
            "<{pt} idx=\"{index}\"{extra}><{v}>{value}</{v}></{pt}>",
            pt = qname(prefix, "pt"),
            v = qname(prefix, "v"),
        ));
    }
    body
}

/// Rewrite the points of a data container (`c:cat`, `c:val`, `c:xVal`,
/// `c:yVal`): a literal is replaced; a reference keeps its formula, resized
/// when it is a single-column or single-row range, and gets a new cache.
fn rewrite_data(
    xml: &[u8],
    document: &Document,
    container: usize,
    points: &[String],
    kind: Kind,
) -> Result<Vec<u8>> {
    let prefix = document.prefix(container);
    for (local, numeric) in [(&b"numRef"[..], true), (b"strRef", false)] {
        let Some(reference) = document.child(container, local, NamespaceKind::Chart)? else {
            continue;
        };
        if numeric
            && kind != Kind::Number
            && points
                .iter()
                .any(|point| point.trim().parse::<f64>().is_err())
        {
            return Err(Error::Invalid(
                "numeric chart data cannot take text points".into(),
            ));
        }
        if numeric && kind == Kind::Number && points.iter().any(|p| p.parse::<f64>().is_err()) {
            return Err(Error::Invalid("chart values must be numbers".into()));
        }
        let cache_name: &[u8] = if numeric { b"numCache" } else { b"strCache" };
        let cache = document.child(reference, cache_name, NamespaceKind::Chart)?;
        let format = match cache {
            Some(cache) => document
                .child(cache, b"formatCode", NamespaceKind::Chart)?
                .map(|node| {
                    let node = document.node(node);
                    node.close_start.map_or_else(String::new, |close| {
                        unescape_xml(&String::from_utf8_lossy(&xml[node.open_end..close]))
                    })
                }),
            None => None,
        };
        let cache_local = if numeric { "numCache" } else { "strCache" };
        let fragment = element(
            &prefix,
            cache_local,
            "",
            &cache_body(&prefix, points, numeric, format.as_deref(), None),
        );
        let formula = document
            .child(reference, b"f", NamespaceKind::Chart)?
            .ok_or_else(|| Error::Invalid("chart data reference has no formula".into()))?;
        let formula_node = document.node(formula);
        let formula_text = formula_node
            .close_start
            .map(|close| unescape_xml(&String::from_utf8_lossy(&xml[formula_node.open_end..close])))
            .unwrap_or_default();
        let current = range_points(&formula_text);
        // Replace the cache first (it follows the formula), then the formula.
        let mut output = match cache {
            Some(cache) => replace_range(
                xml,
                document.node(cache).start..document.node(cache).end,
                fragment.as_bytes(),
            )?,
            None => insert_at(xml, formula_node.end, fragment.as_bytes())?,
        };
        if current != Some(points.len()) {
            let resized = resize_range(&formula_text, points.len()).ok_or_else(|| {
                Error::Invalid(
                    "the chart data reference is not a single-column or single-row range, so it cannot be resized"
                        .into(),
                )
            })?;
            let close = formula_node
                .close_start
                .ok_or_else(|| Error::Invalid("chart formula is not closed".into()))?;
            output = replace_range(
                &output,
                formula_node.open_end..close,
                escape_xml(&resized).as_bytes(),
            )?;
        }
        return Ok(output);
    }
    for (local, numeric) in [(&b"numLit"[..], true), (b"strLit", false)] {
        let Some(node) = document.child(container, local, NamespaceKind::Chart)? else {
            continue;
        };
        let numeric = match kind {
            Kind::Number => true,
            Kind::Text => false,
            Kind::Auto => numeric && points.iter().all(|p| p.trim().parse::<f64>().is_ok()),
        };
        let replacement = literal(
            &prefix,
            points,
            if numeric { Kind::Number } else { Kind::Text },
        );
        return replace_range(
            xml,
            document.node(node).start..document.node(node).end,
            replacement.as_bytes(),
        );
    }
    let replacement = literal(&prefix, points, kind);
    append_to_parent(xml, document, container, &replacement)
}

/// Split `Sheet!$A$2:$A$5` into its sheet prefix and the two cells.
fn split_range(formula: &str) -> Option<(&str, (&str, u32), (&str, u32))> {
    let (sheet, range) = formula.rsplit_once('!')?;
    let (first, last) = range.split_once(':').unwrap_or((range, range));
    Some((sheet, cell(first)?, cell(last)?))
}

fn cell(text: &str) -> Option<(&str, u32)> {
    let text = text.strip_prefix('$').unwrap_or(text);
    let split = text.find(|c: char| !c.is_ascii_alphabetic())?;
    let (column, row) = text.split_at(split);
    let row = row.strip_prefix('$').unwrap_or(row);
    if column.is_empty() || !column.chars().all(|c| c.is_ascii_uppercase()) {
        return None;
    }
    Some((column, row.parse().ok()?))
}

/// The number of cells of a single-column or single-row range.
fn range_points(formula: &str) -> Option<usize> {
    let (_, (first_column, first_row), (last_column, last_row)) = split_range(formula)?;
    if first_column == last_column {
        usize::try_from(last_row.checked_sub(first_row)?)
            .ok()?
            .checked_add(1)
    } else if first_row == last_row {
        let first = column_index(first_column)?;
        let last = column_index(last_column)?;
        last.checked_sub(first)?.checked_add(1)
    } else {
        None
    }
}

fn column_index(name: &str) -> Option<usize> {
    name.bytes()
        .try_fold(0_usize, |value, byte| {
            value
                .checked_mul(26)?
                .checked_add(usize::from(byte - b'A') + 1)
        })
        .and_then(|value| value.checked_sub(1))
}

/// Resize a single-column range to `points` rows (a single cell grows
/// downward); `None` for any other reference.
fn resize_range(formula: &str, points: usize) -> Option<String> {
    let (sheet, (first_column, first_row), (last_column, _)) = split_range(formula)?;
    if first_column != last_column || points == 0 {
        return None;
    }
    let last_row = first_row.checked_add(u32::try_from(points - 1).ok()?)?;
    if last_row > 1_048_576 {
        return None;
    }
    Some(if points == 1 {
        format!("{sheet}!${first_column}${first_row}")
    } else {
        format!("{sheet}!${first_column}${first_row}:${first_column}${last_row}")
    })
}

fn set_title_in_node(
    xml: &[u8],
    document: &Document,
    node: usize,
    title: &TitleText,
) -> Result<Vec<u8>> {
    let tx = if document.node(node).local == b"tx" {
        node
    } else {
        document
            .child(node, b"tx", NamespaceKind::Chart)?
            .ok_or_else(|| Error::Invalid("chart title has no text container".into()))?
    };
    match title {
        TitleText::Literal(value) => {
            validation::validate_text(&value.text, "title text")?;
            if let Some(value_node) = document.child(tx, b"v", NamespaceKind::Chart)? {
                return replace_text(xml, document, value_node, &escape_xml(&value.text));
            }
            if let Some(rich) = document.child(tx, b"rich", NamespaceKind::Chart)? {
                let text = document
                    .descendants(rich, b"t", NamespaceKind::Drawing)
                    .into_iter()
                    .next()
                    .ok_or_else(|| {
                        Error::Invalid("chart title rich text has no text run".into())
                    })?;
                return replace_text(xml, document, text, &escape_xml(&value.text));
            }
            if document
                .child(tx, b"strRef", NamespaceKind::Chart)?
                .is_some()
            {
                return Err(Error::Invalid(
                    "changing a reference title to literal text would discard cached data".into(),
                ));
            }
            append_to_parent(
                xml,
                document,
                tx,
                &element(&document.prefix(tx), "v", "", &escape_xml(&value.text)),
            )
        },
        TitleText::Reference(value) => {
            validation::validate_text(&value.formula, "title formula")?;
            if let Some(reference) = document.child(tx, b"strRef", NamespaceKind::Chart)? {
                if let Some(formula) = document.child(reference, b"f", NamespaceKind::Chart)? {
                    return replace_text(xml, document, formula, &escape_xml(&value.formula));
                }
                return Err(Error::Invalid(
                    "chart reference title has no formula".into(),
                ));
            }
            if let Some(formula) = document.child(tx, b"f", NamespaceKind::Chart)? {
                return replace_text(xml, document, formula, &escape_xml(&value.formula));
            }
            if document.child(tx, b"rich", NamespaceKind::Chart)?.is_some()
                || document.child(tx, b"v", NamespaceKind::Chart)?.is_some()
            {
                return Err(Error::Invalid(
                    "changing a literal title to a reference would discard rich text".into(),
                ));
            }
            append_to_parent(
                xml,
                document,
                tx,
                &element(&document.prefix(tx), "f", "", &escape_xml(&value.formula)),
            )
        },
    }
}

fn title_fragment(prefix: &[u8], drawing_prefix: &[u8], title: &TitleText) -> String {
    let title_name = qname(prefix, "title");
    let overlay_name = qname(prefix, "overlay");
    let tx = title_text_fragment(prefix, drawing_prefix, title);
    format!(r#"<{title_name}>{tx}<{overlay_name} val="0"/></{title_name}>"#)
}

fn title_text_fragment(prefix: &[u8], drawing_prefix: &[u8], title: &TitleText) -> String {
    let tx_name = qname(prefix, "tx");
    match title {
        TitleText::Literal(value) => {
            let rich_name = qname(prefix, "rich");
            let body = qname(drawing_prefix, "bodyPr");
            let list = qname(drawing_prefix, "lstStyle");
            let paragraph = qname(drawing_prefix, "p");
            let run = qname(drawing_prefix, "r");
            let text = qname(drawing_prefix, "t");
            format!(
                "<{tx_name}><{rich_name}><{body}/><{list}/><{paragraph}><{run}><{text}>{}</{text}></{run}></{paragraph}></{rich_name}></{tx_name}>",
                escape_xml(&value.text)
            )
        },
        TitleText::Reference(value) => {
            let reference = qname(prefix, "strRef");
            let formula = qname(prefix, "f");
            format!(
                "<{tx_name}><{reference}><{formula}>{}</{formula}></{reference}></{tx_name}>",
                escape_xml(&value.formula)
            )
        },
    }
}

pub(crate) fn qname(prefix: &[u8], local: &str) -> String {
    if prefix.is_empty() {
        local.to_owned()
    } else {
        format!("{}:{local}", String::from_utf8_lossy(prefix))
    }
}

pub(crate) fn element(prefix: &[u8], local: &str, attributes: &str, content: &str) -> String {
    let name = qname(prefix, local);
    if content.is_empty() {
        format!("<{name}{attributes}/>")
    } else {
        format!("<{name}{attributes}>{content}</{name}>")
    }
}

fn tag_start(xml: &[u8], end: usize) -> Result<usize> {
    let mut index = end.min(xml.len());
    while index > 0 {
        index -= 1;
        if xml[index] == b'<' {
            return Ok(index);
        }
    }
    Err(Error::Invalid(
        "chart XML event has no opening delimiter".into(),
    ))
}

fn parse_namespace_attributes(xml: &[u8], root: &Node) -> Result<Vec<(Vec<u8>, Vec<u8>)>> {
    let mut namespaces = Vec::new();
    for attribute in parse_attributes(&xml[root.start..root.open_end])? {
        if attribute.name == b"xmlns" {
            namespaces.push((Vec::new(), decode_attribute(&attribute.value)));
        } else if let Some(prefix) = attribute.name.strip_prefix(b"xmlns:") {
            namespaces.push((prefix.to_vec(), decode_attribute(&attribute.value)));
        }
    }
    Ok(namespaces)
}

fn parse_attributes(raw: &[u8]) -> Result<Vec<Attribute>> {
    parse_attributes_with_base(raw, 0)
}

fn parse_attributes_with_base(raw: &[u8], base: usize) -> Result<Vec<Attribute>> {
    let mut attributes = Vec::new();
    let mut index = 1usize;
    while index < raw.len()
        && !raw[index].is_ascii_whitespace()
        && raw[index] != b'>'
        && raw[index] != b'/'
    {
        index += 1;
    }
    while index < raw.len() {
        while index < raw.len() && raw[index].is_ascii_whitespace() {
            index += 1;
        }
        if index >= raw.len()
            || raw[index] == b'>'
            || (raw[index] == b'/' && raw.get(index + 1) == Some(&b'>'))
        {
            break;
        }
        let name_start = index;
        while index < raw.len()
            && !raw[index].is_ascii_whitespace()
            && !matches!(raw[index], b'=' | b'/' | b'>')
        {
            index += 1;
        }
        if name_start == index {
            return Err(Error::Invalid(
                "chart XML contains an invalid attribute name".into(),
            ));
        }
        let name = raw[name_start..index].to_vec();
        while index < raw.len() && raw[index].is_ascii_whitespace() {
            index += 1;
        }
        if raw.get(index) != Some(&b'=') {
            return Err(Error::Invalid(format!(
                "chart XML attribute has no value at {index} after {:?} in {:?}",
                String::from_utf8_lossy(&raw[name_start..index]),
                String::from_utf8_lossy(raw)
            )));
        }
        index += 1;
        while index < raw.len() && raw[index].is_ascii_whitespace() {
            index += 1;
        }
        let quote = *raw
            .get(index)
            .ok_or_else(|| Error::Invalid("chart XML attribute is truncated".into()))?;
        if quote != b'"' && quote != b'\'' {
            return Err(Error::Invalid("chart XML attribute is not quoted".into()));
        }
        index += 1;
        let value_start = index;
        while index < raw.len() && raw[index] != quote {
            index += 1;
        }
        let value_end = index;
        if index >= raw.len() {
            return Err(Error::Invalid("chart XML attribute is unterminated".into()));
        }
        attributes.push(Attribute {
            name_start: base + name_start,
            name,
            value: raw[value_start..value_end].to_vec(),
            value_range: (base + value_start)..(base + value_end),
        });
        index += 1;
    }
    Ok(attributes)
}

fn decode_attribute(value: &[u8]) -> Vec<u8> {
    std::str::from_utf8(value)
        .map_or_else(|_| value.to_vec(), |value| unescape_xml(value).into_bytes())
}

fn parse_u32(value: &[u8]) -> Result<u32> {
    std::str::from_utf8(value)
        .map_err(|_error| Error::Invalid("chart numeric attribute is not UTF-8".into()))?
        .parse()
        .map_err(|_error| Error::Invalid("chart numeric attribute is invalid".into()))
}

fn parse_f64(value: &[u8]) -> Result<f64> {
    let value = std::str::from_utf8(value)
        .map_err(|_error| Error::Invalid("chart numeric attribute is not UTF-8".into()))?;
    let value = value
        .parse::<f64>()
        .map_err(|_error| Error::Invalid("chart numeric attribute is invalid".into()))?;
    if value.is_finite() {
        Ok(value)
    } else {
        Err(Error::Invalid(
            "chart numeric attribute is not finite".into(),
        ))
    }
}

fn replace_attribute_if_changed(
    xml: &[u8],
    document: &Document,
    node: usize,
    name: &[u8],
    value: &str,
) -> Result<Vec<u8>> {
    let Some(attribute) = document.find_attribute(xml, node, name)? else {
        let open_end = document.node(node).open_end;
        let insertion = open_end
            - if xml.get(open_end.saturating_sub(2)) == Some(&b'/') {
                2
            } else {
                1
            };
        let name = String::from_utf8_lossy(name);
        return insert_at(
            xml,
            insertion,
            format!(r#" {name}="{}""#, crate::lexical::escape_attribute(value)).as_bytes(),
        );
    };
    if decode_attribute(&attribute.value) == value.as_bytes() {
        return Ok(xml.to_vec());
    }
    replace_range(
        xml,
        attribute.value_range,
        crate::lexical::escape_attribute(value).as_bytes(),
    )
}

fn replace_text(xml: &[u8], document: &Document, node: usize, value: &str) -> Result<Vec<u8>> {
    let target = document.node(node);
    if target.is_empty() {
        let prefix = target
            .qname
            .iter()
            .position(|byte| *byte == b':')
            .map(|position| target.qname[..position].to_vec())
            .unwrap_or_default();
        let local = std::str::from_utf8(&target.local)
            .map_err(|_error| Error::Invalid("chart text element name is invalid".into()))?;
        let fragment = element(&prefix, local, "", value);
        return replace_range(xml, target.start..target.end, fragment.as_bytes());
    }
    let content_start = target.open_end;
    let content_end = target
        .close_start
        .ok_or_else(|| Error::Invalid("chart text element is not closed".into()))?;
    if xml[content_start..content_end].contains(&b'<') {
        return Err(Error::Invalid(
            "chart text edit would discard opaque child XML".into(),
        ));
    }
    if &xml[content_start..content_end] == value.as_bytes() {
        return Ok(xml.to_vec());
    }
    replace_range(xml, content_start..content_end, value.as_bytes())
}

fn remove_node(xml: &[u8], document: &Document, node: usize) -> Result<Vec<u8>> {
    replace_range(xml, document.node(node).start..document.node(node).end, &[])
}

fn append_to_parent(
    xml: &[u8],
    document: &Document,
    parent: usize,
    fragment: &str,
) -> Result<Vec<u8>> {
    let node = document.node(parent);
    if let Some(close_start) = node.close_start {
        return insert_at(xml, close_start, fragment.as_bytes());
    }
    if !node.is_empty() {
        return Err(Error::Invalid("chart parent element is not closed".into()));
    }
    let raw = &xml[node.start..node.open_end];
    let open = raw
        .strip_suffix(b"/>")
        .ok_or_else(|| Error::Invalid("chart empty element has no close marker".into()))?;
    let mut replacement = open.to_vec();
    replacement.push(b'>');
    replacement.extend_from_slice(fragment.as_bytes());
    replacement.extend_from_slice(b"</");
    replacement.extend_from_slice(&node.qname);
    replacement.push(b'>');
    replace_range(xml, node.start..node.end, &replacement)
}

fn insert_before_child(
    xml: &[u8],
    document: &Document,
    parent: usize,
    child: &[u8],
    fragment: &str,
) -> Result<Vec<u8>> {
    if let Some(child) = document.child(parent, child, NamespaceKind::Chart)? {
        return insert_at(xml, document.node(child).start, fragment.as_bytes());
    }
    append_to_parent(xml, document, parent, fragment)
}

fn insert_after_child(
    xml: &[u8],
    document: &Document,
    parent: usize,
    child: &[u8],
    fragment: &str,
) -> Result<Vec<u8>> {
    if let Some(child) = document.child(parent, child, NamespaceKind::Chart)? {
        return insert_at(xml, document.node(child).end, fragment.as_bytes());
    }
    append_to_parent(xml, document, parent, fragment)
}

fn ensure_namespace(xml: &[u8], document: &Document, prefix: &[u8], uri: &[u8]) -> Result<Vec<u8>> {
    if document.namespace_uri(prefix) == Some(uri) {
        return Ok(xml.to_vec());
    }
    let root = document.node(document.root());
    let insertion = root.open_end
        - if xml.get(root.open_end.saturating_sub(2)) == Some(&b'/') {
            2
        } else {
            1
        };
    let declaration = format!(
        r#" xmlns:{}="{}""#,
        String::from_utf8_lossy(prefix),
        String::from_utf8_lossy(uri)
    );
    insert_at(xml, insertion, declaration.as_bytes())
}

fn insert_at(xml: &[u8], position: usize, bytes: &[u8]) -> Result<Vec<u8>> {
    if position > xml.len() {
        return Err(Error::Invalid(
            "chart XML insertion position is out of bounds".into(),
        ));
    }
    let output_len = xml.len().saturating_add(bytes.len());
    if output_len > validation::MAX_XML_BYTES {
        return Err(validation::limit(
            crate::LimitKind::XmlBytes,
            output_len,
            validation::MAX_XML_BYTES,
        ));
    }
    let mut output = Vec::with_capacity(output_len);
    output.extend_from_slice(&xml[..position]);
    output.extend_from_slice(bytes);
    output.extend_from_slice(&xml[position..]);
    Ok(output)
}

fn replace_range(xml: &[u8], range: Range<usize>, replacement: &[u8]) -> Result<Vec<u8>> {
    if range.start > range.end || range.end > xml.len() {
        return Err(Error::Invalid(
            "chart XML replacement range is invalid".into(),
        ));
    }
    let output_len = xml
        .len()
        .saturating_sub(range.end - range.start)
        .saturating_add(replacement.len());
    if output_len > validation::MAX_XML_BYTES {
        return Err(validation::limit(
            crate::LimitKind::XmlBytes,
            output_len,
            validation::MAX_XML_BYTES,
        ));
    }
    let mut output = Vec::with_capacity(output_len);
    output.extend_from_slice(&xml[..range.start]);
    output.extend_from_slice(replacement);
    output.extend_from_slice(&xml[range.end..]);
    Ok(output)
}

pub(crate) fn series_data(
    xml: &[u8],
    index: u32,
    target: super::SeriesData,
    points: &[String],
    reference: Option<&str>,
    formats: &[String],
) -> Result<Vec<u8>> {
    if points.is_empty() {
        return Err(Error::Invalid("chart data cannot be empty".into()));
    }
    let doc = Document::parse(xml)?;
    let ser = doc.series(xml, index)?;
    let prefix = doc.prefix(ser);
    let xy = doc.child(ser, b"yVal", NamespaceKind::Chart)?.is_some();
    use super::SeriesData;
    let name = match (xy, target) {
        (true, SeriesData::Values) => "yVal",
        (true, SeriesData::Categories) => "xVal",
        (false, SeriesData::Values) => "val",
        (false, SeriesData::Categories) => "cat",
        (_, SeriesData::BubbleSize) => "bubbleSize",
    };
    if !formats.is_empty() && formats.len() != points.len() {
        return Err(Error::Invalid(
            "series cache needs one number format per cell".into(),
        ));
    }
    for format in formats {
        validation::validate_text(format, "number format")?;
    }
    let numeric = xy || target != SeriesData::Categories || !formats.is_empty();
    for point in points {
        validation::validate_text(point, "series point")?;
        if numeric
            && !(point.is_empty() && reference.is_some())
            && !point.parse::<f64>().is_ok_and(|x| x.is_finite())
        {
            return Err(Error::Invalid("series data requires finite numbers".into()));
        }
    }
    let data = if let Some(formula) = reference {
        validation::validate_text(formula, "series reference")?;
        if range_points(formula) != Some(points.len()) {
            return Err(Error::Invalid(
                "series cache does not match the range".into(),
            ));
        }
        let f = element(&prefix, "f", "", &escape_xml(formula));
        let cache = element(
            &prefix,
            if numeric { "numCache" } else { "strCache" },
            "",
            &cache_body(&prefix, points, numeric, None, Some(formats)),
        );
        element(
            &prefix,
            if numeric { "numRef" } else { "strRef" },
            "",
            &(f + &cache),
        )
    } else {
        literal(
            &prefix,
            points,
            if numeric { Kind::Number } else { Kind::Text },
        )
    };
    let fragment = element(&prefix, name, "", &data);
    if let Some(existing) = doc.child(ser, name.as_bytes(), NamespaceKind::Chart)? {
        let node = doc.node(existing);
        if doc.nodes[existing + 1..]
            .iter()
            .take_while(|n| n.start < node.end)
            .any(|n| {
                !doc.matches_namespace(n, NamespaceKind::Chart)
                    || !matches!(
                        n.local.as_slice(),
                        b"strRef"
                            | b"strCache"
                            | b"strLit"
                            | b"numRef"
                            | b"numCache"
                            | b"numLit"
                            | b"ptCount"
                            | b"pt"
                            | b"v"
                            | b"f"
                            | b"formatCode"
                    )
            })
        {
            return Err(Error::Invalid(
                "series data contains unsupported extensions".into(),
            ));
        }
        replace_range(xml, node.start..node.end, fragment.as_bytes())
    } else if target != SeriesData::Categories {
        Err(Error::Invalid(
            "the series has no matching data source".into(),
        ))
    } else {
        let anchor = series_values_node(&doc, ser)?;
        insert_at(xml, doc.node(anchor).start, fragment.as_bytes())
    }
}
