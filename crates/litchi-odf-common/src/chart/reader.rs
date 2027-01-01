//! Namespace-aware, bounded retained chart-content reader.

use crate::namespace::{CHARTNS, OFFICENS, STYLENS};
use litchi_core::{Error, Result};
use quick_xml::XmlVersion;
use quick_xml::events::{BytesRef, Event};
use quick_xml::name::{Namespace, QName, ResolveResult};

use crate::core::{ResolvedReader, XmlStreamLimits};
use crate::limits::{LimitKind, SemanticLimitKind};

const MAX_DEPTH: usize = 128;
const MAX_ELEMENTS: usize = 65_536;
const MAX_ATTRIBUTES: usize = 256;
const MAX_ATTRIBUTE_BYTES: usize = 1_048_576;
const MAX_TEXT_BYTES: usize = 16 * 1_048_576;

/// A recognized local element in the standard chart vocabulary.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
#[non_exhaustive]
pub enum Kind {
    Chart,
    Title,
    Subtitle,
    Footer,
    Legend,
    PlotArea,
    Wall,
    Floor,
    Axis,
    Categories,
    Grid,
    Series,
    Domain,
    DataPoint,
    DataLabel,
    MeanValue,
    ErrorIndicator,
    RegressionCurve,
    Equation,
    StockGainMarker,
    StockLossMarker,
    StockRangeLine,
    SymbolImage,
    LabelSeparator,
    /// An element outside the standard chart namespace or a future element.
    Other,
}

/// A decoded XML attribute identified by its expanded namespace name.
#[derive(Debug, Clone, PartialEq, Eq)]
pub struct Attribute {
    namespace_uri: Option<String>,
    local_name: String,
    value: String,
    value_namespace_uri: Option<String>,
}

impl Attribute {
    #[must_use]
    pub fn namespace_uri(&self) -> Option<&str> {
        self.namespace_uri.as_deref()
    }

    #[must_use]
    pub fn local_name(&self) -> &str {
        &self.local_name
    }

    #[must_use]
    pub fn value(&self) -> &str {
        &self.value
    }
}

/// An ordered, retained element in a chart content subtree.
#[derive(Debug, Clone, PartialEq, Eq)]
pub struct Element {
    namespace_uri: Option<String>,
    local_name: String,
    attributes: Vec<Attribute>,
    text: String,
    children: Vec<Element>,
}

impl Element {
    #[must_use]
    pub fn namespace_uri(&self) -> Option<&str> {
        self.namespace_uri.as_deref()
    }

    #[must_use]
    pub fn local_name(&self) -> &str {
        &self.local_name
    }

    #[must_use]
    pub fn kind(&self) -> Kind {
        if self.namespace_uri() != Some(CHARTNS) {
            return Kind::Other;
        }
        match self.local_name.as_str() {
            "chart" => Kind::Chart,
            "title" => Kind::Title,
            "subtitle" => Kind::Subtitle,
            "footer" => Kind::Footer,
            "legend" => Kind::Legend,
            "plot-area" => Kind::PlotArea,
            "wall" => Kind::Wall,
            "floor" => Kind::Floor,
            "axis" => Kind::Axis,
            "categories" => Kind::Categories,
            "grid" => Kind::Grid,
            "series" => Kind::Series,
            "domain" => Kind::Domain,
            "data-point" => Kind::DataPoint,
            "data-label" => Kind::DataLabel,
            "mean-value" => Kind::MeanValue,
            "error-indicator" => Kind::ErrorIndicator,
            "regression-curve" => Kind::RegressionCurve,
            "equation" => Kind::Equation,
            "stock-gain-marker" => Kind::StockGainMarker,
            "stock-loss-marker" => Kind::StockLossMarker,
            "stock-range-line" => Kind::StockRangeLine,
            "symbol-image" => Kind::SymbolImage,
            "label-separator" => Kind::LabelSeparator,
            _ => Kind::Other,
        }
    }

    #[must_use]
    pub fn attributes(&self) -> &[Attribute] {
        &self.attributes
    }

    #[must_use]
    pub fn attribute(&self, namespace_uri: Option<&str>, local_name: &str) -> Option<&str> {
        self.attributes
            .iter()
            .find(|attribute| {
                attribute.namespace_uri() == namespace_uri && attribute.local_name == local_name
            })
            .map(Attribute::value)
    }

    /// Decode the element's `chart:class` value as a typed namespaced token.
    ///
    /// The parser retains the exact `QName` spelling and resolves its prefix in
    /// the producer's namespace context, so aliases are not normalized.
    ///
    /// # Errors
    ///
    /// Returns an error if the element lacks `chart:class` or its value is not
    /// a valid resolved chart class.
    pub fn chart_class(&self) -> Result<super::ChartClass> {
        let attribute = self
            .attributes
            .iter()
            .find(|attribute| {
                attribute.namespace_uri.as_deref() == Some(CHARTNS)
                    && attribute.local_name == "class"
            })
            .ok_or_else(|| invalid_error("chart:chart requires chart:class"))?;
        super::ChartClass::parse(&attribute.value, attribute.value_namespace_uri.as_deref())
    }

    /// Return direct character content, excluding descendant text.
    #[must_use]
    pub fn text(&self) -> &str {
        &self.text
    }

    #[must_use]
    pub fn children(&self) -> &[Element] {
        &self.children
    }

    pub fn children_of_kind(&self, kind: Kind) -> impl Iterator<Item = &Element> {
        self.children
            .iter()
            .filter(move |child| child.kind() == kind)
    }

    /// Compose character content from this element and all descendants.
    #[must_use]
    pub fn all_text(&self) -> String {
        let mut output = String::new();
        let mut stack = vec![self];
        while let Some(node) = stack.pop() {
            output.push_str(&node.text);
            stack.extend(node.children.iter().rev());
        }
        output
    }
}

/// Where the chart reader stands relative to the single
/// `office:document-content` root element.
///
/// ```text
/// Prolog --`office:document-content` start tag--> Open
/// Prolog --any other start tag, or any empty-element tag--> refused
/// Open   --end tag that returns to depth zero--> Closed
/// Closed --start or empty-element tag--> refused
/// Closed --end of input--> accepted when the chart structure is complete
/// Prolog | Open --end of input--> refused (incomplete)
/// Prolog | Closed --whitespace text--> unchanged (accepted)
/// Prolog | Closed --other text, CDATA, entity reference--> refused
/// Prolog | Open | Closed --declaration, DOCTYPE, comment, PI--> unchanged (accepted anywhere)
/// ```
#[derive(Clone, Copy, PartialEq, Eq)]
enum RootPhase {
    Prolog,
    Open,
    Closed,
}

/// Read and retain the standard chart subtree from an ODF `content.xml` part
/// under the caller's raw XML policy.
///
/// Namespace prefixes are resolved before validation. Unknown elements and
/// attributes are retained as inert expanded names, so a family owner can
/// inspect or copy vendor extensions without interpreting them. The policy
/// bounds the source bytes, events, attributes, tokens and namespace
/// declarations while the part is read; the retained tree is additionally
/// bounded to 128 nesting levels, 65,536 elements, 256 attributes per element,
/// 1 MiB per attribute value and 16 MiB per text node.
///
/// # Errors
///
/// Returns an invalid-format error when the XML is malformed or the required
/// ODF chart structure is absent, [`LimitKind::RawXml`] when the policy is
/// exceeded and [`SemanticLimitKind::Depth`] when the retained tree is too
/// deep.
pub fn read(xml: &str, limits: XmlStreamLimits) -> std::result::Result<Element, crate::Error> {
    read_inner(xml, limits, None)
}

/// Read the chart and the plot style's axis swap in the same XML pass.
/// In Writer a bar chart with swapped axes has horizontal bars.
#[doc(hidden)]
pub fn read_with_orientation(
    xml: &str,
    limits: XmlStreamLimits,
) -> std::result::Result<(Element, Option<bool>), crate::Error> {
    let mut styles = Orientations::default();
    let root = read_inner(
        xml,
        limits,
        xml.contains(":vertical").then_some(&mut styles),
    )?;
    if styles.invalid {
        return Ok((root, None));
    }
    let swapped = root
        .plot_area()
        .and_then(|plot| plot.element().attribute(Some(CHARTNS), "style-name"))
        .is_some_and(|name| styles.swapped.iter().any(|style| style == name));
    Ok((root, Some(swapped)))
}

#[derive(Default)]
struct Orientations {
    automatic: bool,
    style: Option<String>,
    swapped: Vec<String>,
    invalid: bool,
}

impl Orientations {
    fn record(
        &mut self,
        reader: &ResolvedReader<'_>,
        element: &quick_xml::events::BytesStart<'_>,
        depth: usize,
        namespace: Option<&str>,
        local: &str,
    ) {
        if self.invalid {
            return;
        }
        // Writer uses the plot's own automatic style. A parent style or
        // another style in the document does not swap its axes.
        let mut attr = |ns: &str, key: &[u8]| {
            crate::namespace::resolved_attribute(
                reader.resolver(),
                reader.decoder(),
                element,
                ns.as_bytes(),
                key,
                "chart style",
            )
            .unwrap_or_else(|_| {
                self.invalid = true;
                None
            })
        };
        match depth {
            1 => self.automatic = namespace == Some(OFFICENS) && local == "automatic-styles",
            2 if self.automatic => {
                self.style = if namespace == Some(STYLENS)
                    && local == "style"
                    && attr(STYLENS, b"family").as_deref() == Some("chart")
                {
                    attr(STYLENS, b"name")
                } else {
                    None
                };
            },
            3 if self.automatic && namespace == Some(STYLENS) && local == "chart-properties" => {
                if let Some(name) = self.style.take()
                    && attr(CHARTNS, b"vertical").as_deref() == Some("true")
                {
                    self.swapped.push(name);
                }
            },
            _ => {},
        }
    }
}

fn read_inner(
    xml: &str,
    limits: XmlStreamLimits,
    mut orientations: Option<&mut Orientations>,
) -> std::result::Result<Element, crate::Error> {
    let mut reader = ResolvedReader::from_xml(xml, limits)?;
    let mut buffer = Vec::new();
    let mut depth = 0usize;
    let mut phase = RootPhase::Prolog;
    let mut body_seen = false;
    let mut office_chart_seen = false;
    let mut body_depth = None;
    let mut office_chart_depth = None;
    let mut chart_depth = None;
    let mut chart_complete = None;
    let mut stack = Vec::new();
    let mut element_count = 0usize;

    loop {
        let (namespace, event) = reader.read_resolved_event_into(&mut buffer)?;
        match event {
            Event::Start(ref element) => {
                let namespace_uri = namespace_uri(&namespace)?;
                let local = decode_name(element.local_name().as_ref(), "element")?;
                if depth <= 3
                    && let Some(styles) = orientations.as_deref_mut()
                {
                    styles.record(&reader, element, depth, namespace_uri.as_deref(), &local);
                }
                if depth == 0 {
                    if phase != RootPhase::Prolog
                        || namespace_uri.as_deref() != Some(OFFICENS)
                        || local != "document-content"
                    {
                        return invalid("chart content must have one office:document-content root");
                    }
                    phase = RootPhase::Open;
                } else if namespace_uri.as_deref() == Some(OFFICENS) && local == "body" {
                    if depth != 1 || body_seen || body_depth.is_some() {
                        return invalid("misplaced or duplicate office:body");
                    }
                    body_seen = true;
                    body_depth = Some(depth + 1);
                } else if namespace_uri.as_deref() == Some(OFFICENS) && local == "chart" {
                    if depth != 2
                        || body_depth != Some(2)
                        || office_chart_seen
                        || office_chart_depth.is_some()
                    {
                        return invalid("misplaced or duplicate office:chart");
                    }
                    office_chart_seen = true;
                    office_chart_depth = Some(depth + 1);
                } else if namespace_uri.as_deref() == Some(CHARTNS) && local == "chart" {
                    if depth != 3
                        || office_chart_depth != Some(3)
                        || chart_depth.is_some()
                        || chart_complete.is_some()
                    {
                        return invalid("misplaced or duplicate chart:chart");
                    }
                    chart_depth = Some(depth + 1);
                }
                if chart_depth.is_some() {
                    push_node(
                        &reader,
                        element,
                        namespace_uri,
                        local,
                        &mut stack,
                        &mut element_count,
                    )?;
                }
                depth = depth
                    .checked_add(1)
                    .ok_or_else(|| invalid_error("chart XML nesting overflow"))?;
                if depth > MAX_DEPTH || stack.len() > MAX_DEPTH {
                    return Err(crate::Error::Limit {
                        kind: LimitKind::Semantic(SemanticLimitKind::Depth),
                        observed: depth.max(stack.len()) as u64,
                        maximum: MAX_DEPTH as u64,
                    });
                }
            },
            Event::Empty(ref element) => {
                let namespace_uri = namespace_uri(&namespace)?;
                let local = decode_name(element.local_name().as_ref(), "element")?;
                if depth <= 3
                    && let Some(styles) = orientations.as_deref_mut()
                {
                    styles.record(&reader, element, depth, namespace_uri.as_deref(), &local);
                }
                if depth == 0 {
                    return invalid("chart content root cannot be empty");
                }
                if namespace_uri.as_deref() == Some(CHARTNS) && local == "chart" {
                    return invalid("chart:chart cannot be empty");
                }
                if namespace_uri.as_deref() == Some(OFFICENS) && local == "body" {
                    if depth != 1 || body_seen {
                        return invalid("misplaced or duplicate office:body");
                    }
                    body_seen = true;
                } else if namespace_uri.as_deref() == Some(OFFICENS) && local == "chart" {
                    if depth != 2 || body_depth != Some(2) || office_chart_seen {
                        return invalid("misplaced or duplicate office:chart");
                    }
                    office_chart_seen = true;
                }
                if chart_depth.is_some() {
                    let node =
                        make_node(&reader, element, namespace_uri, local, &mut element_count)?;
                    stack
                        .last_mut()
                        .ok_or_else(|| invalid_error("chart root is not active"))?
                        .children
                        .push(node);
                }
            },
            Event::End(ref element) => {
                let namespace_uri = namespace_uri(&namespace)?;
                let local = decode_name(element.local_name().as_ref(), "element")?;
                depth = depth
                    .checked_sub(1)
                    .ok_or_else(|| invalid_error("unexpected chart XML closing tag"))?;
                if chart_depth.is_some() {
                    let node = stack
                        .pop()
                        .ok_or_else(|| invalid_error("chart node stack underflow"))?;
                    if stack.is_empty() {
                        chart_complete = Some(node);
                        chart_depth = None;
                    } else {
                        stack
                            .last_mut()
                            .ok_or_else(|| invalid_error("chart parent is missing"))?
                            .children
                            .push(node);
                    }
                }
                if namespace_uri.as_deref() == Some(OFFICENS) && local == "chart" && depth == 2 {
                    office_chart_depth = None;
                } else if namespace_uri.as_deref() == Some(OFFICENS)
                    && local == "body"
                    && depth == 1
                {
                    body_depth = None;
                }
                if depth == 0 {
                    phase = RootPhase::Closed;
                }
            },
            Event::Text(ref text) if !stack.is_empty() => {
                let value = text
                    .xml_content(XmlVersion::Explicit1_0)
                    .map_err(|error| invalid_error(format!("invalid chart text: {error}")))?;
                append_text(
                    stack
                        .last_mut()
                        .ok_or_else(|| invalid_error("chart node is missing"))?,
                    &value,
                )?;
            },
            Event::CData(ref text) if !stack.is_empty() => {
                let value = text
                    .xml_content(XmlVersion::Explicit1_0)
                    .map_err(|error| invalid_error(format!("invalid chart CDATA: {error}")))?;
                append_text(
                    stack
                        .last_mut()
                        .ok_or_else(|| invalid_error("chart node is missing"))?,
                    &value,
                )?;
            },
            Event::GeneralRef(ref reference) if !stack.is_empty() => {
                let value = decode_reference(reference)?;
                append_text(
                    stack
                        .last_mut()
                        .ok_or_else(|| invalid_error("chart node is missing"))?,
                    &value,
                )?;
            },
            Event::Text(ref text) if depth == 0 && !text.iter().all(u8::is_ascii_whitespace) => {
                return invalid("text is not allowed outside the chart content root");
            },
            Event::CData(_) | Event::GeneralRef(_) if depth == 0 => {
                return invalid("content is not allowed outside the chart content root");
            },
            Event::Eof => break,
            Event::Decl(_)
            | Event::PI(_)
            | Event::DocType(_)
            | Event::Comment(_)
            | Event::Text(_)
            | Event::CData(_)
            | Event::GeneralRef(_) => {},
        }
        buffer.clear();
    }

    let root_complete = match phase {
        RootPhase::Prolog | RootPhase::Open => false,
        RootPhase::Closed => true,
    };
    if !root_complete
        || !body_seen
        || !office_chart_seen
        || body_depth.is_some()
        || office_chart_depth.is_some()
        || chart_depth.is_some()
        || !stack.is_empty()
    {
        return invalid("incomplete standalone chart structure");
    }
    chart_complete.ok_or_else(|| invalid_error("standalone chart has no chart:chart").into())
}

fn push_node(
    reader: &ResolvedReader<'_>,
    element: &quick_xml::events::BytesStart<'_>,
    namespace_uri: Option<String>,
    local_name: String,
    stack: &mut Vec<Element>,
    element_count: &mut usize,
) -> Result<()> {
    stack.push(make_node(
        reader,
        element,
        namespace_uri,
        local_name,
        element_count,
    )?);
    Ok(())
}

fn make_node(
    reader: &ResolvedReader<'_>,
    element: &quick_xml::events::BytesStart<'_>,
    resolved_namespace_uri: Option<String>,
    local_name: String,
    element_count: &mut usize,
) -> Result<Element> {
    *element_count = element_count
        .checked_add(1)
        .ok_or_else(|| invalid_error("chart element count overflow"))?;
    if *element_count > MAX_ELEMENTS {
        return invalid("chart exceeds 65536 elements");
    }
    if element.attributes().count() > MAX_ATTRIBUTES {
        return invalid("chart element exceeds 256 attributes");
    }

    let mut attributes = Vec::new();
    for raw_attribute in element.attributes() {
        let attribute = raw_attribute
            .map_err(|error| invalid_error(format!("invalid chart attribute: {error}")))?;
        if attribute.key.as_ref() == b"xmlns" || attribute.key.as_ref().starts_with(b"xmlns:") {
            continue;
        }
        let (namespace, local) = reader.resolver().resolve_attribute(attribute.key);
        let namespace_uri = namespace_uri(&namespace)?;
        let attribute_name = decode_name(local.as_ref(), "attribute")?;
        if attributes.iter().any(|existing: &Attribute| {
            existing.namespace_uri == namespace_uri && existing.local_name == attribute_name
        }) {
            return invalid(format!(
                "duplicate expanded chart attribute '{attribute_name}'"
            ));
        }
        let value = attribute
            .decoded_and_normalized_value(XmlVersion::Implicit1_0, reader.decoder())
            .map_err(|error| invalid_error(format!("invalid chart attribute value: {error}")))?
            .into_owned();
        if value.len() > MAX_ATTRIBUTE_BYTES {
            return invalid("chart attribute exceeds 1 MiB");
        }
        let value_namespace_uri = if namespace_uri.as_deref() == Some(CHARTNS)
            && attribute_name == "class"
        {
            let (value_namespace, _) = reader.resolver().resolve_element(QName(value.as_bytes()));
            match value_namespace {
                ResolveResult::Unbound => None,
                ResolveResult::Bound(Namespace(uri)) => {
                    Some(decode_name(uri, "chart class namespace URI")?)
                },
                ResolveResult::Unknown(prefix) => {
                    return invalid(format!(
                        "unknown chart class namespace prefix '{}'",
                        String::from_utf8_lossy(&prefix)
                    ));
                },
            }
        } else {
            None
        };
        attributes.push(Attribute {
            namespace_uri,
            local_name: attribute_name,
            value,
            value_namespace_uri,
        });
    }

    Ok(Element {
        namespace_uri: resolved_namespace_uri,
        local_name,
        attributes,
        text: String::new(),
        children: Vec::new(),
    })
}

fn append_text(node: &mut Element, value: &str) -> Result<()> {
    if node.text.len().saturating_add(value.len()) > MAX_TEXT_BYTES {
        return invalid("chart text node exceeds 16 MiB");
    }
    node.text.push_str(value);
    Ok(())
}

fn namespace_uri(namespace: &ResolveResult<'_>) -> Result<Option<String>> {
    match namespace {
        ResolveResult::Unbound => Ok(None),
        ResolveResult::Bound(Namespace(uri)) => decode_name(uri, "namespace URI").map(Some),
        ResolveResult::Unknown(prefix) => invalid(format!(
            "unknown chart namespace prefix '{}'",
            String::from_utf8_lossy(prefix)
        )),
    }
}

fn decode_name(bytes: &[u8], kind: &str) -> Result<String> {
    std::str::from_utf8(bytes)
        .map(str::to_string)
        .map_err(|error| invalid_error(format!("non-UTF-8 chart {kind}: {error}")))
}

fn decode_reference(reference: &BytesRef<'_>) -> Result<String> {
    if let Some(character) = reference
        .resolve_char_ref()
        .map_err(|error| invalid_error(format!("invalid chart character reference: {error}")))?
    {
        return Ok(character.to_string());
    }
    let name = reference
        .decode()
        .map_err(|error| invalid_error(format!("invalid chart entity reference: {error}")))?;
    match name.as_ref() {
        "amp" => Ok("&".to_string()),
        "lt" => Ok("<".to_string()),
        "gt" => Ok(">".to_string()),
        "quot" => Ok("\"".to_string()),
        "apos" => Ok("'".to_string()),
        _ => invalid(format!("unsupported chart entity reference '&{name};'")),
    }
}

fn invalid<T, E: From<Error>>(message: impl Into<String>) -> std::result::Result<T, E> {
    Err(E::from(invalid_error(message)))
}

fn invalid_error(message: impl Into<String>) -> Error {
    Error::InvalidFormat(message.into())
}

#[cfg(test)]
mod tests {
    use super::*;

    fn read(xml: &str) -> std::result::Result<Element, crate::Error> {
        super::read(xml, XmlStreamLimits::default())
    }

    const OFFICE: &str = "urn:oasis:names:tc:opendocument:xmlns:office:1.0";
    const CHART: &str = "urn:oasis:names:tc:opendocument:xmlns:chart:1.0";
    const TABLE: &str = "urn:oasis:names:tc:opendocument:xmlns:table:1.0";
    const TEXT: &str = "urn:oasis:names:tc:opendocument:xmlns:text:1.0";

    fn content(body: &str) -> String {
        format!(
            r#"<o:document-content xmlns:o="{OFFICE}" xmlns:c="{CHART}" xmlns:t="{TABLE}" xmlns:x="{TEXT}"><o:body><o:chart><c:chart c:class="c:bar">{body}</c:chart></o:chart></o:body></o:document-content>"#
        )
    }

    #[test]
    fn retains_namespace_aware_extension_content() -> Result<()> {
        let xml = content(
            r#"<c:title><x:p>Revenue &amp; margin</x:p></c:title><vendor:extension xmlns:vendor="urn:vendor:chart" vendor:flag="yes"><vendor:value><![CDATA[opaque <value>]]></vendor:value></vendor:extension>"#,
        );
        let chart = read(&xml)?;
        assert_eq!(chart.kind(), Kind::Chart);
        assert_eq!(chart.children_of_kind(Kind::Title).count(), 1);
        let extension = chart
            .children()
            .last()
            .ok_or_else(|| invalid_error("missing extension child"))?;
        assert_eq!(extension.namespace_uri(), Some("urn:vendor:chart"));
        assert_eq!(extension.all_text(), "opaque <value>");
        assert_eq!(
            extension.attribute(Some("urn:vendor:chart"), "flag"),
            Some("yes")
        );
        Ok(())
    }

    #[test]
    fn resolves_namespace_aliases_and_rejects_expanded_duplicates() -> Result<()> {
        let xml = format!(
            r#"<o:document-content xmlns:o="{OFFICE}" xmlns:c="{CHART}" xmlns:other="{CHART}"><o:body><o:chart><c:chart c:class="c:bar" other:class="c:line"><c:plot-area/></c:chart></o:chart></o:body></o:document-content>"#
        );
        assert!(read(&xml).is_err());

        let valid = content(
            r#"<c:plot-area table:cell-range-address="Data.A1:C4" xmlns:table="urn:oasis:names:tc:opendocument:xmlns:table:1.0"/>"#,
        );
        assert_eq!(read(&valid)?.children_of_kind(Kind::PlotArea).count(), 1);
        Ok(())
    }

    #[test]
    fn enforces_structure_depth_and_entity_rules() {
        let missing = format!(
            r#"<o:document-content xmlns:o="{OFFICE}"><o:body><o:chart/></o:body></o:document-content>"#
        );
        assert!(read(&missing).is_err());

        let nested = "<c:series>".repeat(MAX_DEPTH + 1) + &"</c:series>".repeat(MAX_DEPTH + 1);
        assert!(read(&content(&nested)).is_err());

        let unsupported = content(r"<c:title>&unknown;</c:title>");
        assert!(read(&unsupported).is_err());
    }
}
