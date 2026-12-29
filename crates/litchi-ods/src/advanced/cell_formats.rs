//! Table-cell styles (OpenDocument 1.3 Part 3 §3.15.2–3.15.3 and §17.18).

use std::collections::BTreeMap;
use std::ops::Range;

use litchi_odf_common::{Error, XmlStreamLimits, core::ResolvedReader};
use quick_xml::{
    events::Event,
    name::{Namespace, ResolveResult},
};

use super::{
    CellProperties, CellStyleNode, FO, OFFICE, STYLE, TextProperties, invalid_error,
    merge_cell_properties, merge_text_properties, parse_style_switch, push_optional_attribute,
};
use crate::model::protection::optional_attribute_resolved;

/// Additional native properties of a table-cell style, grouped by their ODF element.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
#[non_exhaustive]
pub enum CellAttribute {
    Top,
    Bottom,
    Left,
    Right,
    DiagonalDown,
    DiagonalUp,
    AlignSource,
    Shrink,
    Rotation,
    Protection,
    Align,
    Margin,
    WritingMode,
    UnderlineType,
    Strike,
    Position,
}

mod text;

use CellAttribute as A;
static ATTRIBUTES: &[(A, &str)] = &[
    (A::Top, "fo:border-top"),
    (A::Bottom, "fo:border-bottom"),
    (A::Left, "fo:border-left"),
    (A::Right, "fo:border-right"),
    (A::DiagonalDown, "style:diagonal-tl-br"),
    (A::DiagonalUp, "style:diagonal-bl-tr"),
    (A::AlignSource, "style:text-align-source"),
    (A::Shrink, "style:shrink-to-fit"),
    (A::Rotation, "style:rotation-angle"),
    (A::Protection, "style:cell-protect"),
    (A::Align, "fo:text-align"),
    (A::Margin, "fo:margin-left"),
    (A::WritingMode, "style:writing-mode"),
    (A::UnderlineType, "style:text-underline-type"),
    (A::Strike, "style:text-line-through-style"),
    (A::Position, "style:text-position"),
];

fn group(key: A) -> &'static [u8] {
    match key {
        A::Align | A::Margin | A::WritingMode => b"paragraph-properties",
        A::UnderlineType | A::Strike | A::Position => b"text-properties",
        _ => b"table-cell-properties",
    }
}

fn lookup(attrs: &[(A, String)], key: A) -> Option<&str> {
    attrs.iter().find(|a| a.0 == key).map(|a| a.1.as_str())
}

pub(super) fn markup(
    node: &CellStyleNode,
    padding: &str,
    attrs: &[(A, String)],
) -> litchi_core::Result<String> {
    let mut output = super::cell_style_open(node)?;
    let mut cell = padding.to_owned();
    let mut para = String::new();
    let mut text = String::new();
    for &(key, name) in ATTRIBUTES {
        let target = match group(key) {
            b"paragraph-properties" => &mut para,
            b"text-properties" => &mut text,
            _ => &mut cell,
        };
        push_optional_attribute(target, name, lookup(attrs, key));
    }
    super::write_cell_properties(&mut output, &node.cell, &cell)?;
    if !para.is_empty() {
        output.push_str("<style:paragraph-properties");
        output.push_str(&para);
        output.push_str("/>");
    }
    super::write_text_attributes(&mut output, &node.text, &text)?;
    output.push_str("</style:style>");
    Ok(output)
}

#[derive(Debug)]
struct Style {
    node: CellStyleNode,
    attrs: Vec<(A, String)>,
    parent: Option<usize>,
    other_underline: bool,
    maps: Range<usize>,
    padding: String,
    range: Range<usize>,
}

impl Style {
    fn ordinary(&self, xml: &str) -> Option<String> {
        if self.maps.is_empty() {
            return None;
        }
        Some(
            [
                xml.get(self.range.start..self.maps.start)?,
                xml.get(self.maps.end..self.range.end)?,
            ]
            .concat(),
        )
    }

    // When deriving a new base, leave the projection to the sheet rules.
    // Never let a mapped style match an unrelated cell in the reuse search.
    // Calc normally binds the style and fo prefixes at the root and
    // serializes a style with no properties as an empty element.
    fn reproducible(&self, xml: &str, base: bool) -> litchi_core::Result<bool> {
        let Some(source) = xml.get(self.range.clone()) else {
            return Ok(false);
        };
        let stripped;
        let source = if base && let Some(ordinary) = self.ordinary(xml) {
            stripped = ordinary;
            &stripped
        } else {
            source
        };
        let mut authored = markup(&self.node, &self.padding, &self.attrs)?;
        if self.node.text.font_family.is_some() && !source.contains(" style:font-name=") {
            // Older versions wrote only the family.
            if let Some((before, rest)) = authored.split_once(" style:font-name=\"")
                && let Some((_, after)) = rest.split_once('"')
            {
                authored = [before, after].concat();
            }
        }
        if source == authored {
            return Ok(true);
        }
        let Some(rest) = source.strip_prefix("<style:style style:name=") else {
            return Ok(false);
        };
        let Some((_, body)) = authored.split_once(" style:name=") else {
            return Ok(false);
        };
        Ok(rest == body
            || rest
                .strip_suffix("/>")
                .is_some_and(|attrs| body.strip_suffix("></style:style>") == Some(attrs)))
    }
}

// Translate only formats representable by a single ODF data style.
static CODES: &[&str] = &[
    "0",
    "0.0",
    "0.00",
    "0.000",
    "#,##0",
    "#,##0.00",
    "0%",
    "0.0%",
    "0.00%",
    "yyyy-mm-dd",
    "hh:mm:ss",
    "@",
    "yyyy-mm-dd hh:mm:ss",
];

fn data_markup(name: &str, code: &str) -> litchi_core::Result<String> {
    use super::{DataStyleNode, NUMBER};
    let name = name.to_owned();
    let decimal_places =
        u8::try_from(code.matches('0').count().saturating_sub(1)).unwrap_or_default();
    match code {
        "@" => Ok(format!(
            r#"<number:text-style xmlns:number="{NUMBER}" xmlns:style="{STYLE}" style:name="{name}"><number:text-content/></number:text-style>"#
        )),
        "yyyy-mm-dd" => super::data_style_markup(&DataStyleNode::Date { name }),
        "yyyy-mm-dd hh:mm:ss" => {
            let mut date = super::data_style_markup(&DataStyleNode::Date { name })?;
            date.insert_str(date.len() - "</number:date-style>".len(),
                r#"<number:text xml:space="preserve"> </number:text><number:hours number:style="long"/><number:text>:</number:text><number:minutes number:style="long"/><number:text>:</number:text><number:seconds number:style="long"/>"#);
            Ok(date)
        },
        "hh:mm:ss" => super::data_style_markup(&DataStyleNode::Time {
            name,
            decimal_places: 0,
        }),
        _ if code.ends_with('%') => super::data_style_markup(&DataStyleNode::Percentage {
            name,
            decimal_places,
            min_integer_digits: 1,
        }),
        _ => super::decimal_markup(
            &super::NumberStyleNode {
                name,
                decimal_places,
                min_integer_digits: 1,
                prefix: None,
                suffix: None,
            },
            code.starts_with('#'),
        ),
    }
}

/// Common and automatic cell styles, indexed by ODF name.
#[derive(Debug, Default)]
pub struct CellFormats {
    automatic: BTreeMap<String, usize>,
    common: BTreeMap<String, usize>,
    styles: Vec<Style>,
    numbers: BTreeMap<String, Option<&'static str>>,
}

/// A cell style and its indexed inheritance chain.
#[derive(Clone, Copy, Debug)]
pub struct CellFormatRef<'a> {
    formats: &'a CellFormats,
    first: &'a Style,
}

impl<'a> CellFormatRef<'a> {
    fn styles(self) -> impl Iterator<Item = &'a Style> {
        let styles = &self.formats.styles;
        // Bound malformed cycles by the size of the catalog.
        std::iter::successors(Some(self.first), move |s| Some(&styles[s.parent?]))
            .take(styles.len())
    }

    /// The selected style and its parents, nearest first.
    pub fn lineage(self) -> impl Iterator<Item = &'a CellStyleNode> {
        self.styles().map(|s| &s.node)
    }

    /// The effective value, including a border shorthand for individual edges.
    pub fn attribute(self, key: CellAttribute) -> Option<&'a str> {
        self.styles().find_map(|style| {
            lookup(&style.attrs, key).or(match key {
                A::Top | A::Bottom | A::Left | A::Right => style.node.cell.border.as_deref(),
                _ => None,
            })
        })
    }

    /// Spreadsheet format code for a recognized generated ODF data style.
    pub fn number_format(self) -> Option<&'static str> {
        let data = self.lineage().find_map(|s| s.data_style.as_ref())?;
        *self.formats.numbers.get(data)?
    }

    /// Whether the style declares properties beyond basic font, fill and wrapping.
    pub fn has_extended_properties(self) -> bool {
        self.has_extended_properties_except(None)
    }

    /// Ignore a data style reproduced by the cell's type during replay.
    #[doc(hidden)]
    pub fn has_extended_properties_except(self, code: Option<&str>) -> bool {
        let restored = code.is_some() && code == self.number_format();
        self.styles().any(|s| {
            !s.attrs.is_empty()
                || s.other_underline
                || s.node.text.underline.is_some()
                || s.node.cell.border.is_some()
                || s.node.cell.vertical_align.is_some()
                || (!restored && s.node.data_style.is_some())
        })
    }

    /// Whether this style or a parent carries a conditional map.
    pub fn has_maps(self) -> bool {
        self.styles().any(|s| !s.maps.is_empty())
    }

    /// An explicit non-solid pattern masks any inherited solid underline.
    pub fn solid_underline(self) -> Option<bool> {
        self.styles()
            .find(|s| s.other_underline || s.node.text.underline.is_some())?
            .node
            .text
            .underline
    }
}

impl CellFormats {
    /// Read the style header of one content part.
    ///
    /// # Errors
    /// Returns an error for invalid XML, duplicate styles or exceeded limits.
    pub fn parse(xml: &str, limits: XmlStreamLimits) -> Result<Self, Error> {
        Self::read(xml, None, limits)
    }

    /// Read common and automatic styles, stopping at the spreadsheet body.
    ///
    /// # Errors
    /// Returns an error for malformed style declarations or exceeded limits.
    pub fn read(xml: &str, common: Option<&str>, limits: XmlStreamLimits) -> Result<Self, Error> {
        let mut formats = Self::default();
        if let Some(common) = common {
            formats.collect_package_cell_styles(common, limits, None)?;
        }
        formats.collect_package_cell_styles(xml, limits, None)?;
        formats.link_parents();
        Ok(formats)
    }

    /// Read a single automatic or common style and its named parent for a point lookup.
    /// Returns `None` when the full catalog is needed, including for custom
    /// limits, local namespace declarations and longer inheritance chains.
    pub fn selected(
        xml: &str,
        common: Option<&str>,
        limits: XmlStreamLimits,
        name: &str,
    ) -> Option<Self> {
        if limits != XmlStreamLimits::owner_default_value() {
            return None;
        }
        let mut styles = Self::default();
        styles
            .collect_package_cell_styles(xml, limits, Some(name))
            .ok()?;
        if styles.styles.is_empty() {
            styles
                .collect_package_cell_styles(common?, limits, Some(name))
                .ok()?;
        }
        let child = styles.styles.first()?;
        if let Some(parent) = child.node.parent.clone() {
            styles
                .collect_package_cell_styles(common?, limits, Some(&parent))
                .ok()?;
            if styles.styles.get(1)?.node.parent.is_some() {
                return None;
            }
        }
        // Only the first data style in the lineage is effective. Its
        // declaration may follow the cell style, or live in styles.xml.
        if let Some(data) = styles
            .styles
            .iter()
            .find_map(|s| s.node.data_style.as_deref())
            && !styles.numbers.contains_key(data)
            && (data.starts_with("LitchiNumber")
                || text::candidate(xml, data)
                || common.is_some_and(|part| text::candidate(part, data)))
        {
            return None;
        }
        styles.link_parents();
        Some(styles)
    }

    /// Name of the first declaration in a point lookup.
    pub fn selected_name(&self) -> Option<&str> {
        self.styles.first().map(|s| s.node.name.as_str())
    }

    // This scanner is shared by Package::effective_cell_style and the
    // property adapter. Column defaults come from the worksheet index.
    fn collect_package_cell_styles(
        &mut self,
        xml: &str,
        limits: XmlStreamLimits,
        selected: Option<&str>,
    ) -> Result<(), Error> {
        let mut reader = ResolvedReader::from_xml_document(xml, limits)?;
        let mut search = quick_xml::Reader::from_str(xml);
        let mut bindings = quick_xml::name::NamespaceResolver::default();
        let mut depth = 0usize;
        let mut family = None;
        let mut styles_part = false;
        let mut current = false;
        let mut plain_text = None;
        let offset = |pos| {
            usize::try_from(pos).map_err(|_| invalid_error("ODS style offset overflows usize"))
        };
        loop {
            let (at, after, office, style, event, resolver) = if let Some(name) = selected {
                // Only the named declaration needs attribute decoding. On
                // simple producer XML all bindings are on the root. Defer
                // any other shape to the bounded namespace reader.
                let at = search.buffer_position();
                let event = search
                    .read_event()
                    .map_err(|_| invalid_error("invalid style XML"))?;
                // Stop speculative work on a large or deeply nested prelude.
                // The normal reader still applies the owner's full limits.
                if search.buffer_position() > 128 * 1024 || depth > 64 {
                    return Err(invalid_error("use the full style catalog").into());
                }
                let (office, style) = match &event {
                    Event::Start(tag) | Event::Empty(tag) => {
                        let relevant = depth <= 1
                            || (depth == 2
                                && family.is_some()
                                && tag.local_name().as_ref() == b"style"
                                && tag.attributes().with_checks(false).any(|a| {
                                    a.is_ok_and(|a| {
                                        a.key.local_name().as_ref() == b"name"
                                            && (a.value.as_ref() == name.as_bytes()
                                                || a.value.contains(&b'&'))
                                    })
                                }))
                            || (depth == 3 && current);
                        if !relevant {
                            // Calc usually declares the plain Text format before
                            // its cell styles. Remember its tag, delaying the
                            // name lookup until the selected cell refers to it.
                            if depth == 2
                                && family.is_some()
                                && tag.name().as_ref() == b"number:text-style"
                                && xml.as_bytes()[offset(search.buffer_position())?..]
                                    .starts_with(b"<number:text-content/></number:text-style>")
                                && !tag.windows(5).any(|w| w == b"xmlns")
                                && bindings.resolve_element(tag.name()).0
                                    == ResolveResult::Bound(Namespace(super::NUMBER.as_bytes()))
                            {
                                plain_text = Some(tag.clone());
                            }
                            depth += usize::from(matches!(event, Event::Start(_)));
                            continue;
                        }
                        if depth == 0 {
                            if tag.contains(&b'&') || bindings.push(tag).is_err() {
                                return Err(invalid_error("complex style namespaces").into());
                            }
                        } else if tag.windows(5).any(|w| w == b"xmlns") {
                            return Err(invalid_error("local style namespaces").into());
                        }
                        let (ns, _) = bindings.resolve_element(tag.name());
                        (
                            ns == ResolveResult::Bound(Namespace(OFFICE.as_bytes())),
                            ns == ResolveResult::Bound(Namespace(STYLE.as_bytes())),
                        )
                    },
                    _ => (false, false),
                };
                (
                    at,
                    search.buffer_position(),
                    office,
                    style,
                    event,
                    &bindings,
                )
            } else {
                let at = reader.buffer_position();
                let (ns, event) = reader.read_resolved_event()?;
                let office = ns == ResolveResult::Bound(Namespace(OFFICE.as_bytes()));
                let style = ns == ResolveResult::Bound(Namespace(STYLE.as_bytes()));
                (
                    at,
                    reader.buffer_position(),
                    office,
                    style,
                    event,
                    reader.resolver(),
                )
            };
            let open = matches!(event, Event::Start(_));
            match event {
                Event::Start(tag) | Event::Empty(tag) => {
                    let get = |uri: &str, name: &[u8]| {
                        optional_attribute_resolved(
                            resolver,
                            reader.decoder(),
                            &tag,
                            uri.as_bytes(),
                            name,
                        )
                    };
                    let local = tag.local_name();
                    let local = local.as_ref();
                    if office && depth == 0 {
                        styles_part = local == b"document-styles";
                    } else if office && depth == 1 {
                        if local == b"body" || local == b"master-styles" {
                            break;
                        }
                        family = match local {
                            b"automatic-styles" if open && !styles_part => Some(true),
                            b"styles" if open => Some(false),
                            _ => None,
                        };
                    } else if depth == 2
                        && family.is_some()
                        && local.ends_with(b"-style")
                        && resolver.resolve_element(tag.name()).0
                            == ResolveResult::Bound(Namespace(super::NUMBER.as_bytes()))
                        && let Some(name) = get(STYLE, b"name")?
                        && (local == b"text-style" || name.starts_with("LitchiNumber"))
                    {
                        if local == b"text-style" {
                            // Point lookups skip data styles. Only the full reader reaches this branch.
                            let code = if open { text::read(&mut reader)? } else { None };
                            self.numbers.insert(name, code);
                            continue;
                        } else {
                            // The name narrows the candidate. Verify the definition before reporting a code.
                            let start = offset(at)?;
                            let code = name
                                .strip_prefix("LitchiNumber")
                                .and_then(|v| v.split_once('_'))
                                .and_then(|(n, _)| CODES.get(n.parse::<usize>().ok()?))
                                .copied()
                                .filter(|code| {
                                    data_markup(&name, code)
                                        .is_ok_and(|markup| xml[start..].starts_with(&markup))
                                });
                            self.numbers.insert(name, code);
                        }
                    } else if depth == 2
                        && style
                        && local == b"style"
                        && let Some(automatic) = family
                        && get(STYLE, b"family")?.as_deref() == Some("table-cell")
                    {
                        let name = get(STYLE, b"name")?.ok_or_else(|| {
                            invalid_error("ODS package table-cell style has no name")
                        })?;
                        if let Some(wanted) = selected
                            && (wanted != name || automatic == styles_part)
                        {
                            return Err(invalid_error("ambiguous style reference").into());
                        }
                        let index = if automatic {
                            &mut self.automatic
                        } else {
                            &mut self.common
                        };
                        if index.insert(name.clone(), self.styles.len()).is_some() {
                            return Err(invalid_error("duplicate ODS cell style").into());
                        }
                        let node = CellStyleNode {
                            name,
                            parent: get(STYLE, b"parent-style-name")?,
                            data_style: get(STYLE, b"data-style-name")?,
                            cell: CellProperties::default(),
                            text: TextProperties::default(),
                        };
                        if let Some(tag) = &plain_text
                            && let Some(data) = &node.data_style
                            && optional_attribute_resolved(
                                resolver,
                                reader.decoder(),
                                tag,
                                STYLE.as_bytes(),
                                b"name",
                            )?
                            .as_ref()
                                == Some(data)
                        {
                            self.numbers.insert(data.clone(), Some("@"));
                        }
                        self.styles.push(Style {
                            node,
                            attrs: Vec::new(),
                            parent: None,
                            other_underline: false,
                            maps: 0..0,
                            padding: String::new(),
                            range: offset(at)?..offset(after)?,
                        });
                        current = open;
                        if selected.is_some() && !open {
                            break;
                        }
                    } else if current
                        && style
                        && depth == 3
                        && let Some(entry) = self.styles.last_mut()
                    {
                        for &(key, qname) in ATTRIBUTES {
                            if group(key) != local {
                                continue;
                            }
                            let (uri, name) = match qname.strip_prefix("fo:") {
                                Some(name) => (FO, name),
                                None => (STYLE, &qname[6..]),
                            };
                            if tag.windows(name.len()).any(|w| w == name.as_bytes())
                                && let Some(value) = get(uri, name.as_bytes())?
                            {
                                entry.attrs.push((key, value));
                            }
                        }
                        match local {
                            b"map"
                                if get(STYLE, b"condition")?.is_some_and(|s| {
                                    super::sheet_features::maps::condition(&s).is_some()
                                }) && get(STYLE, b"apply-style-name")?.is_some() =>
                            {
                                let start = offset(at)?;
                                if entry.maps.is_empty() {
                                    entry.maps = start..start;
                                }
                                if entry.maps.end == start {
                                    entry.maps.end = offset(after)?;
                                }
                            },
                            b"table-cell-properties" => {
                                let cell = &mut entry.node.cell;
                                cell.background = get(FO, b"background-color")?;
                                cell.wrap = parse_style_switch(
                                    get(FO, b"wrap-option")?.as_deref(),
                                    "wrap",
                                    "no-wrap",
                                );
                                cell.vertical_align = get(STYLE, b"vertical-align")?;
                                cell.horizontal_align = get(FO, b"text-align")?;
                                cell.border = get(FO, b"border")?;
                                for key in [
                                    "fo:padding",
                                    "fo:padding-bottom",
                                    "fo:padding-left",
                                    "fo:padding-right",
                                    "fo:padding-top",
                                ] {
                                    push_optional_attribute(
                                        &mut entry.padding,
                                        key,
                                        get(FO, &key.as_bytes()[3..])?.as_deref(),
                                    );
                                }
                            },
                            b"text-properties" => {
                                let text = &mut entry.node.text;
                                for attr in tag.attributes().with_checks(false) {
                                    let attr =
                                        attr.map_err(|_| invalid_error("invalid style attribute"))?;
                                    let (ns, key) = resolver.resolve_attribute(attr.key);
                                    let fo = ns == ResolveResult::Bound(Namespace(FO.as_bytes()));
                                    let style =
                                        ns == ResolveResult::Bound(Namespace(STYLE.as_bytes()));
                                    let value = attr
                                        .decoded_and_normalized_value(
                                            quick_xml::XmlVersion::Implicit1_0,
                                            reader.decoder(),
                                        )
                                        .map_err(|_| invalid_error("invalid style attribute"))?;
                                    match key.as_ref() {
                                        b"font-weight" if fo => {
                                            text.bold =
                                                parse_style_switch(Some(&value), "bold", "normal")
                                                    .or_else(|| {
                                                        value.parse::<u16>().ok().map(|w| w >= 600)
                                                    })
                                        },
                                        b"font-style" if fo => {
                                            text.italic =
                                                parse_style_switch(Some(&value), "italic", "normal")
                                        },
                                        b"text-underline-style" if style => {
                                            text.underline =
                                                parse_style_switch(Some(&value), "solid", "none");
                                            entry.other_underline = text.underline.is_none();
                                        },
                                        b"color" if fo => text.color = Some(value.into_owned()),
                                        b"font-family" if fo => {
                                            text.font_family = Some(value.into_owned())
                                        },
                                        b"font-name" if style && text.font_family.is_none() => {
                                            text.font_family = Some(value.into_owned())
                                        },
                                        b"font-size" if fo => {
                                            text.font_size_pt =
                                                if let Some(n) = value.strip_suffix("pt") {
                                                    n.parse::<f64>().ok()
                                                } else {
                                                    super::sheet_features::length_cm(&value)
                                                        .map(|cm| cm * 72.0 / 2.54)
                                                }
                                                .filter(|v| v.is_finite() && *v > 0.);
                                        },
                                        _ => {},
                                    }
                                }
                            },
                            _ => {},
                        }
                    }
                    depth += usize::from(open);
                },
                Event::End(close) => {
                    depth = depth
                        .checked_sub(1)
                        .ok_or_else(|| invalid_error("unexpected style close"))?;
                    if depth == 3
                        && current
                        && close.local_name().as_ref() == b"map"
                        && let Some(entry) = self.styles.last_mut()
                        && entry.maps.end == offset(at)?
                    {
                        entry.maps.end = offset(after)?;
                    }
                    if depth == 2
                        && current
                        && let Some(entry) = self.styles.last_mut()
                    {
                        entry.range.end = offset(after)?;
                        current = false;
                        if selected.is_some() {
                            break;
                        }
                    }
                    if depth == 1 {
                        family = None;
                    }
                },
                Event::Eof if current => {
                    return Err(invalid_error("incomplete ODS cell style").into());
                },
                Event::Eof => break,
                _ => {},
            }
        }
        Ok(())
    }

    fn link_parents(&mut self) {
        for style in &mut self.styles {
            if let Some(name) = &style.node.parent {
                style.parent = self
                    .common
                    .get(name)
                    .or_else(|| self.automatic.get(name))
                    .copied();
            }
        }
    }

    pub(crate) fn keep_producer_maps(&mut self) {
        for style in &mut self.styles {
            style.maps = 0..0;
        }
    }

    /// Test whether direct cell styles differ only in their conditional maps.
    /// The same ordinary formatting can be changed as a single range.
    pub fn same_base(&self, xml: &str, a: Option<&str>, b: Option<&str>) -> bool {
        if ![a, b]
            .into_iter()
            .flatten()
            .any(|name| self.resolve(name).is_some_and(CellFormatRef::has_maps))
        {
            return false;
        }
        let ordinary = |name: Option<&str>| {
            use super::sheet_features::maps;
            let name = name.unwrap_or_default();
            let Some(&i) = self.automatic.get(name) else {
                return Some(maps::plain(name));
            };
            let source = xml.get(self.styles[i].range.clone())?;
            maps::meaning(source, &Default::default())
                .ok()
                .map(|(key, _)| key)
        };
        ordinary(a).is_some_and(|x| ordinary(b).as_ref() == Some(&x))
    }

    /// Resolve a style once for a sequence of property reads.
    pub fn resolve(&self, name: &str) -> Option<CellFormatRef<'_>> {
        let i = self.automatic.get(name).or_else(|| self.common.get(name))?;
        Some(CellFormatRef {
            formats: self,
            first: &self.styles[*i],
        })
    }

    /// Spreadsheet format code for a recognized generated ODF data style.
    pub fn number_format(&self, name: &str) -> Option<&'static str> {
        self.resolve(name)?.number_format()
    }

    /// Direct cell style, with automatic styles taking precedence.
    pub fn get(&self, name: &str) -> Option<&CellStyleNode> {
        Some(&self.resolve(name)?.first.node)
    }

    /// The selected style and its parents, nearest first.
    pub fn lineage(&self, name: &str) -> impl Iterator<Item = &CellStyleNode> {
        self.resolve(name)
            .into_iter()
            .flat_map(CellFormatRef::lineage)
    }

    /// Effective native attribute, with a border shorthand applying to each edge.
    pub fn attribute(&self, name: &str, key: CellAttribute) -> Option<&str> {
        self.resolve(name)?.attribute(key)
    }

    // An explicit style assignment must resolve every reference. Keep the
    // same automatic-style precedence as Package::effective_cell_style.
    pub(crate) fn checked_lineage(&self, name: &str) -> litchi_core::Result<Vec<&CellStyleNode>> {
        super::validate_token(name, "effective cell style name")?;
        let mut lineage = Vec::new();
        let mut current = Some(name);
        while let Some(selected) = current {
            let style = self.get(selected).ok_or_else(|| {
                invalid_error(format!("ODS package cell style '{selected}' was not found"))
            })?;
            if lineage.len() == self.styles.len() {
                return super::invalid("ODS package cell style inheritance is cyclic");
            }
            lineage.push(style);
            current = style.parent.as_deref();
        }
        Ok(lineage)
    }

    pub(crate) fn accepts_date_format(&self, xml: &str, name: &str) -> litchi_core::Result<bool> {
        let Some(style) = self.resolve(name) else {
            return Ok(false);
        };
        if style.has_maps() || style.lineage().any(|s| s.data_style.is_some()) {
            return Ok(false);
        }
        Ok(!self.automatic.contains_key(name) || style.first.reproducible(xml, true)?)
    }

    pub(crate) fn derive(
        &self,
        xml: &str,
        base: Option<&str>,
        cell: &CellProperties,
        text: &TextProperties,
        changes: &[(A, String)],
        number_format: Option<&str>,
    ) -> litchi_core::Result<(String, Option<String>)> {
        super::validate_cell_properties(cell)?;
        super::validate_text_properties(text)?;
        let mut node = CellStyleNode {
            name: String::new(),
            parent: None,
            data_style: None,
            cell: CellProperties::default(),
            text: TextProperties::default(),
        };
        let mut inherited = &[][..];
        let mut padding = "";
        if let Some(name) = base {
            if let Some(&i) = self.automatic.get(name) {
                let base = &self.styles[i];
                if !base.reproducible(xml, true)? {
                    return super::refuse_style_replacement("unmodeled automatic cell style");
                }
                node = base.node.clone();
                padding = &base.padding;
                inherited = &base.attrs;
            } else if self.common.contains_key(name) {
                node.parent = Some(name.to_owned());
            } else {
                return super::refuse_style_replacement("unresolved cell style");
            }
        } else if self.common.contains_key("Default") {
            node.parent = Some("Default".to_owned());
        }
        let mut data = String::new();
        if let Some(code) = number_format {
            let index = CODES
                .iter()
                .position(|s| s.eq_ignore_ascii_case(code))
                .ok_or_else(|| invalid_error("unsupported ODS number format"))?;
            for i in 1..=self.numbers.len() + 1 {
                let name = format!("LitchiNumber{index}_{i}");
                match self.numbers.get(&name) {
                    Some(Some(held)) if *held == CODES[index] => {},
                    Some(_) => continue,
                    None => data = data_markup(&name, CODES[index])?,
                }
                node.data_style = Some(name);
                break;
            }
        }
        // Expand a shorthand only when writing individual edges. An inherited
        // shorthand remains on the parent unless the direct edges override it.
        let side = |key| matches!(key, A::Top | A::Bottom | A::Left | A::Right);
        let border = if changes.iter().any(|a| side(a.0)) {
            node.cell.border.take()
        } else {
            None
        };
        let mut attrs = Vec::new();
        for &(key, _) in ATTRIBUTES {
            let value = if let Some(value) = lookup(changes, key) {
                super::validate_token(value, "cell attribute")?;
                Some(value)
            } else if cell.border.is_some() && side(key) {
                None
            } else {
                lookup(inherited, key).or_else(|| border.as_deref().filter(|_| side(key)))
            };
            if let Some(value) = value {
                attrs.push((key, value.to_owned()));
            }
        }
        merge_cell_properties(&mut node.cell, cell);
        merge_text_properties(&mut node.text, text);
        for &i in self.automatic.values() {
            let held = &self.styles[i];
            if held.node.cell == node.cell
                && held.node.text == node.text
                && held.node.parent == node.parent
                && held.node.data_style == node.data_style
                && held.padding == padding
                && held.attrs == attrs
                && held.reproducible(xml, false)?
            {
                return Ok((held.node.name.clone(), None));
            }
        }
        for i in 1..=self.styles.len() + 1 {
            node.name = format!("LitchiCell{i}");
            if self.get(&node.name).is_none() {
                break;
            }
        }
        data.push_str(&markup(&node, padding, &attrs)?);
        Ok((node.name, Some(data)))
    }
}

#[test]
fn point_lookup_finds_common_styles_without_masking_escaped_automatic_names() {
    let limits = XmlStreamLimits::owner_default_value();
    let common = format!(
        r#"<o:document-styles xmlns:o="{OFFICE}" xmlns:s="{STYLE}"><o:styles><s:style s:family="table-cell" s:name="Default"/></o:styles></o:document-styles>"#
    );
    let content = |name: &str| {
        format!(
            r#"<o:document-content xmlns:o="{OFFICE}" xmlns:s="{STYLE}"><o:automatic-styles><s:style s:family="table-cell" s:name="{name}"/></o:automatic-styles><o:body/></o:document-content>"#
        )
    };
    let lookup =
        |name: &str| CellFormats::selected(&content(name), Some(&common), limits, "Default");
    assert!(lookup("ce1").is_some_and(|v| v.common.contains_key("Default")));
    assert!(lookup("Def&#97;ult").is_some_and(|v| v.automatic.contains_key("Default")));
}

#[test]
fn automatic_cell_style_can_use_a_common_text_data_style() -> Result<(), Error> {
    let limits = XmlStreamLimits::owner_default_value();
    let common = format!(
        r#"<o:document-styles xmlns:o="{OFFICE}" xmlns:s="{STYLE}" xmlns:n="{}"><o:styles><n:text-style s:name="N30"><n:text-content/></n:text-style></o:styles></o:document-styles>"#,
        super::NUMBER
    );
    let content = format!(
        r#"<o:document-content xmlns:o="{OFFICE}" xmlns:s="{STYLE}"><o:automatic-styles><s:style s:family="table-cell" s:name="ce3" s:data-style-name="N30"/></o:automatic-styles><o:body/></o:document-content>"#
    );
    let styles = match CellFormats::selected(&content, Some(&common), limits, "ce3") {
        Some(styles) => styles,
        None => CellFormats::read(&content, Some(&common), limits)?,
    };
    assert_eq!(styles.number_format("ce3"), Some("@"));
    Ok(())
}

#[cfg(test)]
mod text_tests;
