//! Automatic text and paragraph styles of `content.xml`, and the character
//! formatting edits that derive new ones.
//!
//! Character formatting in a presentation lives in automatic styles
//! (`office:automatic-styles`): a `text:span` names a `text`-family style,
//! a `text:p` a `paragraph`-family style, and either style's
//! `style:text-properties` holds the bold, italic, underline, size, colour
//! and font. The scene indexes those styles once while it scans; a
//! [`TextPropertyUpdate`] never changes a style other markup may share, it
//! derives a new automatic style from the node's own and points the node at
//! it.

use std::ops::Range;

mod text;
pub(super) use text::StyleChanges;
pub use text::{Strike, TextAttribute, TextProperties, TextPropertyUpdate};

use litchi_core::{Error, Result};
use litchi_odf_common::drawing::GraphicAttribute;
use litchi_odf_common::value::{LengthOrPercent, RGBColor, TextAlign, parse_color};

// Keep construction of a qualified override shared across text,
// drawing and page styles.
#[inline(never)]
pub(super) fn push_property(
    out: &mut Vec<(String, Option<String>)>,
    prefix: &str,
    local: &str,
    value: Option<&str>,
) {
    out.push((format!("{prefix}:{local}"), value.map(str::to_owned)));
}

/// One `style:style` of `office:automatic-styles` in `content.xml`.
#[derive(Debug, Clone, PartialEq, Eq)]
pub struct AutomaticStyle {
    pub(crate) range: Range<usize>,
    pub(crate) start_tag: Range<usize>,
    pub(crate) empty: bool,
    pub(crate) name: String,
    pub(crate) family: String,
    pub(crate) parent: Option<String>,
    /// The start tag of the style's `style:text-properties`.
    pub(crate) text_tag: Option<Range<usize>>,
    pub(crate) paragraph_tag: Option<Range<usize>>,
    /// Where a new `style:text-properties` child goes: after the last
    /// other properties child, or after the start tag.
    pub(crate) text_insertion: usize,
    pub(crate) text: TextProperties,
    /// A read-only projection of an aliased drawing properties tag.
    pub(crate) projected: Option<Box<str>>,
    /// Local draw:stroke. A missing mode can inherit a named dash.
    stroke: Option<bool>,
    // Any explicit fill, including none, ends inheritance.
    fill: Option<GraphicAttribute>,
    // Dash, start/end markers, shadow and stroke transparency. Explicit
    // defaults override inherited effects independently.
    decorations: [Option<bool>; 5],
    cell_solid: Option<bool>,
    cell_color: Option<RGBColor>,
    cell_background: Option<Option<RGBColor>>,
    /// Local paragraph formatting is separate from style:text-properties.
    pub(crate) paragraph_align: Option<TextAlign>,
}

impl AutomaticStyle {
    /// The bytes of the whole element.
    #[must_use]
    pub fn range(&self) -> Range<usize> {
        self.range.clone()
    }

    /// `style:name`.
    #[must_use]
    pub fn name(&self) -> &str {
        &self.name
    }

    /// `style:family` (`text`, `paragraph`, `graphic`, ...).
    #[must_use]
    pub fn family(&self) -> &str {
        &self.family
    }

    /// `style:parent-style-name`.
    #[must_use]
    pub fn parent(&self) -> Option<&str> {
        self.parent.as_deref()
    }

    /// The character properties the style sets locally.
    #[must_use]
    pub fn text_properties(&self) -> &TextProperties {
        &self.text
    }
}

/// The automatic styles of one presentation body, from
/// [`super::Scene::automatic_styles`].
#[derive(Debug, Clone, Default, PartialEq, Eq)]
pub struct AutomaticStyles {
    pub(crate) styles: Vec<AutomaticStyle>,
    pub(crate) tags: litchi_odf_common::drawing::style::StyleTags,
    /// Positions into `styles`, sorted by family and name.
    pub(crate) order: Vec<usize>,
}

impl AutomaticStyles {
    /// Whether any style has connector effects that cannot be replayed.
    #[must_use]
    pub fn has_connector_decorations(&self) -> bool {
        self.styles
            .iter()
            .any(|s| s.decorations.contains(&Some(true)))
    }

    /// The styles, in document order.
    #[must_use]
    pub fn as_slice(&self) -> &[AutomaticStyle] {
        &self.styles
    }

    /// The style of `family` (`text`, `paragraph`, ...) named `name`.
    #[must_use]
    pub fn get(&self, family: &str, name: &str) -> Option<&AutomaticStyle> {
        let found = self
            .order
            .binary_search_by(|&index| {
                let style = &self.styles[index];
                (style.family.as_str(), style.name.as_str()).cmp(&(family, name))
            })
            .ok()?;
        self.styles.get(self.order[found])
    }

    /// The character properties a paragraph's automatic style sets locally
    /// (`None` when its style is a common style or absent).
    #[must_use]
    pub fn paragraph_text_properties(
        &self,
        paragraph: &super::Paragraph,
    ) -> Option<&TextProperties> {
        Some(
            self.get("paragraph", paragraph.style_name()?)?
                .text_properties(),
        )
    }

    /// The character properties a span's automatic style sets locally.
    #[must_use]
    pub fn run_text_properties(&self, run: &super::Run) -> Option<&TextProperties> {
        if run.kind() != super::RunKind::Span {
            return None;
        }
        Some(self.get("text", run.style_name()?)?.text_properties())
    }

    /// The character properties the style `family`/`name` resolves to:
    /// its own, then those of its parents through
    /// `style:parent-style-name` (an automatic style's parent is looked up
    /// here, then in `common`), then the family's default style
    /// (`style:default-style`). A missing parent ends the chain, and a
    /// cycle is cut after 32 styles.
    #[must_use]
    pub fn resolve(
        &self,
        common: &CommonStyles,
        family: &str,
        name: Option<&str>,
    ) -> TextProperties {
        let mut resolved = TextProperties::default();
        for style in self.chain(common, family, name) {
            resolved.inherit(&style.text);
            resolved.align = resolved.align.or(style.paragraph_align);
        }
        resolved
    }

    // Only the first part of the chain may refer to automatic styles.
    fn chain<'a>(
        &'a self,
        common: &'a CommonStyles,
        family: &'a str,
        mut next: Option<&'a str>,
    ) -> impl Iterator<Item = &'a AutomaticStyle> {
        let mut automatic = true;
        std::iter::from_fn(move || {
            let name = next.take()?;
            let local = if automatic {
                self.get(family, name)
            } else {
                None
            };
            automatic = local.is_some();
            let style = local.or_else(|| common.styles.get(family, name))?;
            next = style.parent();
            Some(style)
        })
        .take(32)
        .chain(common.styles.get(family, ""))
    }

    // Impress paint takes precedence over a background at the same level.
    // Paint mode and colour may be supplied by different parents.
    pub(super) fn cell_fill(&self, common: &CommonStyles, name: &str) -> Option<RGBColor> {
        let mut solid = None;
        let mut color = None;
        for style in self.chain(common, "table-cell", Some(name)) {
            solid = solid.or(style.cell_solid);
            color = color.or(style.cell_color);
            if solid == Some(false) {
                return None;
            }
            if solid.is_some() && color.is_some() {
                return color;
            }
            if solid.is_none()
                && color.is_none()
                && let Some(bg) = style.cell_background
            {
                return bg;
            }
        }
        None
    }

    /// The character properties a paragraph's style resolves to
    /// ([`Self::resolve`], `paragraph` family).
    #[must_use]
    pub fn resolve_paragraph(
        &self,
        common: &CommonStyles,
        paragraph: &super::Paragraph,
    ) -> TextProperties {
        self.resolve(common, "paragraph", paragraph.style_name())
    }

    /// The character properties a run's own style resolves to: a span's, a
    /// formatted field's, or a link's text span over its link style; a
    /// plain-text run and a bare field have none.
    #[must_use]
    pub fn resolve_run(&self, common: &CommonStyles, run: &super::Run) -> TextProperties {
        match run.kind() {
            super::RunKind::Span | super::RunKind::Field if run.style_name().is_some() => {
                self.resolve(common, "text", run.style_name())
            },
            super::RunKind::Link => {
                let mut resolved = match run.link_text_style_name() {
                    Some(name) => self.resolve(common, "text", Some(name)),
                    None => TextProperties::default(),
                };
                if run.style_name().is_some() {
                    resolved.inherit(&self.resolve(common, "text", run.style_name()));
                }
                resolved
            },
            _ => TextProperties::default(),
        }
    }

    // A nested span can override only properties set along its named chain.
    fn nested<'a>(
        &'a self,
        common: &'a CommonStyles,
        run: &'a super::Run,
    ) -> impl Iterator<Item = TextProperties> {
        run.nested_styles.iter().map(move |nested| {
            let mut inner = TextProperties::default();
            for style in self.chain(common, "text", Some(&nested.name)) {
                if !style.name.is_empty() {
                    inner.inherit(&style.text);
                }
            }
            inner
        })
    }

    /// Resolve a run over its paragraph, omitting character properties that
    /// an independently styled part of the run can override.
    #[must_use]
    pub fn resolve_run_in(
        &self,
        common: &CommonStyles,
        run: &super::Run,
        paragraph: &TextProperties,
    ) -> TextProperties {
        let mut resolved = self.resolve_run(common, run);
        resolved.inherit(paragraph);
        for inner in self.nested(common, run) {
            if inner.strike.is_some() && inner.strike() != resolved.strike() {
                resolved.strike = None;
            }
            if inner.font_weight.is_some() && inner.bold() != resolved.bold() {
                resolved.font_weight = None;
            }
            if inner.font_style.is_some() && inner.italic() != resolved.italic() {
                resolved.font_style = None;
            }
            if inner.underline.is_some() && inner.underline() != resolved.underline() {
                resolved.underline = None;
            }
            if inner.font_size.is_some() && inner.size() != resolved.size() {
                resolved.font_size = None;
            }
            if inner.color.is_some() && inner.color() != resolved.color() {
                resolved.color = None;
            }
            if inner.font().is_some() && inner.font() != resolved.font() {
                resolved.font_name = None;
                resolved.font_family = None;
            }
            resolved
                .attributes
                .retain(|(key, value)| !inner.conflicts(*key, value));
        }
        resolved
    }

    /// Whether the update would be shadowed by a style inside the run.
    #[must_use]
    pub fn nested_override(
        &self,
        common: &CommonStyles,
        run: &super::Run,
        update: &TextPropertyUpdate,
    ) -> bool {
        self.nested(common, run).any(|inner| {
            inner.overrides_scripts(update)
                || update.strike.is_some()
                    && inner.strike.is_some()
                    && inner.strike != update.strike
                || update.bold.is_some()
                    && inner.font_weight.is_some()
                    && inner.bold() != update.bold
                || update.italic.is_some()
                    && inner.font_style.is_some()
                    && inner.italic() != update.italic
                || update.underline.is_some()
                    && inner.underline.is_some()
                    && inner.underline() != update.underline
                || update.size.is_some()
                    && inner.font_size.is_some()
                    && inner.size() != update.size.map(LengthOrPercent::Length)
                || update.color.is_some() && inner.color.is_some() && inner.color() != update.color
                || update.font.is_some()
                    && inner.font().is_some()
                    && inner.font() != update.font.as_deref()
                || update
                    .attributes
                    .iter()
                    .any(|(key, value)| inner.conflicts(*key, value))
        })
    }

    /// Whether a style of any family has `name`.
    pub(crate) fn has_name(&self, name: &str) -> bool {
        self.styles.iter().any(|style| style.name == name)
    }
}

/// The common styles of a presentation: the `style:style` and
/// `style:default-style` children of `office:styles`, in `styles.xml` or a
/// flat document. Automatic styles name them as parents, and
/// [`AutomaticStyles::resolve`] reads formatting through them. A
/// family's default style is indexed under the empty name.
#[derive(Debug, Clone, Default, PartialEq, Eq)]
pub struct CommonStyles {
    styles: AutomaticStyles,
}

impl CommonStyles {
    /// Index the common styles of `xml`, a `styles.xml` part or a flat
    /// `office:document`. A document without `office:styles` has none.
    ///
    /// # Errors
    ///
    /// Returns [`litchi_core::Error::InvalidFormat`] for malformed XML.
    pub fn parse(xml: &str) -> Result<Self> {
        use quick_xml::events::Event;
        use quick_xml::name::ResolveResult;

        const OFFICE_NS: &[u8] = b"urn:oasis:names:tc:opendocument:xmlns:office:1.0";
        let invalid = |message: String| Error::InvalidFormat(message);
        // Offsets are into `xml`; the reader starts after a byte-order mark.
        let (base, body) = match xml.strip_prefix('\u{feff}') {
            Some(rest) => ('\u{feff}'.len_utf8(), rest),
            None => (0, xml),
        };
        let mut reader = quick_xml::NsReader::from_str(body);
        let mut prefixes = super::Prefixes::default();
        let mut depth = 0_usize;
        let mut range: Option<Range<usize>> = None;
        loop {
            let start =
                usize::try_from(reader.buffer_position()).map_or(usize::MAX, |at| base + at);
            let (resolved, event) = reader
                .read_resolved_event()
                .map_err(|error| invalid(format!("invalid ODP styles XML: {error}")))?;
            let office = matches!(resolved, ResolveResult::Bound(namespace) if namespace.as_ref() == OFFICE_NS);
            let end = usize::try_from(reader.buffer_position()).map_or(usize::MAX, |at| base + at);
            match event {
                Event::Start(element) => {
                    if depth == 0 {
                        prefixes = super::scan::root_prefixes(&element)?;
                    } else if depth == 1 && office && element.local_name().as_ref() == b"styles" {
                        range = Some(end..end);
                    }
                    depth += 1;
                },
                Event::End(element) => {
                    depth = depth.saturating_sub(1);
                    if depth == 1
                        && office
                        && element.local_name().as_ref() == b"styles"
                        && let Some(open) = &mut range
                    {
                        open.end = start;
                        break;
                    }
                },
                Event::Eof => break,
                _ => {},
            }
        }
        let range = range.filter(|range| range.end >= range.start);
        Ok(Self {
            styles: parse(xml, range, &prefixes)?,
        })
    }
}

/// Most automatic styles indexed.
const MAX_STYLES: usize = 1 << 20;

/// Index the `style:style` children of `office:automatic-styles`, whose
/// content is `range` of `xml`. Element and attribute names are matched by
/// the prefixes the document root binds.
pub(crate) fn parse(
    xml: &str,
    range: Option<Range<usize>>,
    prefixes: &super::Prefixes,
) -> Result<AutomaticStyles> {
    use quick_xml::events::{BytesStart, Event};

    let (Some(range), Some(style)) = (range, &prefixes.style) else {
        return Ok(AutomaticStyles::default());
    };
    let invalid = |message: String| Error::InvalidFormat(message);
    let body = xml
        .get(range.clone())
        .ok_or_else(|| invalid("ODP automatic styles are outside the content".to_string()))?;
    let qualified = |prefix: &str, local: &str| format!("{prefix}:{local}");
    // Graphic styles can exist without any XSL-FO binding. In that case
    // the names beginning with a bare colon below cannot match a QName.
    let fo = prefixes.fo.as_deref().unwrap_or_default();
    let tags = litchi_odf_common::drawing::style::StyleTags::read(
        &xml[..range.end],
        [
            style,
            prefixes.draw.as_deref().unwrap_or("draw"),
            fo,
            prefixes.presentation.as_deref().unwrap_or("presentation"),
        ],
    );
    let default_style = qualified(style, "default-style");
    let mut names = vec![
        qualified(style, "style"),
        qualified(style, "text-properties"),
        qualified(style, "name"),
        qualified(style, "family"),
        qualified(style, "parent-style-name"),
        qualified(fo, "font-weight"),
        qualified(fo, "font-style"),
        qualified(style, "text-underline-style"),
        qualified(fo, "font-size"),
        qualified(fo, "color"),
        qualified(style, "font-name"),
        qualified(fo, "font-family"),
        qualified(style, "text-line-through-style"),
        qualified(style, "text-line-through-type"),
    ];
    let extra = names.len();
    names.extend(
        TextAttribute::ALL
            .iter()
            .map(|key| key.qualified(style, fo)),
    );
    let paragraph_tag = qualified(style, "paragraph-properties");
    let style_prefix = format!("{style}:");
    let decoder = quick_xml::Reader::from_str("").decoder();
    let attributes = |element: &BytesStart<'_>| -> Result<Vec<(usize, String)>> {
        let mut out = Vec::new();
        for attribute in element.attributes() {
            let attribute = attribute
                .map_err(|error| invalid(format!("invalid ODP style attribute: {error}")))?;
            let key = attribute.key.as_ref();
            if let Some(slot) = names.iter().position(|name| name.as_bytes() == key) {
                let value = attribute
                    .decoded_and_normalized_value(quick_xml::XmlVersion::Implicit1_0, decoder)
                    .map_err(|error| invalid(format!("invalid ODP style attribute: {error}")))?;
                out.push((slot, value.into_owned()));
            }
        }
        Ok(out)
    };
    let mut reader = quick_xml::Reader::from_str(body);
    reader.config_mut().check_end_names = true;
    let mut styles: Vec<AutomaticStyle> = Vec::new();
    let mut open: Option<AutomaticStyle> = None;
    let mut depth = 0_usize;
    let mut properties_open = false;
    loop {
        let start = range.start + usize::try_from(reader.buffer_position()).unwrap_or(usize::MAX);
        let event = reader
            .read_event()
            .map_err(|error| invalid(format!("invalid ODP automatic styles: {error}")))?;
        let end = range.start + usize::try_from(reader.buffer_position()).unwrap_or(usize::MAX);
        match event {
            Event::Start(element) | Event::Empty(element) => {
                let empty = end > start && xml.as_bytes().get(end - 2) == Some(&b'/');
                let projected = tags.get(start);
                let raw = projected.unwrap_or(&xml[start..end]);
                let element = if projected.is_some() {
                    let mut r = quick_xml::Reader::from_str(raw);
                    match r.read_event() {
                        Ok(Event::Start(tag) | Event::Empty(tag)) => tag,
                        _ => element,
                    }
                } else {
                    element
                };
                let name = element.name();
                let name = name.as_ref();
                if depth == 0 && (name == names[0].as_bytes() || name == default_style.as_bytes()) {
                    let mut started = AutomaticStyle {
                        range: start..end,
                        start_tag: start..end,
                        empty,
                        name: String::new(),
                        family: String::new(),
                        parent: None,
                        text_tag: None,
                        paragraph_tag: None,
                        text_insertion: end,
                        text: TextProperties::default(),
                        projected: None,
                        stroke: None,
                        fill: None,
                        decorations: [None; 5],
                        cell_solid: None,
                        cell_color: None,
                        cell_background: None,
                        paragraph_align: None,
                    };
                    for (slot, value) in attributes(&element)? {
                        match slot {
                            2 => started.name = value,
                            3 => started.family = value,
                            4 => started.parent = Some(value),
                            _ => {},
                        }
                    }
                    if empty {
                        styles.push(started);
                    } else {
                        open = Some(started);
                    }
                } else if depth == 1
                    && let Some(current) = &mut open
                {
                    if let Some(tag) = projected {
                        if matches!(
                            name.strip_prefix(style_prefix.as_bytes()),
                            Some(b"graphic-properties" | b"drawing-page-properties")
                        ) {
                            current.projected = Some(tag.into());
                        }
                    }
                    if name.strip_prefix(style_prefix.as_bytes()) == Some(b"graphic-properties")
                        && raw.contains(":fill")
                        && let Some(prefix) = prefixes.draw.as_deref()
                    {
                        current.fill = super::parts::property_value(raw, prefix, "fill").map(
                            |mode| match mode.as_ref() {
                                "gradient" => GraphicAttribute::FillGradientName,
                                "hatch" => GraphicAttribute::FillHatchName,
                                "bitmap" => GraphicAttribute::FillImageName,
                                _ => GraphicAttribute::Fill,
                            },
                        );
                    }
                    if current.family == "table-cell" {
                        let tag = raw;
                        if let Some(prefix) = prefixes.loext.as_deref()
                            && name.strip_prefix(prefix.as_bytes()) == Some(b":graphic-properties")
                            && let Some(draw) = prefixes.draw.as_deref()
                        {
                            current.cell_solid = super::parts::property_value(tag, draw, "fill")
                                .map(|v| v == "solid");
                            current.cell_color =
                                super::parts::property_value(tag, draw, "fill-color")
                                    .and_then(|v| parse_color(&v).ok());
                        } else if name.strip_prefix(style_prefix.as_bytes())
                            == Some(b"table-cell-properties")
                            && let Some(fo) = prefixes.fo.as_deref()
                        {
                            current.cell_background =
                                super::parts::property_value(tag, fo, "background-color")
                                    .map(|v| parse_color(&v).ok());
                        }
                    }
                    if name == names[1].as_bytes() {
                        if current.text_tag.is_none() {
                            current.text_tag = Some(start..end);
                            let text = &mut current.text;
                            for (slot, value) in attributes(&element)? {
                                let field = match slot {
                                    5 => &mut text.font_weight,
                                    6 => &mut text.font_style,
                                    7 => &mut text.underline,
                                    8 => &mut text.font_size,
                                    9 => &mut text.color,
                                    10 => &mut text.font_name,
                                    11 => &mut text.font_family,
                                    12 => {
                                        if value == "none" {
                                            text.strike = Some(Strike::None);
                                        } else {
                                            text.strike.get_or_insert(Strike::Single);
                                        }
                                        continue;
                                    },
                                    13 => {
                                        if text.strike != Some(Strike::None) {
                                            text.strike = Strike::parse(&value);
                                        }
                                        continue;
                                    },
                                    _ => {
                                        if slot >= extra
                                            && !TextAttribute::ALL[slot - extra].paragraph()
                                        {
                                            text.attributes.push((
                                                TextAttribute::ALL[slot - extra],
                                                value.into(),
                                            ));
                                        }
                                        continue;
                                    },
                                };
                                *field = Some(value.into());
                            }
                        }
                    } else if name.starts_with(style_prefix.as_bytes())
                        && name.ends_with(b"-properties")
                        && current.text_tag.is_none()
                    {
                        if name == paragraph_tag.as_bytes() {
                            current.paragraph_tag = Some(start..end);
                            for (slot, value) in attributes(&element)? {
                                if slot >= extra && TextAttribute::ALL[slot - extra].paragraph() {
                                    current
                                        .text
                                        .attributes
                                        .push((TextAttribute::ALL[slot - extra], value.into()));
                                }
                            }
                        }
                        if name.strip_prefix(style_prefix.as_bytes()) == Some(b"graphic-properties")
                            && let Some(prefix) = prefixes.draw.as_deref()
                        {
                            let mode = super::parts::property_value(raw, prefix, "stroke");
                            current.stroke = mode.as_deref().map(|m| matches!(m, "dash" | "solid"));
                            let effects = &mut current.decorations;
                            effects[0] = mode.as_deref().map(|m| m == "dash");
                            if raw.contains(":marker-") {
                                for (i, name) in
                                    ["marker-start", "marker-end"].into_iter().enumerate()
                                {
                                    effects[i + 1] =
                                        super::parts::property_value(raw, prefix, name)
                                            .map(|v| !v.is_empty());
                                }
                            }
                            if raw.contains(":shadow") {
                                effects[3] = super::parts::property_value(raw, prefix, "shadow")
                                    .map(|v| v == "visible");
                            }
                            if raw.contains(":stroke-opacity")
                                && let Some(svg) = prefixes.svg.as_deref()
                                && let Some(v) =
                                    super::parts::property_value(raw, svg, "stroke-opacity")
                            {
                                let (number, opaque) =
                                    v.strip_suffix('%').map_or((v.as_ref(), 1.), |n| (n, 100.));
                                effects[4] = Some(number.parse::<f64>() != Ok(opaque));
                            }
                        }
                        if name.strip_prefix(style_prefix.as_bytes())
                            == Some(b"paragraph-properties")
                        {
                            current.paragraph_align = prefixes.fo.as_deref().and_then(|prefix| {
                                super::parts::property_value(raw, prefix, "text-align")
                                    .and_then(|v| TextAlign::parse(&v))
                            });
                        }
                        // A start tag's end is set at its end tag.
                        if empty {
                            current.text_insertion = end;
                        } else {
                            properties_open = true;
                        }
                    }
                }
                if !empty {
                    depth += 1;
                }
            },
            Event::End(_) => {
                depth = depth.saturating_sub(1);
                if depth == 1
                    && properties_open
                    && let Some(current) = &mut open
                {
                    // A new text-properties goes after the last other
                    // properties child.
                    current.text_insertion = end;
                    properties_open = false;
                }
                if depth == 0
                    && let Some(mut finished) = open.take()
                {
                    finished.range.end = end;
                    styles.push(finished);
                }
            },
            Event::Eof => break,
            _ => {},
        }
        if styles.len() > MAX_STYLES {
            return Err(invalid(
                "ODP content exceeds the automatic style limit".to_string(),
            ));
        }
    }
    let mut order: Vec<usize> = (0..styles.len()).collect();
    order.sort_by(|&left, &right| {
        let (left, right) = (&styles[left], &styles[right]);
        (left.family.as_str(), left.name.as_str())
            .cmp(&(right.family.as_str(), right.name.as_str()))
    });
    Ok(AutomaticStyles {
        styles,
        order,
        tags,
    })
}

/// Where new automatic styles go in `content.xml`.
#[derive(Debug, Clone, Default, PartialEq, Eq)]
pub(crate) enum StylesInsertion {
    /// Before this offset, the `</office:automatic-styles>` end tag.
    Before(usize),
    /// Replace this empty `<office:automatic-styles/>`.
    Expand(Range<usize>),
    /// Create the element at this offset (the `office:body` start tag).
    Create(usize),
    /// The content has no place for automatic styles.
    #[default]
    None,
}

impl super::Scene {
    /// Whether the graphic style can be edited by qualified name.
    #[must_use]
    pub fn can_edit_graphic_style(
        &self,
        xml: &str,
        styles: &AutomaticStyles,
        object: &super::Object,
    ) -> bool {
        self.prefixes.style.is_some()
            && object
                .style_name()
                .and_then(|name| styles.get(self.graphic_family(xml, object)?, name))
                .is_none_or(|s| styles.tags.check(s.range.start, s.range.end).is_ok())
    }

    /// Text inherited from the drawing or presentation style and the object's paragraph style.
    #[must_use]
    pub fn shape_text(
        &self,
        xml: &str,
        object: &super::Object,
        styles: &AutomaticStyles,
        common: &CommonStyles,
    ) -> TextProperties {
        let mut resolved = TextProperties::default();
        if object.text_style_name().is_some() {
            resolved = styles.resolve(common, "paragraph", object.text_style_name());
        }
        if let Some(family) = self.graphic_family(xml, object) {
            resolved.inherit(&styles.resolve(common, family, object.style_name()));
        }
        resolved
    }
    /// The orientation of the whole text area in the drawing or presentation style.
    #[must_use]
    pub fn vertical_text(
        &self,
        xml: &str,
        object: &super::Object,
        styles: &AutomaticStyles,
        common: &CommonStyles,
    ) -> Option<bool> {
        let family = self.graphic_family(xml, object)?;
        let mode = styles
            .chain(common, family, object.style_name())
            .find_map(|s| s.text.attribute(TextAttribute::WritingMode))?;
        match mode {
            "lr" | "lr-tb" | "rl" | "rl-tb" => Some(false),
            "tb" | "tb-rl" => Some(true),
            _ => None,
        }
    }

    /// Whether the connector has a dash, marker, shadow or translucent stroke, in that order.
    #[must_use]
    pub fn connector_decorations(
        &self,
        xml: &str,
        object: &super::Object,
        styles: &AutomaticStyles,
        common: &CommonStyles,
    ) -> [bool; 4] {
        let [dash, start, end, shadow, opacity] =
            self.connector_effects(xml, object, styles, common);
        [dash, start || end, shadow, opacity]
    }

    /// Check markers independently so that one replayable end cannot mask
    /// a custom arrowhead at the opposite end.
    #[doc(hidden)]
    pub fn connector_effects(
        &self,
        xml: &str,
        object: &super::Object,
        styles: &AutomaticStyles,
        common: &CommonStyles,
    ) -> [bool; 5] {
        let Some(family) = self.graphic_family(xml, object) else {
            return [false; 5];
        };
        let mut active = [None; 5];
        for style in styles.chain(common, family, object.style_name()) {
            for (effect, local) in active.iter_mut().zip(style.decorations) {
                *effect = effect.or(local);
            }
        }
        active.map(Option::unwrap_or_default)
    }

    /// The paint selected by the first explicit area mode in the style chain.
    #[doc(hidden)]
    pub fn area_mode(
        &self,
        xml: &str,
        object: &super::Object,
        styles: &AutomaticStyles,
        common: &CommonStyles,
    ) -> Option<GraphicAttribute> {
        styles
            .chain(
                common,
                self.graphic_family(xml, object)?,
                object.style_name(),
            )
            .find_map(|s| s.fill)
    }

    /// Whether an object's style chain already paints a solid or dashed outline.
    #[must_use]
    pub fn has_stroke(
        &self,
        xml: &str,
        object: &super::Object,
        styles: &AutomaticStyles,
        common: &CommonStyles,
    ) -> bool {
        let Some(family) = self.graphic_family(xml, object) else {
            return false;
        };
        styles
            .chain(common, family, object.style_name())
            .find_map(|style| style.stroke)
            .unwrap_or(false)
    }
}
