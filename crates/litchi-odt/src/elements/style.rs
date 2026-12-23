//! Style elements for ODF documents.
//!
//! This module provides comprehensive support for ODF style definitions,
//! including parsing, inheritance, and property resolution.

use super::element::{Element, ElementBase, try_owned_string};
use litchi_core::{Error, Result};
use litchi_odf_common::value::InvalidValue;
use std::borrow::Cow;
use std::collections::HashMap;

/// Style family types
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub enum StyleFamily {
    /// Paragraph styles
    Paragraph,
    /// Text/character styles
    Text,
    /// Table styles
    Table,
    /// Table column styles
    TableColumn,
    /// Table row styles
    TableRow,
    /// Table cell styles
    TableCell,
    /// Page layout styles
    PageLayout,
    /// Master page styles
    MasterPage,
    /// Graphic styles
    Graphic,
}

impl std::str::FromStr for StyleFamily {
    type Err = InvalidValue;
    fn from_str(s: &str) -> std::result::Result<Self, Self::Err> {
        match s {
            "paragraph" => Ok(Self::Paragraph),
            "text" => Ok(Self::Text),
            "table" => Ok(Self::Table),
            "table-column" => Ok(Self::TableColumn),
            "table-row" => Ok(Self::TableRow),
            "table-cell" => Ok(Self::TableCell),
            "page-layout" => Ok(Self::PageLayout),
            "master-page" => Ok(Self::MasterPage),
            "graphic" => Ok(Self::Graphic),
            _ => Err(InvalidValue::new("style:family", s)),
        }
    }
}

impl StyleFamily {
    /// Convert to string
    pub fn as_str(&self) -> &'static str {
        match self {
            Self::Paragraph => "paragraph",
            Self::Text => "text",
            Self::Table => "table",
            Self::TableColumn => "table-column",
            Self::TableRow => "table-row",
            Self::TableCell => "table-cell",
            Self::PageLayout => "page-layout",
            Self::MasterPage => "master-page",
            Self::Graphic => "graphic",
        }
    }
}

/// Style properties container
#[derive(Debug, Clone, Default)]
pub struct StyleProperties<'a> {
    /// Text properties
    pub text: TextProperties<'a>,
    /// Paragraph properties
    pub paragraph: ParagraphProperties<'a>,
    /// Table properties
    pub table: TableProperties<'a>,
    /// Graphic properties
    pub graphic: GraphicProperties<'a>,
}

/// Text/character style properties
#[derive(Debug, Clone, Default)]
pub struct TextProperties<'a> {
    pub font_name: Option<Cow<'a, str>>,
    pub font_size: Option<Cow<'a, str>>,
    pub font_weight: Option<Cow<'a, str>>,
    pub font_style: Option<Cow<'a, str>>,
    pub color: Option<Cow<'a, str>>,
    pub background_color: Option<Cow<'a, str>>,
    pub underline: Option<Cow<'a, str>>,
    pub strikethrough: Option<Cow<'a, str>>,
    pub text_shadow: Option<Cow<'a, str>>,
}

/// Paragraph style properties
#[derive(Debug, Clone, Default)]
pub struct ParagraphProperties<'a> {
    pub margin_left: Option<Cow<'a, str>>,
    pub margin_right: Option<Cow<'a, str>>,
    pub margin_top: Option<Cow<'a, str>>,
    pub margin_bottom: Option<Cow<'a, str>>,
    pub text_align: Option<Cow<'a, str>>,
    pub line_height: Option<Cow<'a, str>>,
    pub background_color: Option<Cow<'a, str>>,
    pub border: Option<Cow<'a, str>>,
}

/// Table style properties
#[derive(Debug, Clone, Default)]
pub struct TableProperties<'a> {
    pub width: Option<Cow<'a, str>>,
    pub background_color: Option<Cow<'a, str>>,
    pub border: Option<Cow<'a, str>>,
    pub align: Option<Cow<'a, str>>,
}

/// Graphic style properties
#[derive(Debug, Clone, Default)]
pub struct GraphicProperties<'a> {
    pub background_color: Option<Cow<'a, str>>,
    pub border: Option<Cow<'a, str>>,
    pub shadow: Option<Cow<'a, str>>,
}

/// A style definition element
#[derive(Debug, Clone)]
pub struct Style {
    element: Element,
    properties: StyleProperties<'static>,
}

impl Default for Style {
    fn default() -> Self {
        Self::new()
    }
}

impl Style {
    /// Create a new style
    pub fn new() -> Self {
        Self {
            element: Element::new("style:style"),
            properties: StyleProperties::default(),
        }
    }

    /// Create a new style with name and family
    ///
    /// # Arguments
    ///
    /// * `name` - Name of the style
    /// * `family` - Style family (e.g., "text", "paragraph", "table")
    pub fn with_name_and_family(name: &str, family: &str) -> Self {
        let mut element = Element::new("style:style");
        element.set_attribute("style:name", name);
        element.set_attribute("style:family", family);
        Self {
            element,
            properties: StyleProperties::default(),
        }
    }

    /// Set a text property
    ///
    /// # Arguments
    ///
    /// * `property` - Property name (e.g., "fo:font-size", "fo:font-weight")
    /// * `value` - Property value
    pub fn set_text_property(&mut self, property: &str, value: &str) {
        // Create or update text-properties element
        let mut found = false;
        for child in &mut self.element.children {
            if child.tag_name() == "style:text-properties" {
                child.set_attribute(property, value);
                found = true;
                break;
            }
        }

        if !found {
            let mut text_props = Element::new("style:text-properties");
            text_props.set_attribute(property, value);
            self.element.children.push(text_props);
        }
    }

    /// Set one closed-name, lexically validated ODF text property.
    pub fn set_typed_text_property(&mut self, property: &crate::TextProperty) {
        self.set_text_property(&property.qualified_name(), &property.lexical());
    }

    /// Set validated ODF ruby properties on this style.
    pub fn set_typed_ruby_properties(&mut self, properties: &crate::ruby_family::Properties) {
        let mut found = false;
        for child in &mut self.element.children {
            if child.tag_name() == "style:ruby-properties" {
                if let Some(value) = properties.position {
                    child.set_attribute("style:ruby-position", value.as_str());
                }
                if let Some(value) = properties.alignment {
                    child.set_attribute("style:ruby-align", value.as_str());
                }
                found = true;
                break;
            }
        }
        if !found {
            let mut ruby = Element::new("style:ruby-properties");
            if let Some(value) = properties.position {
                ruby.set_attribute("style:ruby-position", value.as_str());
            }
            if let Some(value) = properties.alignment {
                ruby.set_attribute("style:ruby-align", value.as_str());
            }
            self.element.children.push(ruby);
        }
    }

    /// Set a paragraph property
    ///
    /// # Arguments
    ///
    /// * `property` - Property name (e.g., "fo:text-align", "fo:margin-top")
    /// * `value` - Property value
    pub fn set_paragraph_property(&mut self, property: &str, value: &str) {
        // Create or update paragraph-properties element
        let mut found = false;
        for child in &mut self.element.children {
            if child.tag_name() == "style:paragraph-properties" {
                child.set_attribute(property, value);
                found = true;
                break;
            }
        }

        if !found {
            let mut para_props = Element::new("style:paragraph-properties");
            para_props.set_attribute(property, value);
            self.element.children.push(para_props);
        }
    }

    /// Set a table property
    ///
    /// # Arguments
    ///
    /// * `property` - Property name
    /// * `value` - Property value
    pub fn set_table_property(&mut self, property: &str, value: &str) {
        let mut found = false;
        for child in &mut self.element.children {
            if child.tag_name() == "style:table-properties" {
                child.set_attribute(property, value);
                found = true;
                break;
            }
        }

        if !found {
            let mut table_props = Element::new("style:table-properties");
            table_props.set_attribute(property, value);
            self.element.children.push(table_props);
        }
    }

    /// Create style from element and parse properties
    pub fn from_element(element: Element) -> Result<Self> {
        let mut style = Self {
            element,
            properties: StyleProperties::default(),
        };
        style.parse_properties()?;
        Ok(style)
    }

    /// Parse style properties from the element
    fn parse_properties(&mut self) -> Result<()> {
        // Parse text properties
        if let Some(text_prop_elem) = self.find_property_element("style:text-properties") {
            self.properties.text = Self::parse_text_properties(text_prop_elem)?;
        }

        // Parse paragraph properties
        if let Some(para_prop_elem) = self.find_property_element("style:paragraph-properties") {
            self.properties.paragraph = Self::parse_paragraph_properties(para_prop_elem)?;
        }

        // Parse table properties
        if let Some(table_prop_elem) = self.find_property_element("style:table-properties") {
            self.properties.table = Self::parse_table_properties(table_prop_elem)?;
        }

        // Parse graphic properties
        if let Some(graphic_prop_elem) = self.find_property_element("style:graphic-properties") {
            self.properties.graphic = Self::parse_graphic_properties(graphic_prop_elem)?;
        }

        Ok(())
    }

    /// Find a property element by tag name, returning a reference
    fn find_property_element(&self, tag_name: &str) -> Option<&Element> {
        self.element
            .children
            .iter()
            .find(|child| child.tag_name() == tag_name)
    }

    /// Parse text properties from element
    fn try_property(
        element: &Element,
        name: &str,
        resource: &'static str,
    ) -> Result<Option<Cow<'static, str>>> {
        element
            .get_attribute(name)
            .map(|value| try_owned_string(value, resource).map(Cow::Owned))
            .transpose()
    }

    fn parse_text_properties(element: &Element) -> Result<TextProperties<'static>> {
        Ok(TextProperties {
            font_name: Self::try_property(element, "style:font-name", "ODT style font name")?,
            font_size: Self::try_property(element, "fo:font-size", "ODT style font size")?,
            font_weight: Self::try_property(element, "fo:font-weight", "ODT style font weight")?,
            font_style: Self::try_property(element, "fo:font-style", "ODT style font style")?,
            color: Self::try_property(element, "fo:color", "ODT style text color")?,
            background_color: Self::try_property(
                element,
                "fo:background-color",
                "ODT style text background color",
            )?,
            underline: Self::try_property(
                element,
                "style:text-underline-style",
                "ODT style underline",
            )?,
            strikethrough: Self::try_property(
                element,
                "style:text-line-through-style",
                "ODT style strikethrough",
            )?,
            text_shadow: Self::try_property(element, "fo:text-shadow", "ODT style text shadow")?,
        })
    }

    /// Parse paragraph properties from element
    fn parse_paragraph_properties(element: &Element) -> Result<ParagraphProperties<'static>> {
        Ok(ParagraphProperties {
            margin_left: Self::try_property(element, "fo:margin-left", "ODT style left margin")?,
            margin_right: Self::try_property(element, "fo:margin-right", "ODT style right margin")?,
            margin_top: Self::try_property(element, "fo:margin-top", "ODT style top margin")?,
            margin_bottom: Self::try_property(
                element,
                "fo:margin-bottom",
                "ODT style bottom margin",
            )?,
            text_align: Self::try_property(element, "fo:text-align", "ODT style text alignment")?,
            line_height: Self::try_property(element, "fo:line-height", "ODT style line height")?,
            background_color: Self::try_property(
                element,
                "fo:background-color",
                "ODT style paragraph background color",
            )?,
            border: Self::try_property(element, "fo:border", "ODT style paragraph border")?,
        })
    }

    /// Parse table properties from element
    fn parse_table_properties(element: &Element) -> Result<TableProperties<'static>> {
        Ok(TableProperties {
            width: Self::try_property(element, "style:width", "ODT style table width")?,
            background_color: Self::try_property(
                element,
                "fo:background-color",
                "ODT style table background color",
            )?,
            border: Self::try_property(element, "fo:border", "ODT style table border")?,
            align: Self::try_property(element, "table:align", "ODT style table alignment")?,
        })
    }

    /// Parse graphic properties from element
    fn parse_graphic_properties(element: &Element) -> Result<GraphicProperties<'static>> {
        Ok(GraphicProperties {
            background_color: Self::try_property(
                element,
                "draw:fill-color",
                "ODT style graphic fill color",
            )?,
            border: Self::try_property(element, "draw:stroke", "ODT style graphic stroke")?,
            shadow: Self::try_property(element, "draw:shadow", "ODT style graphic shadow")?,
        })
    }

    /// Get the style name
    pub fn name(&self) -> Option<&str> {
        self.element.get_attribute("style:name")
    }

    /// Get the style family
    pub fn family(&self) -> Option<StyleFamily> {
        self.element
            .get_attribute("style:family")
            .and_then(|s| s.parse::<StyleFamily>().ok())
    }

    /// Get the parent style name
    pub fn parent_style_name(&self) -> Option<&str> {
        self.element.get_attribute("style:parent-style-name")
    }

    /// Get style properties
    pub fn properties(&self) -> &StyleProperties<'static> {
        &self.properties
    }

    /// Check if this style is a default style
    pub fn is_default(&self) -> bool {
        self.name() == Some("")
    }
}

impl From<Style> for Element {
    fn from(style: Style) -> Element {
        style.element
    }
}

/// Style registry for managing document styles
#[derive(Debug, Clone, Default)]
pub struct StyleRegistry {
    pub styles: HashMap<String, Style>,
}

impl StyleRegistry {
    /// Add a style to the registry
    pub fn add_style(&mut self, style: Style) {
        if let Some(name) = style.name() {
            self.styles.insert(name.to_string(), style);
        }
    }

    pub(crate) fn try_add_style(&mut self, style: Style) -> Result<()> {
        if let Some(name) = style.name() {
            self.styles
                .try_reserve(1)
                .map_err(|source| Error::Allocation {
                    resource: "ODT style registry",
                    source,
                })?;
            let name = try_owned_string(name, "ODT style registry name")?;
            self.styles.insert(name, style);
        }
        Ok(())
    }

    pub(crate) fn try_extend(&mut self, mut other: Self) -> Result<()> {
        // Reuse the larger allocation. Entries from the incoming registry
        // take precedence even when it becomes the destination.
        let incoming_larger = other.styles.len() > self.styles.len();
        if incoming_larger {
            std::mem::swap(self, &mut other);
        }
        for (name, style) in other.styles {
            self.styles
                .try_reserve(1)
                .map_err(|source| Error::Allocation {
                    resource: "ODT style registry",
                    source,
                })?;
            if incoming_larger {
                self.styles.entry(name).or_insert(style);
            } else {
                self.styles.insert(name, style);
            }
        }
        Ok(())
    }

    /// Get a style by name
    pub fn get_style(&self, name: &str) -> Option<&Style> {
        self.styles.get(name)
    }

    /// Get resolved properties for a style (with inheritance)
    pub fn get_resolved_properties(&self, style_name: &str) -> StyleProperties<'static> {
        let mut resolved = StyleProperties::default();

        // Walk up the inheritance chain
        let mut current_name = Some(style_name);
        while let Some(name) = current_name {
            if let Some(style) = self.styles.get(name) {
                // Merge properties (child overrides parent)
                Self::merge_properties(&mut resolved, &style.properties);
                current_name = style.parent_style_name();
            } else {
                break;
            }
        }

        resolved
    }

    pub(crate) fn try_get_resolved_properties(
        &self,
        style_name: &str,
    ) -> Result<StyleProperties<'static>> {
        let mut resolved = StyleProperties::default();
        let mut current_name = Some(style_name);
        let mut remaining = self.styles.len().saturating_add(1);
        while let Some(name) = current_name {
            remaining = remaining
                .checked_sub(1)
                .ok_or_else(|| Error::InvalidFormat("ODT style inheritance cycle".to_string()))?;
            if let Some(style) = self.styles.get(name) {
                Self::try_merge_properties(&mut resolved, &style.properties)?;
                current_name = style.parent_style_name();
            } else {
                break;
            }
        }
        Ok(resolved)
    }

    /// Merge source properties into target (source takes precedence)
    ///
    /// Uses a macro to reduce boilerplate while maintaining zero-copy semantics
    /// where possible. The clone is necessary here because we're merging from
    /// a reference into a mutable target.
    fn merge_properties(target: &mut StyleProperties<'static>, source: &StyleProperties<'static>) {
        macro_rules! merge_prop {
            ($target_field:expr, $source_field:expr) => {
                if $source_field.is_some() {
                    $target_field = $source_field.clone();
                }
            };
        }

        // Merge text properties
        merge_prop!(target.text.font_name, source.text.font_name);
        merge_prop!(target.text.font_size, source.text.font_size);
        merge_prop!(target.text.font_weight, source.text.font_weight);
        merge_prop!(target.text.font_style, source.text.font_style);
        merge_prop!(target.text.color, source.text.color);
        merge_prop!(target.text.background_color, source.text.background_color);
        merge_prop!(target.text.underline, source.text.underline);
        merge_prop!(target.text.strikethrough, source.text.strikethrough);
        merge_prop!(target.text.text_shadow, source.text.text_shadow);

        // Merge paragraph properties
        merge_prop!(target.paragraph.margin_left, source.paragraph.margin_left);
        merge_prop!(target.paragraph.margin_right, source.paragraph.margin_right);
        merge_prop!(target.paragraph.margin_top, source.paragraph.margin_top);
        merge_prop!(
            target.paragraph.margin_bottom,
            source.paragraph.margin_bottom
        );
        merge_prop!(target.paragraph.text_align, source.paragraph.text_align);
        merge_prop!(target.paragraph.line_height, source.paragraph.line_height);
        merge_prop!(
            target.paragraph.background_color,
            source.paragraph.background_color
        );
        merge_prop!(target.paragraph.border, source.paragraph.border);

        // Merge table properties
        merge_prop!(target.table.width, source.table.width);
        merge_prop!(target.table.background_color, source.table.background_color);
        merge_prop!(target.table.border, source.table.border);
        merge_prop!(target.table.align, source.table.align);

        // Merge graphic properties
        merge_prop!(
            target.graphic.background_color,
            source.graphic.background_color
        );
        merge_prop!(target.graphic.border, source.graphic.border);
        merge_prop!(target.graphic.shadow, source.graphic.shadow);
    }

    fn try_merge_properties(
        target: &mut StyleProperties<'static>,
        source: &StyleProperties<'static>,
    ) -> Result<()> {
        macro_rules! merge_prop {
            ($target_field:expr, $source_field:expr, $resource:literal) => {
                if let Some(value) = $source_field.as_deref() {
                    $target_field = Some(Cow::Owned(try_owned_string(value, $resource)?));
                }
            };
        }

        merge_prop!(
            target.text.font_name,
            source.text.font_name,
            "ODT resolved style font name"
        );
        merge_prop!(
            target.text.font_size,
            source.text.font_size,
            "ODT resolved style font size"
        );
        merge_prop!(
            target.text.font_weight,
            source.text.font_weight,
            "ODT resolved style font weight"
        );
        merge_prop!(
            target.text.font_style,
            source.text.font_style,
            "ODT resolved style font style"
        );
        merge_prop!(
            target.text.color,
            source.text.color,
            "ODT resolved style text color"
        );
        merge_prop!(
            target.text.background_color,
            source.text.background_color,
            "ODT resolved style text background"
        );
        merge_prop!(
            target.text.underline,
            source.text.underline,
            "ODT resolved style underline"
        );
        merge_prop!(
            target.text.strikethrough,
            source.text.strikethrough,
            "ODT resolved style strikethrough"
        );
        merge_prop!(
            target.text.text_shadow,
            source.text.text_shadow,
            "ODT resolved style text shadow"
        );
        merge_prop!(
            target.paragraph.margin_left,
            source.paragraph.margin_left,
            "ODT resolved style left margin"
        );
        merge_prop!(
            target.paragraph.margin_right,
            source.paragraph.margin_right,
            "ODT resolved style right margin"
        );
        merge_prop!(
            target.paragraph.margin_top,
            source.paragraph.margin_top,
            "ODT resolved style top margin"
        );
        merge_prop!(
            target.paragraph.margin_bottom,
            source.paragraph.margin_bottom,
            "ODT resolved style bottom margin"
        );
        merge_prop!(
            target.paragraph.text_align,
            source.paragraph.text_align,
            "ODT resolved style text alignment"
        );
        merge_prop!(
            target.paragraph.line_height,
            source.paragraph.line_height,
            "ODT resolved style line height"
        );
        merge_prop!(
            target.paragraph.background_color,
            source.paragraph.background_color,
            "ODT resolved style paragraph background"
        );
        merge_prop!(
            target.paragraph.border,
            source.paragraph.border,
            "ODT resolved style paragraph border"
        );
        merge_prop!(
            target.table.width,
            source.table.width,
            "ODT resolved style table width"
        );
        merge_prop!(
            target.table.background_color,
            source.table.background_color,
            "ODT resolved style table background"
        );
        merge_prop!(
            target.table.border,
            source.table.border,
            "ODT resolved style table border"
        );
        merge_prop!(
            target.table.align,
            source.table.align,
            "ODT resolved style table alignment"
        );
        merge_prop!(
            target.graphic.background_color,
            source.graphic.background_color,
            "ODT resolved style graphic background"
        );
        merge_prop!(
            target.graphic.border,
            source.graphic.border,
            "ODT resolved style graphic border"
        );
        merge_prop!(
            target.graphic.shadow,
            source.graphic.shadow,
            "ODT resolved style graphic shadow"
        );
        Ok(())
    }

    /// Parse styles from XML content
    pub fn from_xml(xml_content: &str) -> Result<Self> {
        let mut registry = Self::default();

        // For now, use a simple approach that just parses style attributes
        // Full property parsing can be added later
        let mut reader = quick_xml::Reader::from_str(xml_content);

        loop {
            match reader.read_event() {
                Ok(quick_xml::events::Event::Start(ref e)) => {
                    if e.name().as_ref() == b"style:style" {
                        let mut element = Element::try_new("style:style")?;

                        // Parse attributes
                        for attr_result in e.attributes() {
                            let attr = attr_result.map_err(|error| {
                                Error::XmlError(format!("invalid ODT style attribute: {error}"))
                            })?;
                            let key = std::str::from_utf8(attr.key.as_ref()).map_err(|error| {
                                Error::XmlError(format!(
                                    "invalid UTF-8 in ODT style attribute name: {error}"
                                ))
                            })?;
                            let value =
                                std::str::from_utf8(attr.value.as_ref()).map_err(|error| {
                                    Error::XmlError(format!(
                                        "invalid UTF-8 in ODT style attribute value: {error}"
                                    ))
                                })?;
                            element.try_set_attribute(
                                key,
                                value,
                                "ODT style registry attribute",
                            )?;
                        }

                        // Create style from element
                        registry.try_add_style(Style::from_element(element)?)?;
                    }
                },
                Ok(quick_xml::events::Event::Eof) => break,
                Err(error) => {
                    return Err(Error::XmlError(format!("invalid ODT style XML: {error}")));
                },
                _ => {},
            }
        }

        Ok(registry)
    }
}

/// Collection of style elements for easy parsing
pub struct StyleElements;

impl StyleElements {
    /// Parse all styles from XML content
    pub fn parse_styles(xml_content: &str) -> Result<StyleRegistry> {
        StyleRegistry::from_xml(xml_content)
    }
}

#[cfg(test)]
mod tests;
