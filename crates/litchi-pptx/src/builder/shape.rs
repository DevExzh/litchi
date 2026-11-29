//! Mutable, package-independent slide-shape authoring values.

use crate::format::TextFormat;
use crate::shape::designer::{
    DrawingProperties, Limits as DesignerLimits, PROPERTIES_EXTENSION_URI,
};
use crate::{Error, Result};
use litchi_drawingml::color::Argb;

#[cfg(feature = "automatic-fonts")]
use litchi_fonts::{CollectGlyphs, GlyphMap, Request, Style};

/// The bounded set of shape kinds emitted by the standalone writer slice.
#[derive(Debug, Clone)]
#[non_exhaustive]
pub enum ShapeType {
    /// A text box with optional text formatting.
    TextBox {
        /// Plain text payload.
        text: String,
        /// X position in EMUs.
        x: i64,
        /// Y position in EMUs.
        y: i64,
        /// Width in EMUs.
        width: i64,
        /// Height in EMUs.
        height: i64,
        /// Text formatting.
        format: TextFormat,
    },
    /// A preset rectangle.
    Rectangle {
        /// X position in EMUs.
        x: i64,
        /// Y position in EMUs.
        y: i64,
        /// Width in EMUs.
        width: i64,
        /// Height in EMUs.
        height: i64,
        /// Optional sRGB fill.
        fill_color: Option<String>,
    },
    /// A preset ellipse.
    Ellipse {
        /// X position in EMUs.
        x: i64,
        /// Y position in EMUs.
        y: i64,
        /// Width in EMUs.
        width: i64,
        /// Height in EMUs.
        height: i64,
        /// Optional sRGB fill.
        fill_color: Option<String>,
    },
}

/// One mutable shape in a new presentation.
#[derive(Debug, Clone)]
pub struct Shape {
    pub(crate) shape_id: u32,
    pub(crate) shape_type: ShapeType,
    designer_properties: Option<DrawingProperties>,
    designer_limits: DesignerLimits,
    pub(crate) modified: bool,
}

impl Shape {
    pub(crate) fn new_text_box(
        shape_id: u32,
        text: String,
        x: i64,
        y: i64,
        width: i64,
        height: i64,
    ) -> Self {
        Self {
            shape_id,
            shape_type: ShapeType::TextBox {
                text,
                x,
                y,
                width,
                height,
                format: TextFormat::default(),
            },
            designer_properties: None,
            designer_limits: DesignerLimits::default(),
            modified: false,
        }
    }

    pub(crate) fn new_rectangle(
        shape_id: u32,
        x: i64,
        y: i64,
        width: i64,
        height: i64,
        fill_color: Option<String>,
    ) -> Self {
        Self {
            shape_id,
            shape_type: ShapeType::Rectangle {
                x,
                y,
                width,
                height,
                fill_color,
            },
            designer_properties: None,
            designer_limits: DesignerLimits::default(),
            modified: false,
        }
    }

    pub(crate) fn new_ellipse(
        shape_id: u32,
        x: i64,
        y: i64,
        width: i64,
        height: i64,
        fill_color: Option<String>,
    ) -> Self {
        Self {
            shape_id,
            shape_type: ShapeType::Ellipse {
                x,
                y,
                width,
                height,
                fill_color,
            },
            designer_properties: None,
            designer_limits: DesignerLimits::default(),
            modified: false,
        }
    }

    /// The stable non-visual shape ID.
    #[inline]
    #[must_use]
    pub fn shape_id(&self) -> u32 {
        self.shape_id
    }

    /// Borrow the current shape kind.
    #[inline]
    #[must_use]
    pub fn shape_type(&self) -> &ShapeType {
        &self.shape_type
    }

    /// Borrow the optional inert `PowerPoint` Designer drawing properties.
    #[inline]
    #[must_use]
    pub fn designer_properties(&self) -> Option<&DrawingProperties> {
        self.designer_properties.as_ref()
    }

    /// Set Designer drawing properties under safe default resource bounds.
    ///
    /// # Errors
    ///
    /// Returns an error if the operation fails.
    pub fn set_designer_properties(&mut self, properties: DrawingProperties) -> Result<&mut Self> {
        self.set_designer_properties_with_limits(properties, DesignerLimits::default())
    }

    /// Set Designer drawing properties under caller-supplied resource bounds.
    ///
    /// # Errors
    ///
    /// Returns an error if the operation fails.
    pub(crate) fn set_designer_properties_with_limits(
        &mut self,
        properties: DrawingProperties,
        limits: DesignerLimits,
    ) -> Result<&mut Self> {
        // Validate the complete wire value before changing mutable state.
        crate::shape::designer::write_properties(&properties, None, limits)?;
        // Limits configure validation for future materialization. They are not
        // serialized presentation state and therefore must not make a writer
        // publication dirty by themselves.
        let changed = self.designer_properties.as_ref() != Some(&properties);
        self.designer_properties = Some(properties);
        self.designer_limits = limits;
        self.modified |= changed;
        Ok(self)
    }

    /// Remove Designer drawing properties, retaining unrelated shape state.
    pub fn clear_designer_properties(&mut self) -> bool {
        let removed = self.designer_properties.take().is_some();
        self.modified |= removed;
        removed
    }

    /// Replace text in a text box.
    pub fn set_text(&mut self, text: impl Into<String>) -> &mut Self {
        if let ShapeType::TextBox { text: value, .. } = &mut self.shape_type {
            *value = text.into();
            self.modified = true;
        }
        self
    }

    /// Return text for a text box.
    #[must_use]
    pub fn text(&self) -> Option<&str> {
        match &self.shape_type {
            ShapeType::TextBox { text, .. } => Some(text),
            _ => None,
        }
    }

    /// Replace all text formatting properties.
    pub fn set_text_format(&mut self, format: TextFormat) -> &mut Self {
        if let ShapeType::TextBox { format: value, .. } = &mut self.shape_type {
            *value = format;
            self.modified = true;
        }
        self
    }

    /// Set the font family.
    pub fn font(&mut self, font: &str) -> &mut Self {
        if let ShapeType::TextBox { format, .. } = &mut self.shape_type {
            format.font = Some(font.to_string());
            self.modified = true;
        }
        self
    }

    /// Set the font size in points.
    pub fn font_size(&mut self, size: f64) -> &mut Self {
        if let ShapeType::TextBox { format, .. } = &mut self.shape_type {
            format.size = Some(size);
            self.modified = true;
        }
        self
    }

    /// Set bold text.
    pub fn bold(&mut self, bold: bool) -> &mut Self {
        if let ShapeType::TextBox { format, .. } = &mut self.shape_type {
            format.bold = Some(bold);
            self.modified = true;
        }
        self
    }

    /// Set italic text.
    pub fn italic(&mut self, italic: bool) -> &mut Self {
        if let ShapeType::TextBox { format, .. } = &mut self.shape_type {
            format.italic = Some(italic);
            self.modified = true;
        }
        self
    }

    /// Set underlined text.
    pub fn underline(&mut self, underline: bool) -> &mut Self {
        if let ShapeType::TextBox { format, .. } = &mut self.shape_type {
            format.underline = Some(underline);
            self.modified = true;
        }
        self
    }

    /// Set the text sRGB color.
    pub fn color(&mut self, color: Argb) -> &mut Self {
        if let ShapeType::TextBox { format, .. } = &mut self.shape_type {
            format.color = Some(color);
            self.modified = true;
        }
        self
    }

    /// Parse and set the text sRGB color.
    ///
    /// # Errors
    ///
    /// Returns an error when `color` is not six or eight hexadecimal digits.
    pub fn try_color(&mut self, color: &str) -> Result<&mut Self> {
        let color = color
            .parse::<Argb>()
            .map_err(|_| Error::Invalid("text color must be RRGGBB or AARRGGBB".into()))?;
        Ok(self.color(color))
    }

    /// Return the shape as `PresentationML` owned by a slide part.
    pub(crate) fn to_xml(&self) -> Result<String> {
        let designer = self.preflight_designer_properties()?;
        self.to_xml_with_designer(designer.as_deref())
    }

    pub(crate) fn preflight_designer_properties(&self) -> Result<Option<String>> {
        self.designer_properties
            .as_ref()
            .map(|properties| {
                crate::shape::designer::write_properties(properties, None, self.designer_limits)
                    .and_then(designer_string)
            })
            .transpose()
    }

    pub(crate) fn to_xml_with_designer(&self, designer: Option<&str>) -> Result<String> {
        let mut xml = String::new();
        match &self.shape_type {
            ShapeType::TextBox {
                text,
                x,
                y,
                width,
                height,
                format,
            } => {
                xml.push_str(&shape_start(
                    self.shape_id,
                    "TextBox",
                    *x,
                    *y,
                    *width,
                    *height,
                ));
                xml.push_str("<p:nvSpPr><p:cNvPr id=\"");
                xml.push_str(&self.shape_id.to_string());
                xml.push_str("\" name=\"TextBox\"/><p:cNvSpPr txBox=\"1\"/>");
                write_non_visual_properties(&mut xml, designer);
                xml.push_str("</p:nvSpPr>");
                xml.push_str("<p:spPr><a:xfrm><a:off x=\"");
                xml.push_str(&x.to_string());
                xml.push_str("\" y=\"");
                xml.push_str(&y.to_string());
                xml.push_str("\"/><a:ext cx=\"");
                xml.push_str(&width.to_string());
                xml.push_str("\" cy=\"");
                xml.push_str(&height.to_string());
                xml.push_str(
                    "\"/></a:xfrm><a:prstGeom prst=\"rect\"><a:avLst/></a:prstGeom></p:spPr>",
                );
                xml.push_str("<p:txBody><a:bodyPr/><a:lstStyle/><a:p><a:r><a:rPr lang=\"en-US\"");
                if format.bold == Some(true) {
                    xml.push_str(" b=\"1\"");
                }
                if format.italic == Some(true) {
                    xml.push_str(" i=\"1\"");
                }
                if format.underline == Some(true) {
                    xml.push_str(" u=\"sng\"");
                }
                if let Some(size) = format.size {
                    if !size.is_finite() || !(0.0..=400.0).contains(&size) {
                        return Err(Error::Invalid(
                            "text font size is outside the bounded domain".into(),
                        ));
                    }
                    xml.push_str(" sz=\"");
                    xml.push_str(&(size * 100.0).round().to_string());
                    xml.push('"');
                }
                if let Some(color) = &format.color {
                    xml.push_str("><a:solidFill><a:srgbClr val=\"");
                    xml.push_str(&color.rgb().to_string());
                    if let Some(alpha) = color.alpha() {
                        xml.push_str("\"><a:alpha val=\"");
                        xml.push_str(&(u32::from(alpha) * 100_000 / 255).to_string());
                        xml.push_str("\"/></a:srgbClr>");
                    } else {
                        xml.push_str("\"/>");
                    }
                    xml.push_str("</a:solidFill><a:endParaRPr lang=\"en-US\"/></a:rPr><a:t>");
                } else {
                    xml.push_str("/><a:t>");
                }
                xml.push_str(&escape_xml(text));
                xml.push_str("</a:t></a:r></a:p></p:txBody></p:sp>");
            },
            ShapeType::Rectangle {
                x,
                y,
                width,
                height,
                fill_color,
            } => write_preset_shape(
                &mut xml,
                self.shape_id,
                "Rectangle",
                "rect",
                *x,
                *y,
                *width,
                *height,
                fill_color.as_deref(),
                designer,
            ),
            ShapeType::Ellipse {
                x,
                y,
                width,
                height,
                fill_color,
            } => write_preset_shape(
                &mut xml,
                self.shape_id,
                "Ellipse",
                "ellipse",
                *x,
                *y,
                *width,
                *height,
                fill_color.as_deref(),
                designer,
            ),
        }
        Ok(xml)
    }

    pub(crate) fn is_modified(&self) -> bool {
        self.modified
    }

    #[cfg(test)]
    pub(crate) fn mark_clean(&mut self) {
        self.modified = false;
    }
}

#[cfg(feature = "automatic-fonts")]
impl CollectGlyphs for Shape {
    fn collect_glyphs(&self) -> GlyphMap {
        let mut glyphs = GlyphMap::new();
        let ShapeType::TextBox { text, format, .. } = &self.shape_type else {
            return glyphs;
        };
        let Some(family) = format.font.as_deref() else {
            return glyphs;
        };
        if text.is_empty() {
            return glyphs;
        }
        let style = match (format.bold == Some(true), format.italic == Some(true)) {
            (false, false) => Style::Regular,
            (true, false) => Style::Bold,
            (false, true) => Style::Italic,
            (true, true) => Style::BoldItalic,
        };
        glyphs
            .entry(Request::new(family, style))
            .or_default()
            .extend(text.chars());
        glyphs
    }
}

fn shape_start(id: u32, name: &str, _x: i64, _y: i64, _width: i64, _height: i64) -> String {
    let _ = (id, name);
    "<p:sp>".to_string()
}

fn write_preset_shape(
    xml: &mut String,
    id: u32,
    name: &str,
    preset: &str,
    x: i64,
    y: i64,
    width: i64,
    height: i64,
    fill_color: Option<&str>,
    designer: Option<&str>,
) {
    xml.push_str(&shape_start(id, name, x, y, width, height));
    xml.push_str("<p:nvSpPr><p:cNvPr id=\"");
    xml.push_str(&id.to_string());
    xml.push_str("\" name=\"");
    xml.push_str(&escape_xml(name));
    xml.push_str("\"/><p:cNvSpPr/>");
    write_non_visual_properties(xml, designer);
    xml.push_str("</p:nvSpPr><p:spPr><a:xfrm><a:off x=\"");
    xml.push_str(&x.to_string());
    xml.push_str("\" y=\"");
    xml.push_str(&y.to_string());
    xml.push_str("\"/><a:ext cx=\"");
    xml.push_str(&width.to_string());
    xml.push_str("\" cy=\"");
    xml.push_str(&height.to_string());
    xml.push_str("\"/></a:xfrm><a:prstGeom prst=\"");
    xml.push_str(preset);
    xml.push_str("\"><a:avLst/></a:prstGeom>");
    if let Some(color) = fill_color {
        xml.push_str("<a:solidFill><a:srgbClr val=\"");
        xml.push_str(&escape_xml(color));
        xml.push_str("\"/></a:solidFill>");
    }
    xml.push_str("</p:spPr></p:sp>");
}

fn write_non_visual_properties(xml: &mut String, designer: Option<&str>) {
    let Some(designer) = designer else {
        xml.push_str("<p:nvPr/>");
        return;
    };
    xml.push_str("<p:nvPr><p:extLst><p:ext uri=\"");
    xml.push_str(PROPERTIES_EXTENSION_URI);
    xml.push_str("\">");
    xml.push_str(designer);
    xml.push_str("</p:ext></p:extLst></p:nvPr>");
}

fn designer_string(bytes: Vec<u8>) -> Result<String> {
    String::from_utf8(bytes)
        .map_err(|_err| Error::Invalid("Designer serializer produced non-UTF-8 XML".into()))
}

pub(crate) fn escape_xml(value: &str) -> String {
    let mut escaped = String::with_capacity(value.len());
    for character in value.chars() {
        match character {
            '&' => escaped.push_str("&amp;"),
            '<' => escaped.push_str("&lt;"),
            '>' => escaped.push_str("&gt;"),
            '"' => escaped.push_str("&quot;"),
            '\'' => escaped.push_str("&apos;"),
            _ => escaped.push(character),
        }
    }
    escaped
}
