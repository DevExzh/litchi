//! Office Math projection of the parsed RTF math destinations.
use std::fmt::Write;

use super::{MathElement, MathObject, MathStructureChild, MathStructureKind, Writer};
use litchi_core::xml::escape_xml;

type Controls = Writer<dyn std::io::Write>;

impl crate::Package {
    /// Project one native math destination to an Office Math fragment.
    /// This represents the equation for conversion. The retained RTF remains
    /// the source for saving, including the original fonts and picture.
    ///
    /// Returns None for opaque or absent destinations and fragments larger
    /// than `max_bytes`.
    #[must_use]
    pub fn equation_omml(&self, index: usize, max_bytes: usize) -> Option<String> {
        let zone = self.equation(index)?;
        let mut output = Projection {
            xml: String::new(),
            colors: self.colors(),
            runs: self
                .raw()
                .text_provenance()
                .equations
                .get(index)?
                .runs
                .iter(),
            max_bytes,
        };
        let display = zone.kind == crate::MathZoneKind::Display;
        if display {
            output.xml.push_str("<m:oMathPara>");
            if let Some(properties) = &zone.paragraph_properties {
                output.properties("oMathPara", properties)?;
            }
        }
        output.xml.push_str("<m:oMath>");
        output.objects(&zone.content, 0)?;
        output.xml.push_str("</m:oMath>");
        if display {
            output.xml.push_str("</m:oMathPara>");
        }
        (output.xml.len() <= max_bytes).then_some(output.xml)
    }
}

struct Projection<'a> {
    xml: String,
    colors: crate::color::Palette<'a>,
    runs: std::slice::Iter<'a, (u16, u16)>,
    max_bytes: usize,
}

impl Projection<'_> {
    fn element(&mut self, element: &MathElement<'_>, depth: usize) -> Option<()> {
        let name = Controls::math_element_control(element.role).strip_prefix('m')?;
        write!(self.xml, "<m:{name}>").ok()?;
        self.objects(&element.content, depth + 1)?;
        write!(self.xml, "</m:{name}>").ok()
    }

    fn properties(&mut self, name: &str, properties: &crate::MathProperties<'_>) -> Option<()> {
        write!(self.xml, "<m:{name}Pr>").ok()?;
        self.values(properties)?;
        if !properties.matrix_columns.is_empty() {
            self.xml.push_str("<m:mcs>");
            for column in &properties.matrix_columns {
                self.xml.push_str("<m:mc>");
                if let Some(props) = &column.properties {
                    self.xml.push_str("<m:mcPr>");
                    self.values(props)?;
                    self.xml.push_str("</m:mcPr>");
                }
                self.xml.push_str("</m:mc>");
            }
            self.xml.push_str("</m:mcs>");
        }
        write!(self.xml, "</m:{name}Pr>").ok()
    }

    fn values(&mut self, properties: &crate::MathProperties<'_>) -> Option<()> {
        for property in &properties.properties {
            if property.name == crate::MathPropertyName::Break {
                self.xml.push_str("<m:brk");
                if let Ok(at @ 1..) = property.value.parse::<u32>() {
                    write!(self.xml, r#" m:alnAt="{at}""#).ok()?;
                }
                self.xml.push_str("/>");
                continue;
            }
            let key = Controls::math_property_control(property.name).strip_prefix('m')?;
            write!(
                self.xml,
                r#"<m:{key} m:val="{}"/>"#,
                escape_xml(&property.value)
            )
            .ok()?;
            if self.xml.len() > self.max_bytes {
                return None;
            }
        }
        Some(())
    }

    fn objects(&mut self, objects: &[MathObject<'_>], depth: usize) -> Option<()> {
        if depth > crate::math::MAX_MATH_DEPTH || self.xml.len() > self.max_bytes {
            return None;
        }
        for object in objects {
            if self.xml.len() > self.max_bytes {
                return None;
            }
            match object {
                MathObject::Run(run) => {
                    let &(color, size) = self.runs.next()?;
                    self.xml.push_str("<m:r>");
                    if run.normal_text || run.properties.is_some() {
                        self.xml.push_str("<m:rPr>");
                        if run.normal_text {
                            self.xml.push_str("<m:nor/>");
                        }
                        if let Some(props) = &run.properties {
                            self.values(props)?;
                        }
                        self.xml.push_str("</m:rPr>");
                    }
                    self.xml.push_str("<w:rPr>");
                    if let Some(rgb) = self
                        .colors
                        .resolve(color)
                        .and_then(crate::color::Value::color)
                    {
                        let [r, g, b] = rgb.rgb();
                        write!(self.xml, r#"<w:color w:val="{r:02X}{g:02X}{b:02X}"/>"#).ok()?;
                    }
                    if size != 0 {
                        write!(self.xml, r#"<w:sz w:val="{size}"/>"#).ok()?;
                    }
                    write!(
                        self.xml,
                        "</w:rPr><m:t>{}</m:t></m:r>",
                        escape_xml(&run.text)
                    )
                    .ok()?;
                },
                MathObject::Structure(structure) => {
                    let name = match structure.kind {
                        MathStructureKind::LimitLower => "limLow",
                        MathStructureKind::LimitUpper => "limUpp",
                        kind => Controls::math_structure_control(kind).strip_prefix('m')?,
                    };
                    write!(self.xml, "<m:{name}>").ok()?;
                    if let Some(properties) = &structure.properties {
                        self.properties(name, properties)?;
                    }
                    for child in &structure.children {
                        match child {
                            MathStructureChild::Element(element) => self.element(element, depth)?,
                            MathStructureChild::MatrixRow(row) => {
                                self.xml.push_str("<m:mr>");
                                for cell in &row.cells {
                                    self.element(cell, depth)?;
                                }
                                self.xml.push_str("</m:mr>");
                            },
                        }
                    }
                    write!(self.xml, "</m:{name}>").ok()?;
                },
            }
        }
        Some(())
    }
}
