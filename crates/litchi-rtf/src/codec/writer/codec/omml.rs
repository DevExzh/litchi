//! Office Math projection of the parsed RTF math destinations.
use std::fmt::Write;

use super::{MathElement, MathObject, MathStructureChild, MathStructureKind, Writer};
use litchi_core::xml::escape_xml;

type Controls = Writer<dyn std::io::Write>;

impl crate::Package {
    /// Project one native math destination to an inline Office Math fragment.
    /// This represents the equation for conversion. The retained RTF remains
    /// the source for saving, including the original fonts and picture.
    ///
    /// Returns None for opaque or absent destinations and fragments larger
    /// than `max_bytes`.
    #[must_use]
    pub fn equation_omml(&self, index: usize, max_bytes: usize) -> Option<String> {
        let zone = self.equation(index)?;
        let mut output = Projection {
            xml: String::from("<m:oMath>"),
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
        output.objects(&zone.content, 0)?;
        output.xml.push_str("</m:oMath>");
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
                    if run.normal_text {
                        self.xml.push_str("<m:rPr><m:nor/></m:rPr>");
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
                    write!(
                        self.xml,
                        r#"<w:sz w:val="{size}"/></w:rPr><m:t>{}</m:t></m:r>"#,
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
                        write!(self.xml, "<m:{name}Pr>").ok()?;
                        for property in &properties.properties {
                            let key =
                                Controls::math_property_control(property.name).strip_prefix('m')?;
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
                        write!(self.xml, "</m:{name}Pr>").ok()?;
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
