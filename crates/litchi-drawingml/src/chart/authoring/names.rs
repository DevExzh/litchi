//! Series names that refer to a worksheet cell.
//!
//! The chart writer stores a series name as a literal. A name taken from a
//! header cell becomes a reference to that cell with the name as its cached
//! text, so the chart follows the cell.

use std::io::Write as _;

use quick_xml::{Reader, events::Event};

use super::{Series, Spec};
use crate::chart::writer::escaped_text;
use crate::{Error, Result};

/// `(series position, cell reference, text of the cell)`.
#[derive(Debug, Clone, Default, PartialEq)]
pub(super) struct Cells(Vec<(usize, String, String)>);

impl Spec {
    /// Take the name of series `index` from the worksheet cell `reference`
    /// (`Sheet1!$B$1`); its current name is the cached text of that cell. A
    /// series that is renamed afterwards has a literal name again. An extended
    /// chart takes its references from the
    /// [`Binding`](super::Binding) only.
    ///
    /// ```
    /// use litchi_drawingml::chart::authoring::{Kind, Series, Spec, Variant};
    ///
    /// let spec = Spec::new(Variant::new(Kind::Line))
    ///     .with_categories(["Jan", "Feb"])
    ///     .with_series(Series::new("East", vec![120.0, 135.0]))
    ///     .with_series_name_reference(0, "Sheet1!$B$1");
    /// let xml = String::from_utf8(spec.to_xml(None)?)?;
    /// assert!(xml.contains("<c:tx><c:strRef><c:f>Sheet1!$B$1</c:f>"));
    /// # Ok::<(), Box<dyn std::error::Error>>(())
    /// ```
    #[must_use]
    pub fn with_series_name_reference(
        mut self,
        index: usize,
        reference: impl Into<String>,
    ) -> Self {
        if let Some(series) = self.series.get(index) {
            let name = series.name.clone();
            self.name_cells.set(index, reference.into(), name);
        }
        self
    }
}

impl Cells {
    pub(super) fn set(&mut self, index: usize, reference: String, text: String) {
        self.0.retain(|(held, ..)| *held != index);
        self.0.push((index, reference, text));
    }

    /// Replace the literal name of each series that still has the text of its
    /// cell.
    pub(super) fn bind(&self, xml: &mut Vec<u8>, series: &[Series], maximum: usize) -> Result<()> {
        if self.0.is_empty() {
            return Ok(());
        }
        let malformed = |error: quick_xml::Error| Error::Xml(error.to_string());
        let mut reader = Reader::from_reader(xml.as_slice());
        let mut out = Vec::with_capacity(xml.len() + self.0.len() * 128);
        let mut copied = 0;
        // The writer puts the name directly after the index and the order.
        let mut index: Option<usize> = None;
        loop {
            let start = usize::try_from(reader.buffer_position()).unwrap_or(usize::MAX);
            match reader.read_event().map_err(malformed)? {
                Event::Empty(element) if element.name().as_ref() == b"c:idx" => {
                    index = element
                        .try_get_attribute("val")
                        .ok()
                        .flatten()
                        .and_then(|value| std::str::from_utf8(&value.value).ok()?.parse().ok());
                },
                Event::Empty(element) if element.name().as_ref() == b"c:order" => {},
                Event::Start(element) if element.name().as_ref() == b"c:tx" => {
                    let Some(index) = index.take() else { continue };
                    let Some((_, reference, text)) = self.0.iter().find(|(held, _, text)| {
                        *held == index && series.get(index).is_some_and(|s| s.name == *text)
                    }) else {
                        continue;
                    };
                    reader.read_to_end(element.name()).map_err(malformed)?;
                    out.extend_from_slice(&xml[copied..start]);
                    write!(
                        out,
                        r#"<c:tx><c:strRef><c:f>{}</c:f><c:strCache><c:ptCount val="1"/><c:pt idx="0"><c:v>{}</c:v></c:pt></c:strCache></c:strRef></c:tx>"#,
                        escaped_text(reference),
                        escaped_text(text)
                    )?;
                    copied = usize::try_from(reader.buffer_position()).unwrap_or(usize::MAX);
                },
                Event::Eof => break,
                _ => index = None,
            }
        }
        out.extend_from_slice(&xml[copied..]);
        if out.len() > maximum {
            return Err(Error::limit(crate::LimitKind::XmlBytes, out.len(), maximum));
        }
        *xml = out;
        Ok(())
    }
}
