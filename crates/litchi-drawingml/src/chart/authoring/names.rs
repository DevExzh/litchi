//! Series names that refer to a worksheet cell.
//!
//! The chart writer stores a series name as a literal. A name taken from a
//! header cell becomes a reference to that cell with the name as its cached
//! text, so the chart follows the cell.

use std::io::Write as _;
use std::sync::Arc;

use super::{Series, Spec};
use crate::chart::writer::escaped_text;
use crate::{Error, Result};

/// `(series position, cell reference, text of the cell)`; few charts have any.
#[derive(Debug, Clone, Default, PartialEq)]
pub(super) struct Cells(Option<Arc<Vec<(usize, String, String)>>>);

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
        let cells = Arc::make_mut(self.0.get_or_insert_default());
        cells.retain(|(held, ..)| *held != index);
        cells.push((index, reference, text));
    }

    /// Replace the literal name of each series that still has the text of its
    /// cell.
    pub(super) fn bind(&self, xml: &mut Vec<u8>, series: &[Series], maximum: usize) -> Result<()> {
        let Some(cells) = self.0.as_deref() else {
            return Ok(());
        };
        const SERIES: &[u8] = b"<c:ser><c:idx val=\"";
        let mut out = Vec::with_capacity(xml.len() + cells.len() * 128);
        let mut copied = 0;
        let mut cursor = 0;
        while let Some(end) = after(xml, SERIES, cursor) {
            cursor = end;
            let held = cells.iter().find(|(index, _, text)| {
                xml[cursor..].starts_with(format!("{index}\"").as_bytes())
                    && series.get(*index).is_some_and(|s| s.name == *text)
            });
            let Some((_, reference, text)) = held else {
                continue;
            };
            let Some((start, end)) = name_span(xml, cursor) else {
                continue;
            };
            out.extend_from_slice(&xml[copied..start]);
            write!(
                out,
                r#"<c:tx><c:strRef><c:f>{}</c:f><c:strCache><c:ptCount val="1"/><c:pt idx="0"><c:v>{}</c:v></c:pt></c:strCache></c:strRef></c:tx>"#,
                escaped_text(reference),
                escaped_text(text)
            )?;
            copied = end;
            cursor = end;
        }
        out.extend_from_slice(&xml[copied..]);
        if out.len() > maximum {
            return Err(Error::limit(crate::LimitKind::XmlBytes, out.len(), maximum));
        }
        *xml = out;
        Ok(())
    }
}

/// The position after the first `needle` from `at` on.
#[inline(never)]
fn after(xml: &[u8], needle: &[u8], at: usize) -> Option<usize> {
    let found = xml[at..]
        .windows(needle.len())
        .position(|window| window == needle)?;
    Some(at + found + needle.len())
}

/// The bytes of a series name. The writer puts it directly after the index, in
/// which `at` lies, and the order.
fn name_span(xml: &[u8], at: usize) -> Option<(usize, usize)> {
    let start = after(xml, b"/>", after(xml, b"/>", at)?)?;
    xml[start..].starts_with(b"<c:tx>").then_some(())?;
    Some((start, after(xml, b"</c:tx>", start)?))
}
