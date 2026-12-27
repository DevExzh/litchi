//! Patch only the requested parts of a ChartEx chart that cannot be rebuilt.
use super::{Document, NamespaceKind::Chart, order::Patch};
use crate::chart::chartex::Settings;
use crate::chart::edit::formatting::{Area, Font};
use crate::{Error, Result};

impl Settings {
    /// Edit chart and plot paints and title runs in the original ChartEx XML.
    /// Omitted fields retain their original markup.
    ///
    /// # Errors
    /// Returns an error on malformed markup or a missing title when a font is requested.
    pub fn patch_areas_and_title(
        xml: &[u8],
        chart: &Area,
        plot: &Area,
        title: &Font,
    ) -> Result<Vec<u8>> {
        let mut doc = Document::parse(xml)?;
        if doc.namespace_uri(&doc.node(doc.root).qname)
            != Some(crate::chart::chartex::NAMESPACE.as_bytes())
        {
            return Err(Error::Invalid("expected an extended chart".into()));
        }
        doc.extended = true;
        let mut patch = Patch {
            doc,
            xml: xml.to_vec(),
            worksheet: false,
        };
        patch.area(patch.doc.root, chart)?;
        if *plot != Area::default() {
            let region = patch
                .doc
                .child(patch.doc.plot_area()?, b"plotAreaRegion", Chart)?
                .ok_or_else(|| Error::Invalid("chart has no plot region".into()))?;
            let surface = patch.child(region, "plotSurface")?;
            patch.area(surface, plot)?;
        }
        if *title != Font::default() {
            let parent = patch.doc.chart()?;
            let id = patch
                .doc
                .child(parent, b"title", Chart)?
                .ok_or_else(|| Error::Invalid("chart has no title".into()))?;
            patch.font(id, title)?;
        }
        Ok(patch.xml)
    }
}
