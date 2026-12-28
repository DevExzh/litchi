//! Patch only the requested parts of a ChartEx chart that cannot be rebuilt.
use super::{
    Document,
    NamespaceKind::{Chart, Drawing},
    element,
    order::Patch,
};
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
            patch.literal_title(id)?;
            patch.font(id, title)?;
        }
        Ok(patch.xml)
    }
}

impl Patch {
    // Excel uses the text of txPr once it is present, even if txData
    // already supplies a literal value. A default-only paragraph hides it.
    fn literal_title(&mut self, title: usize) -> Result<()> {
        let (_, body) = self.text_body(title)?;
        let paragraphs = self.doc.children(body, b"p", Drawing);
        if paragraphs.iter().any(|&p| {
            self.doc.direct(p).any(|r| {
                let node = self.doc.node(r);
                self.doc.matches_namespace(node, Drawing)
                    && matches!(node.local.as_slice(), b"r" | b"fld")
            })
        }) {
            return Ok(());
        }
        let missing = || Error::Invalid("chart title has no literal text".into());
        let tx = self.doc.child(title, b"tx", Chart)?.ok_or_else(missing)?;
        let data = self.doc.child(tx, b"txData", Chart)?.ok_or_else(missing)?;
        if self.doc.child(data, b"f", Chart)?.is_some() {
            return Err(missing());
        }
        let v = self.doc.child(data, b"v", Chart)?.ok_or_else(missing)?;
        let value = self.doc.node(v);
        let raw = self
            .xml
            .get(value.open_end..value.close_start.ok_or_else(missing)?)
            .filter(|s| !s.is_empty() && self.doc.direct(v).next().is_none())
            .ok_or_else(missing)?;
        let text = std::str::from_utf8(raw).map_err(|_| missing())?;
        let a = self.doc.namespace_prefix(Drawing).ok_or_else(missing)?;
        let mut run = element(&a, "rPr", "", "");
        run.push_str(&element(&a, "t", "", text));
        self.child_with_body(*paragraphs.first().ok_or_else(missing)?, "r", &run)?;
        Ok(())
    }
}
