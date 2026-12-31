//! Patch only the requested parts of a ChartEx chart that cannot be rebuilt.
use super::{
    Document,
    NamespaceKind::{Chart, Drawing},
    element, escape_xml,
    order::Patch,
    replace_text,
};
use crate::chart::authoring::{Appearance, Kind, Line, Spec};
use crate::chart::chartex::Settings;
use crate::chart::edit::formatting::{Area, Color, Fill, Font};
use crate::{Error, Result};

impl Settings {
    /// Replace or clear a literal ChartEx title, including Office's display run.
    ///
    /// # Errors
    /// Returns an error if the title is linked or cannot be edited unambiguously.
    pub fn patch_title(xml: &[u8], text: Option<&str>) -> Result<Vec<u8>> {
        let mut patch = Patch::extended(xml)?;
        let chart = patch.doc.chart()?;
        if let Some(text) = text {
            patch.title_text(chart, text, true, &Font::default())?;
        } else {
            if let Some(title) = patch.doc.child(chart, b"title", Chart)?
                && let Some(tx) = patch.doc.child(title, b"tx", Chart)?
                && let Some(data) = patch.doc.child(tx, b"txData", Chart)?
                && patch.doc.child(data, b"f", Chart)?.is_some()
            {
                return Err(Error::Invalid("the title is linked".into()));
            }
            patch.remove(chart, "title")?;
        }
        Ok(patch.xml)
    }

    /// Move or remove a ChartEx legend without rebuilding the chart.
    ///
    /// # Errors
    /// Returns an error for malformed or ambiguous chart markup.
    pub fn patch_legend(
        xml: &[u8],
        position: Option<crate::chart::types::LegendPosition>,
    ) -> Result<Vec<u8>> {
        let mut patch = Patch::extended(xml)?;
        let chart = patch.doc.chart()?;
        if let Some(position) = position {
            let id = patch.child(chart, "legend")?;
            let (pos, align) = crate::chart::chartex::legend_position(position);
            patch.attr(id, "pos", pos)?;
            patch.attr(id, "align", align)?;
        } else {
            patch.remove(chart, "legend")?;
        }
        Ok(patch.xml)
    }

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
        let mut patch = Patch::extended(xml)?;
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

impl Font {
    fn changed_from(&self, old: &Self) -> Self {
        Self {
            size: self.size.filter(|v| old.size != Some(*v)),
            color: self.color.filter(|v| old.color != Some(*v)),
            bold: self.bold.filter(|v| old.bold != Some(*v)),
            name: self.name.clone().filter(|v| old.name.as_ref() != Some(v)),
        }
    }
}

impl Patch {
    fn extended(xml: &[u8]) -> Result<Self> {
        let mut doc = Document::parse(xml)?;
        if doc.namespace_uri(&doc.node(doc.root).qname)
            != Some(crate::chart::chartex::NAMESPACE.as_bytes())
        {
            return Err(Error::Invalid("expected an extended chart".into()));
        }
        doc.extended = true;
        Ok(Self {
            doc,
            xml: xml.to_vec(),
            worksheet: false,
        })
    }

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

impl Spec {
    /// Patch the changed category and primary value axis fields of a ChartEx part.
    /// Other chart properties, including the source data, stay in their original form.
    ///
    /// # Errors
    /// Returns an error when the axis or literal title cannot be identified uniquely.
    pub fn patch_extended_axes(&self, xml: &[u8], old: &Self) -> Result<Vec<u8>> {
        let mut patch = Patch::extended(xml)?;
        let plot = patch.doc.plot_area()?;
        let default = Settings::default();
        let before = old.extended_settings().unwrap_or(&default);
        let after = self.extended_settings().unwrap_or(&default);
        // The stored font describes the tick labels. Titles can have their
        // own, so only write the parts that change.
        let font = &after.text.axis.changed_from(&before.text.axis);
        let style = *font != Font::default();
        let mut axes = [None; 2];
        let mut percentage = None;
        for id in patch.doc.children(plot, b"axis", Chart) {
            let numeric = patch.doc.child(id, b"valScaling", Chart)?.is_some();
            if numeric
                && self.variant().kind == Kind::Pareto
                && patch.doc.child(id, b"units", Chart)?.is_some()
            {
                percentage = Some(id);
                continue;
            }
            if numeric == patch.doc.child(id, b"catScaling", Chart)?.is_some()
                || axes[usize::from(numeric)].replace(id).is_some()
            {
                return Err(Error::Invalid("ambiguous extended chart axes".into()));
            }
        }
        // Editing a subtree can change every subsequent node index.
        let mut ordered = [(axes[0], 0), (axes[1], 1), (percentage, 2)];
        ordered.sort_unstable_by_key(|&(id, _)| std::cmp::Reverse(id));
        for (id, i) in ordered {
            if i == 2 {
                // It shares only the font with the primary axes.
                if style && let Some(id) = id {
                    patch.font(id, &after.text.axis)?;
                }
                continue;
            }
            if i == 1 && self.variant().kind == Kind::Funnel {
                continue;
            }
            let id = id.ok_or_else(|| Error::Invalid("missing extended chart axis".into()))?;
            if before.hidden[i] != after.hidden[i] {
                if after.hidden[i] {
                    patch.attr(id, "hidden", "1")?;
                } else {
                    let (range, _) = patch.removal(id, "hidden")?;
                    patch.replace(super::replace_range(&patch.xml, range, b"")?)?;
                }
            }
            if i == 1 {
                patch.value_axis(id, old.appearance(), self.appearance(), before, after)?;
            }
            let (from, to) = if i == 0 {
                (old.category_axis_title(), self.category_axis_title())
            } else {
                (old.value_axis_title(), self.value_axis_title())
            };
            if style {
                patch.font(id, &after.text.axis)?;
            }
            if to.is_none() && from.is_some() {
                let title = patch.child(id, "title")?;
                if let Some(tx) = patch.doc.child(title, b"tx", Chart)?
                    && let Some(data) = patch.doc.child(tx, b"txData", Chart)?
                    && patch.doc.child(data, b"f", Chart)?.is_some()
                {
                    return Err(Error::Invalid(
                        "clearing the linked axis title would remove its formula".into(),
                    ));
                }
                patch.remove(id, "title")?;
            } else if let Some(text) = to
                && (style || from != to)
            {
                patch.title_text(
                    id,
                    text,
                    from != to,
                    if style { font } else { &default.text.axis },
                )?;
            }
        }
        Ok(patch.xml)
    }
}

impl Patch {
    fn value_axis(
        &mut self,
        id: usize,
        a: &Appearance,
        b: &Appearance,
        before: &Settings,
        after: &Settings,
    ) -> Result<()> {
        let scaling = self.child(id, "valScaling")?;
        let mut attributes = Vec::new();
        for (name, from, to) in [
            ("max", a.axis_max, b.axis_max),
            ("min", a.axis_min, b.axis_min),
            ("majorUnit", a.major_unit, b.major_unit),
            ("minorUnit", before.minor_unit(), after.minor_unit()),
        ] {
            if from != to {
                if let Some(value) = to {
                    attributes.push(self.update().attribute(
                        scaling,
                        name,
                        &value.to_string(),
                        false,
                    )?);
                } else {
                    attributes.push(self.removal(scaling, name)?);
                }
            }
        }
        if !attributes.is_empty() {
            self.replace(super::apply_ranges(&self.xml, attributes)?)?;
        }
        if before.text.number_format != after.text.number_format
            || before.linked_number_format != after.linked_number_format
        {
            if let Some(code) = &after.text.number_format {
                let fmt = self.child(id, "numFmt")?;
                self.attr(fmt, "formatCode", code)?;
                self.attr(fmt, "sourceLinked", "0")?;
            } else {
                self.remove(id, "numFmt")?;
            }
        }
        if a.hide_gridlines != b.hide_gridlines || a.gridlines != b.gridlines {
            self.grid(
                id,
                "majorGridlines",
                !b.hide_gridlines,
                b.gridlines.as_ref().and_then(Option::as_ref),
            )?;
        }
        if a.minor_gridlines != b.minor_gridlines {
            self.grid(
                id,
                "minorGridlines",
                b.minor_gridlines.is_some(),
                b.minor_gridlines.as_ref().and_then(Option::as_ref),
            )?;
        }

        Ok(())
    }

    fn removal(&self, id: usize, key: &str) -> Result<(std::ops::Range<usize>, String)> {
        let attr = self
            .doc
            .find_attribute(&self.xml, id, key.as_bytes())?
            .ok_or_else(|| Error::Invalid("missing extended chart axis attribute".into()))?;
        // Preserve adjacent whitespace beyond the separator inserted by attr.
        let start = attr.name_start - usize::from(self.xml[attr.name_start - 1] == b' ');
        Ok((start..attr.value_range.end + 1, String::new()))
    }

    fn grid(&mut self, axis: usize, name: &str, visible: bool, style: Option<&Line>) -> Result<()> {
        if !visible {
            return self.remove(axis, name);
        }
        let grid = self.child(axis, name)?;
        if let Some(line) = style {
            let sp = self.child(grid, "spPr")?;
            self.line(
                sp,
                Fill::Solid(Color::Rgb(line.color)),
                line.width.map(|w| (w * 12700.0).round() as u32),
                line.dash,
            )?;
        }
        Ok(())
    }

    fn title_text(&mut self, parent: usize, text: &str, changed: bool, font: &Font) -> Result<()> {
        let title = self.child(parent, "title")?;
        if changed {
            let tx = self.child(title, "tx")?;
            let invalid = || Error::Invalid("the title is linked or has multiple text runs".into());
            if !self.doc.descendants(title, b"fld", Drawing).is_empty() {
                return Err(invalid());
            }
            let value = escape_xml(text);
            if self.doc.child(tx, b"rich", Chart)?.is_none() {
                let data = self.child(tx, "txData")?;
                if self.doc.child(data, b"f", Chart)?.is_some() {
                    return Err(invalid());
                }
                let v = self.child(data, "v")?;
                self.replace(replace_text(&self.xml, &self.doc, v, &value)?)?;
            }
            let (_, body) = self.text_body(title)?;
            match self.doc.descendants(body, b"t", Drawing).as_slice() {
                [] => self.literal_title(title)?,
                &[run] => self.replace(replace_text(&self.xml, &self.doc, run, &value)?)?,
                _ => return Err(invalid()),
            }
        }
        if *font != Font::default() {
            self.literal_title(title)?;
            self.font(title, font)?;
        }
        Ok(())
    }
}
