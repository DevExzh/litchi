//! Chart-space text, fill and camera edits on the chart editor's byte ranges.

use super::NamespaceKind::{Chart as C, Drawing as A};
use super::{
    Document, element, fill_child,
    order::{Patch, Update},
    parse_namespace_attributes, remove_node, replace_attribute_if_changed, set_style,
};
use crate::chart::edit::formatting::{Area, Color, Fill, Font, Formatting};
use crate::color::{Rgb, Scheme};
use crate::{Error, Result};

const MC: &[u8] = b"http://schemas.openxmlformats.org/markup-compatibility/2006";
const C14: &[u8] = b"http://schemas.microsoft.com/office/drawing/2007/8/2/chart";

impl Document {
    fn in_scope(&self, xml: &[u8], mut index: usize, uri: &[u8]) -> Result<bool> {
        let prefix = self.prefix(index);
        loop {
            let n = self.node(index);
            if let Some((_, value)) = parse_namespace_attributes(xml, n)?
                .into_iter()
                .find(|(name, _)| *name == prefix)
            {
                return Ok(value == uri);
            }
            let Some(parent) = n.parent else {
                return Ok(false);
            };
            index = parent;
        }
    }

    fn chart_color(&self, xml: &[u8], parent: usize) -> Option<Color> {
        let i = self
            .direct(parent)
            .find(|&i| self.matches_namespace(self.node(i), A))?;
        let value = self.attribute_from(xml, i, b"val").ok()??;
        let value = std::str::from_utf8(&value).ok()?.trim();
        match self.node(i).local.as_slice() {
            b"srgbClr" => Rgb::parse(value).ok().map(Color::Rgb),
            b"schemeClr" => Scheme::from_token(value).map(Color::Scheme),
            _ => None,
        }
    }

    fn shape_fill(shape: &crate::chart::ShapeProperties) -> Option<Fill> {
        let xml = shape.as_xml();
        let doc = Self::index_root(xml, false, b"spPr").ok()?;
        let i = fill_child(&doc, doc.root).ok()??;
        match doc.node(i).local.as_slice() {
            b"noFill" => Some(Fill::None),
            b"solidFill" => doc.chart_color(xml, i).map(Fill::Solid),
            b"gradFill" => {
                let stops = doc.child(i, b"gsLst", A).ok()??;
                let colors = doc
                    .children(stops, b"gs", A)
                    .into_iter()
                    .map(|i| doc.chart_color(xml, i))
                    .collect::<Option<Vec<_>>>()?;
                let linear = doc.child(i, b"lin", A).ok()??;
                let angle = doc
                    .attribute_from(xml, linear, b"ang")
                    .ok()?
                    .map(|v| super::parse_u32(&v))
                    .transpose()
                    .ok()?
                    .unwrap_or(0);
                Some(Fill::Linear(colors, ((angle / 60_000) % 360) as u16))
            },
            _ => None,
        }
    }
}

/// Keep the Office style choice and its classic fallback in sync.
pub(super) fn alternate_style(
    xml: &[u8],
    doc: &Document,
    style: Option<u32>,
) -> Result<Option<Vec<u8>>> {
    for ac in doc.direct(doc.root) {
        if doc.node(ac).local != b"AlternateContent" || !doc.in_scope(xml, ac, MC)? {
            continue;
        }
        let mut styles = Vec::new();
        let mut only_style = true;
        for branch in doc.direct(ac) {
            if !matches!(doc.node(branch).local.as_slice(), b"Choice" | b"Fallback")
                || !doc.in_scope(xml, branch, MC)?
            {
                only_style = false;
                continue;
            }
            for i in doc.direct(branch) {
                if doc.node(i).local == b"style" && doc.in_scope(xml, i, C14)? {
                    styles.push((i, 100));
                } else if doc.node(i).local == b"style" && doc.matches_namespace(doc.node(i), C) {
                    styles.push((i, 0));
                } else {
                    only_style = false;
                }
            }
        }
        if styles.is_empty() {
            continue;
        }
        if style.is_none() && only_style {
            return remove_node(xml, doc, ac).map(Some);
        }
        let mut out = xml.to_vec();
        for (i, offset) in styles.into_iter().rev() {
            out = match style {
                Some(id) => {
                    replace_attribute_if_changed(&out, doc, i, b"val", &(id + offset).to_string())?
                },
                None => remove_node(&out, doc, i)?,
            }
        }
        return Ok(Some(out));
    }
    Ok(None)
}

impl Update<'_> {
    fn color_xml(&self, a: &[u8], color: Color) -> String {
        let (name, value) = match color {
            Color::Rgb(v) => ("srgbClr", v.to_string()),
            Color::Scheme(v) => ("schemeClr", v.token().to_owned()),
        };
        self.leaf(a, name, &format!(r#" val="{value}""#))
    }

    fn fill_xml(&self, a: &[u8], fill: &Fill) -> Result<String> {
        Ok(match fill {
            Fill::None => self.leaf(a, "noFill", ""),
            Fill::Solid(Color::Rgb(c)) => self.solid_fill(a, (*c).into()),
            Fill::Solid(c) => element(a, "solidFill", "", &self.color_xml(a, *c)),
            Fill::Linear(colors, degrees) => {
                if !(2..=256).contains(&colors.len()) || *degrees >= 360 {
                    return Err(Error::Invalid("invalid chart gradient".into()));
                }
                let mut stops = String::new();
                for (i, c) in colors.iter().enumerate() {
                    let pos = i * 100_000 / (colors.len() - 1);
                    stops.push_str(&element(
                        a,
                        "gs",
                        &format!(r#" pos="{pos}""#),
                        &self.color_xml(a, *c),
                    ));
                }
                let mut body = element(a, "gsLst", "", &stops);
                let angle = u32::from(*degrees) * 60_000;
                body.push_str(&element(
                    a,
                    "lin",
                    &format!(r#" ang="{angle}" scaled="1""#),
                    "",
                ));
                element(a, "gradFill", "", &body)
            },
        })
    }
}

impl Patch {
    fn fill(&mut self, i: usize, fill: &Fill) -> Result<()> {
        let drawing = self.drawing()?;
        let update = self.update();
        let xml = update.fill_xml(&drawing, fill)?;
        self.replace(update.fill(i, Some(xml))?)
    }

    fn area(&mut self, parent: usize, area: &Area) -> Result<()> {
        if area.fill.is_none() && area.border.is_none() {
            return Ok(());
        }
        self.drawing()?;
        let sp = self.child(parent, "spPr")?;
        if let Some(fill) = &area.fill {
            self.fill(sp, fill)?;
        }
        if let Some(border) = area.border {
            if let Some(b) = border {
                self.line(sp, Fill::Solid(b.color), Some(b.width), b.dash)?;
            } else {
                self.line(sp, Fill::None, None, None)?;
            }
        }
        Ok(())
    }

    pub(super) fn line(
        &mut self,
        sp: usize,
        fill: Fill,
        width: Option<u32>,
        dash: Option<crate::line::PresetDash>,
    ) -> Result<()> {
        let ln = self.child(sp, "ln")?;
        self.fill(ln, &fill)?;
        if let Some(width) = width {
            if width > 20_116_800 {
                return Err(Error::Invalid("invalid chart border width".into()));
            }
            self.attr(ln, "w", &width.to_string())?;
        }
        if let Some(dash) = dash {
            self.remove(ln, "custDash")?;
            self.val(ln, "prstDash", dash.as_str())?;
        }
        Ok(())
    }

    fn run(&mut self, i: usize, font: &Font, title: bool) -> Result<()> {
        if let Some(size) = font.size {
            self.attr(i, "sz", &size.to_string())?;
        }
        if let Some(b) = font.bold {
            self.attr(i, "b", if b { "1" } else { "0" })?;
        }
        if let Some(c) = font.color {
            self.fill(i, &Fill::Solid(c))?;
        }
        if let Some(name) = &font.name {
            let latin = self.child(i, "latin")?;
            self.attr(latin, "typeface", name)?;
            if title {
                let ea = self.child(i, "ea")?;
                self.attr(ea, "typeface", name)?;
            }
        }
        Ok(())
    }

    pub(super) fn text_body(&mut self, parent: usize) -> Result<(usize, usize)> {
        self.drawing()?;
        let rich = if self.doc.node(parent).local == b"title"
            && let Some(tx) = self.doc.child(parent, b"tx", C)?
        {
            self.doc.child(tx, b"rich", C)?
        } else {
            None
        };
        let body = match rich {
            Some(i) => i,
            None => self.child(parent, "txPr")?,
        };
        let props = self.child(body, "bodyPr")?;
        self.child(body, "p")?;
        Ok((props, body))
    }

    pub(super) fn font(&mut self, parent: usize, font: &Font) -> Result<()> {
        let title = self.doc.node(parent).local == b"title";
        let (_, body) = self.text_body(parent)?;
        let paragraphs = self.doc.children(body, b"p", A);
        for p in paragraphs.into_iter().rev() {
            let runs: Vec<_> = self
                .doc
                .direct(p)
                .filter(|&r| {
                    let n = self.doc.node(r);
                    self.doc.matches_namespace(n, A) && matches!(n.local.as_slice(), b"r" | b"fld")
                })
                .collect();
            for r in runs.into_iter().rev() {
                if let Some(i) = self.doc.child(r, b"rPr", A)? {
                    self.run(i, font, title)?;
                }
            }
            let pp = self.child(p, "pPr")?;
            let i = self.child(pp, "defRPr")?;
            self.run(i, font, title)?;
        }
        Ok(())
    }

    fn groups(&mut self, plot: usize, change: &Formatting) -> Result<()> {
        let mut series = Vec::new();
        let labels = change.labels != Font::default();
        let mut three_d = false;
        for group in self.doc.direct(plot) {
            let n = self.doc.node(group);
            if !self.doc.matches_namespace(n, C) || !n.local.ends_with(b"Chart") {
                continue;
            }
            three_d |= n.local.ends_with(b"3DChart");
            if labels && n.local.starts_with(b"surface") {
                return Err(Error::Invalid(
                    "surface charts do not have data labels".into(),
                ));
            }
            if !change.series.is_empty() || change.all_series.is_some() || labels {
                series.extend(self.doc.children(group, b"ser", C));
            }
        }
        if (change.rotate_x.is_some() || change.rotate_y.is_some() || change.perspective.is_some())
            && !three_d
        {
            return Err(Error::Invalid("view settings require a 3D chart".into()));
        }
        if series.is_empty() && (!change.series.is_empty() || change.all_series.is_some()) {
            return Err(Error::Invalid("chart has no series".into()));
        }
        // Series edits can shift subsequent groups. Collect fresh group indices before editing those.
        for (index, ser) in series.into_iter().enumerate().rev() {
            if labels
                && let Some(i) = self.doc.child(ser, b"dLbls", C)?
                && self.doc.child(i, b"delete", C)?.is_none()
            {
                self.font(i, &change.labels)?;
            }
            if let Some(fill) = change.series.get(index).or(change.all_series.as_ref()) {
                let sp = self.child(ser, "spPr")?;
                self.fill(sp, fill)?;
            }
        }
        if labels {
            let groups: Vec<_> = self
                .doc
                .direct(plot)
                .filter(|&i| {
                    self.doc.matches_namespace(self.doc.node(i), C)
                        && self.doc.node(i).local.ends_with(b"Chart")
                })
                .collect();
            let prefix = self.doc.prefix(self.doc.root);
            let mut hidden = String::new();
            for name in [
                "showLegendKey",
                "showVal",
                "showCatName",
                "showSerName",
                "showPercent",
                "showBubbleSize",
            ] {
                hidden.push_str(&element(&prefix, name, r#" val="0""#, ""));
            }
            for group in groups.into_iter().rev() {
                let d = self.child_with_body(group, "dLbls", &hidden)?;
                if self.doc.child(d, b"delete", C)?.is_some() {
                    return Err(Error::Invalid("data labels are deleted".into()));
                }
                self.font(d, &change.labels)?;
            }
        }
        Ok(())
    }
}

impl Formatting {
    /// Read text and fills from the chart's retained fragments for any classic family.
    #[must_use]
    pub fn of(chart: &crate::chart::Chart) -> Self {
        fn font(tx: Option<&crate::chart::TextProperties>) -> Font {
            tx.and_then(|p| Font::read(p.as_xml(), Default::default()))
                .unwrap_or_default()
        }
        let mut f = Self {
            title: font(chart.title_text_properties.as_ref()),
            legend: font(
                chart
                    .legend
                    .as_ref()
                    .and_then(|l| l.text_properties.as_ref()),
            ),
            ..Self::default()
        };
        f.chart.fill = chart
            .shape_properties
            .as_ref()
            .and_then(Document::shape_fill);
        f.plot.fill = chart
            .plot_area
            .shape_properties
            .as_ref()
            .and_then(Document::shape_fill);
        for common in chart.plot_area.type_groups.iter().map(|g| g.common()) {
            if let Some(tx) = common
                .data_labels
                .as_ref()
                .and_then(|d| d.text_properties.as_ref())
            {
                f.labels = font(Some(tx));
            }
            for series in &common.series {
                if let Some(tx) = series
                    .data_labels
                    .as_ref()
                    .and_then(|d| d.text_properties.as_ref())
                {
                    f.labels = font(Some(tx));
                }
                if f.series.is_empty()
                    && let Some(fill @ Fill::Linear(..)) = series
                        .shape_properties
                        .as_ref()
                        .and_then(Document::shape_fill)
                {
                    f.series.push(fill)
                }
            }
        }
        f
    }

    /// Apply the requested edits to a serialized classic chart part.
    ///
    /// # Errors
    /// Returns an error for inapplicable or invalid changes or malformed chart XML.
    pub fn apply(&self, xml: &[u8]) -> Result<Vec<u8>> {
        if self.rotate_x.is_some_and(|x| !(-90..=90).contains(&x))
            || self.rotate_y.is_some_and(|y| y >= 360)
            || self.perspective.is_some_and(|p| p > 240)
        {
            return Err(Error::Invalid("invalid 3D chart view".into()));
        }
        for font in [&self.title, &self.legend, &self.labels] {
            if font
                .name
                .as_ref()
                .is_some_and(|n| n.is_empty() || n.len() > 255 || n.chars().any(char::is_control))
            {
                return Err(Error::Invalid("invalid chart font".into()));
            }
        }
        let xml = if let Some(style) = self.style {
            set_style(xml, style)?
        } else {
            xml.to_vec()
        };
        let doc = Document::parse(&xml)?;
        let mut u = Patch {
            doc,
            xml,
            worksheet: false,
        };
        if let Some(v) = self.rounded {
            u.val(u.doc.root, "roundedCorners", if v { "1" } else { "0" })?;
        }
        u.area(u.doc.root, &self.chart)?;
        let chart = u.doc.chart()?;
        if self.overlay.is_some() || self.title != Font::default() {
            let title = u
                .doc
                .child(chart, b"title", C)?
                .ok_or_else(|| Error::Invalid("chart has no title".into()))?;
            if let Some(v) = self.overlay {
                u.val(title, "overlay", if v { "1" } else { "0" })?;
            }
            if self.title != Font::default() {
                u.font(title, &self.title)?;
            }
        }
        if self.legend != Font::default() {
            let legend = u
                .doc
                .child(chart, b"legend", C)?
                .ok_or_else(|| Error::Invalid("chart has no legend".into()))?;
            u.font(legend, &self.legend)?;
        }
        let plot = u.doc.plot_area()?;
        u.area(plot, &self.plot)?;
        u.groups(plot, self)?;
        if self.rotate_x.is_some() || self.rotate_y.is_some() || self.perspective.is_some() {
            let view = u.child(chart, "view3D")?;
            if let Some(x) = self.rotate_x {
                u.val(view, "rotX", &x.to_string())?;
            }
            if let Some(y) = self.rotate_y {
                u.val(view, "rotY", &y.to_string())?;
            }
            if let Some(p) = self.perspective {
                u.val(view, "perspective", &p.to_string())?;
            }
        }
        Ok(u.xml)
    }
}
