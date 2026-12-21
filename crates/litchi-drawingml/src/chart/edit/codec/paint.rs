//! Edit just the formatting children. Data caches, extensions, layout and
//! unknown markup stay as borrowed slices of the original part.
use super::{
    CHART_STRICT, CHART_TRANSITIONAL, DRAWING_STRICT, DRAWING_TRANSITIONAL, Document,
    NamespaceKind, parse_attributes,
};
use crate::chart::authoring::Line;
use crate::chart::edit::formatting::{Area, Color, Fill, Font, Formatting};
use crate::color::{Rgb, Scheme};
use crate::{Error, Result};
use std::borrow::Cow;
use std::fmt::Write as _;

#[derive(Default)]
struct Element<'a> {
    tag: &'a str,
    open: Cow<'a, str>,
    children: Vec<Self>,
    close: Cow<'a, str>,
}

impl<'a> Element<'a> {
    fn raw(s: &'a str) -> Self {
        Self {
            open: s.into(),
            ..Self::default()
        }
    }

    fn read(doc: &Document, xml: &'a str, index: usize, depth: usize) -> Result<Self> {
        let n = doc.node(index);
        let name = &xml[n.start + 1..n.start + 1 + n.qname.len()];
        let local = &name[name.len() - n.local.len()..];
        let tag = if doc.matches_namespace(n, NamespaceKind::Chart)
            || doc.matches_namespace(n, NamespaceKind::Drawing)
        {
            local
        } else {
            name
        };
        let mut node = Self {
            tag,
            ..Self::raw(&xml[n.start..n.open_end])
        };
        let Some(end) = n.close_start else {
            return Ok(node);
        };
        node.close = xml[end..n.end].into();
        if depth > 20
            || matches!(
                tag,
                "extLst"
                    | "cat"
                    | "val"
                    | "xVal"
                    | "yVal"
                    | "bubbleSize"
                    | "strRef"
                    | "dPt"
                    | "dLbl"
                    | "valAx"
                    | "catAx"
                    | "serAx"
                    | "dateAx"
            )
        {
            node.children.push(Self::raw(&xml[n.open_end..end]));
            return Ok(node);
        }
        let mut pos = n.open_end;
        let mut i = index + 1;
        while let Some(child) = doc.nodes.get(i).filter(|c| c.start < end) {
            if pos < child.start {
                node.children.push(Self::raw(&xml[pos..child.start]));
            }
            node.children.push(Self::read(doc, xml, i, depth + 1)?);
            pos = child.end;
            i += 1 + doc.nodes[i + 1..].partition_point(|n| n.start < pos);
        }
        if pos < end {
            node.children.push(Self::raw(&xml[pos..end]));
        }
        Ok(node)
    }

    fn emit(&self, out: &mut String, limit: usize) -> Result<()> {
        if out.len() + self.open.len() + self.close.len() > limit {
            return Err(Error::limit(
                crate::LimitKind::OutputBytes,
                out.len() + self.open.len() + self.close.len(),
                limit,
            ));
        }
        out.push_str(&self.open);
        for child in &self.children {
            child.emit(out, limit)?;
        }
        out.push_str(&self.close);
        Ok(())
    }

    fn get(&self, tag: &str) -> Option<&Self> {
        self.children.iter().find(|n| n.tag == tag)
    }

    fn attr(&self, name: &str) -> Option<String> {
        let a = parse_attributes(self.open.as_bytes())
            .ok()?
            .into_iter()
            .find(|a| a.name == name.as_bytes())?;
        Some(litchi_core::xml::unescape_xml(&self.open[a.value_range]))
    }

    fn set(&mut self, key: &str, value: &str) -> Result<()> {
        let value = crate::lexical::escape_attribute(value);
        if let Some(a) = parse_attributes(self.open.as_bytes())?
            .into_iter()
            .find(|a| a.name == key.as_bytes())
        {
            self.open.to_mut().replace_range(a.value_range, &value);
        } else {
            let end = self.open.len() - if self.open.ends_with("/>") { 2 } else { 1 };
            self.open
                .to_mut()
                .insert_str(end, &format!(" {key}=\"{value}\""));
        }
        Ok(())
    }

    // Insert missing children ahead of the first following schema sibling.
    fn ensure(&mut self, name: &'static str, before: &str) -> &mut Self {
        let tag = &name[2..];
        if let Some(i) = self.children.iter().position(|n| n.tag == tag) {
            return &mut self.children[i];
        }
        if let Some(open) = self.open.strip_suffix("/>") {
            let qname = open[1..]
                .split_ascii_whitespace()
                .next()
                .unwrap_or_default();
            self.close = format!("</{qname}>").into();
            self.open = format!("{open}>").into();
        }
        let i = self
            .children
            .iter()
            .position(|n| before.split_ascii_whitespace().any(|s| s == n.tag))
            .unwrap_or(self.children.len());
        self.children.insert(
            i,
            Self {
                tag,
                open: format!("<{name}/>").into(),
                ..Self::default()
            },
        );
        &mut self.children[i]
    }

    fn flag(&mut self, name: &'static str, value: bool, before: &str) -> Result<()> {
        self.ensure(name, before)
            .set("val", if value { "1" } else { "0" })
    }

    fn val(&self, tag: &str) -> Option<String> {
        self.get(tag)?.attr("val")
    }

    fn color(&self) -> Option<Color> {
        if let Some(v) = self.get("schemeClr") {
            return Some(Color::Scheme(Scheme::from_token(&v.attr("val")?)?));
        }
        Some(Color::Rgb(
            Rgb::parse(&self.get("srgbClr")?.attr("val")?).ok()?,
        ))
    }

    fn fill(&self) -> Option<Fill> {
        if self.get("noFill").is_some() {
            return Some(Fill::None);
        }
        if let Some(s) = self.get("solidFill") {
            return Some(Fill::Solid(s.color()?));
        }
        let grad = self.get("gradFill")?;
        let colors: Vec<_> = grad
            .get("gsLst")?
            .children
            .iter()
            .filter(|e| e.tag == "gs")
            .map(Self::color)
            .collect::<Option<_>>()?;
        let angle = grad.get("lin")?.attr("ang")?.parse::<u32>().ok()? / 60000;
        Some(Fill::Linear(colors, (angle % 360) as u16))
    }

    fn paint(&mut self, fill: &Fill, opacity: Option<u32>) -> Result<()> {
        self.children
            .retain(|e| !super::FILLS.contains(&e.tag.as_bytes()));
        let name = match fill {
            Fill::None => "a:noFill",
            Fill::Solid(_) => "a:solidFill",
            Fill::Linear(..) => "a:gradFill",
        };
        let after = match self.tag {
            "spPr" => "ln effectLst effectDag scene3d sp3d extLst",
            "ln" => "prstDash custDash round bevel miter headEnd tailEnd extLst",
            _ => {
                "effectLst effectDag highlight uLnTx uLn uFillTx uFill latin ea cs sym hlinkClick hlinkMouseOver rtl extLst"
            },
        };
        let node = self.ensure(name, after);
        let mut xml = String::new();
        match fill {
            Fill::None => return Ok(()),
            Fill::Solid(color) => color.write(&mut xml, opacity),
            Fill::Linear(colors, angle) => {
                if !(2..=256).contains(&colors.len()) || *angle >= 360 {
                    return Err(Error::Invalid("invalid linear chart gradient".into()));
                }
                xml.push_str("<a:gsLst>");
                for (i, color) in colors.iter().enumerate() {
                    let pos = i * 100000 / (colors.len() - 1);
                    let _ = write!(xml, "<a:gs pos=\"{pos}\">");
                    color.write(&mut xml, opacity);
                    xml.push_str("</a:gs>");
                }
                let _ = write!(
                    xml,
                    "</a:gsLst><a:lin ang=\"{}\" scaled=\"1\"/>",
                    u32::from(*angle) * 60000
                );
            },
        }
        node.open = format!("<{name}>{xml}</{name}>").into();
        Ok(())
    }

    fn area(&self) -> Area {
        let border = self.get("ln").and_then(|ln| {
            if ln.get("noFill").is_some() {
                return Some(None);
            }
            let Color::Rgb(color) = ln.get("solidFill")?.color()? else {
                return None;
            };
            Some(Some(Line {
                color,
                width: ln
                    .attr("w")
                    .and_then(|w| w.parse::<u32>().ok())
                    .map(|w| f64::from(w) / 12700.0),
                dash: ln.get("prstDash").and_then(|d| d.attr("val")?.parse().ok()),
            }))
        });
        Area {
            fill: self.fill(),
            border,
        }
    }

    fn set_area(&mut self, area: &Area, opacity: Option<u32>) -> Result<()> {
        if area == &Area::default() && opacity.is_none() {
            return Ok(());
        }
        let shape = self.ensure(
            "c:spPr",
            "txPr externalData printSettings userShapes extLst",
        );
        if let Some(fill) = &area.fill {
            shape.paint(fill, opacity)?;
        } else if let Some(alpha) = opacity {
            if shape.get("solidFill").is_none() && shape.get("gradFill").is_none() {
                if shape
                    .children
                    .iter()
                    .any(|e| super::FILLS.contains(&e.tag.as_bytes()))
                {
                    return Err(Error::Invalid(
                        "transparency needs a solid or gradient area fill".into(),
                    ));
                }
                shape.paint(&Fill::Solid(Color::Scheme(Scheme::Background)), Some(alpha))?;
            } else {
                for fill in &mut shape.children {
                    match fill.tag {
                        "solidFill" => fill.alpha(alpha)?,
                        "gradFill" => {
                            for stop in &mut fill.ensure("a:gsLst", "lin path tileRect").children {
                                if stop.tag == "gs" {
                                    stop.alpha(alpha)?
                                }
                            }
                        },
                        _ => {},
                    }
                }
            }
        }
        if let Some(border) = &area.border {
            let line = shape.ensure("a:ln", "effectLst effectDag scene3d sp3d extLst");
            if let Some(b) = border {
                if let Some(w) = b.width {
                    if !(0.0..=1584.0).contains(&w) {
                        return Err(Error::Invalid("invalid chart border width".into()));
                    }
                    line.set("w", &((w * 12700.).round() as u32).to_string())?;
                }
                line.paint(&Fill::Solid(Color::Rgb(b.color)), None)?;
                if let Some(dash) = b.dash {
                    line.children.retain(|n| n.tag != "custDash");
                    line.ensure("a:prstDash", "round bevel miter headEnd tailEnd extLst")
                        .set("val", dash.as_str())?;
                }
            } else {
                line.paint(&Fill::None, None)?;
            }
        }
        Ok(())
    }

    fn alpha(&mut self, alpha: u32) -> Result<()> {
        let color = self
            .children
            .iter_mut()
            .find(|e| {
                matches!(
                    e.tag,
                    "srgbClr" | "schemeClr" | "prstClr" | "sysClr" | "scrgbClr" | "hslClr"
                )
            })
            .ok_or_else(|| Error::Invalid("missing area fill color".into()))?;
        color.ensure("a:alpha", "").set("val", &alpha.to_string())
    }

    fn run(&mut self, font: &Font) -> Result<()> {
        if let Some(size) = font.size {
            self.set("sz", &size.to_string())?;
        }
        if let Some(b) = font.bold {
            self.set("b", if b { "1" } else { "0" })?;
        }
        if let Some(c) = font.color {
            self.paint(&Fill::Solid(c), None)?;
        }
        if let Some(name) = &font.name {
            self.ensure("a:latin", "ea cs sym hlinkClick hlinkMouseOver rtl extLst")
                .set("typeface", name)?;
        }
        Ok(())
    }

    fn font(&mut self, font: &Font) -> Result<()> {
        let body = self.ensure("c:txPr", AFTER_TEXT);
        body.ensure("a:bodyPr", "lstStyle p");
        body.ensure("a:p", "");
        for child in &mut self.children {
            let body = match child.tag {
                "txPr" => child,
                "tx" => match child.children.iter_mut().find(|e| e.tag == "rich") {
                    Some(r) => r,
                    None => continue,
                },
                _ => continue,
            };
            for p in body.children.iter_mut().filter(|p| p.tag == "p") {
                p.ensure("a:pPr", "r br fld endParaRPr")
                    .ensure("a:defRPr", "extLst")
                    .run(font)?;
                for run in p
                    .children
                    .iter_mut()
                    .filter(|n| matches!(n.tag, "r" | "fld"))
                {
                    if let Some(props) = run.children.iter_mut().find(|n| n.tag == "rPr") {
                        props.run(font)?;
                    }
                }
            }
        }
        Ok(())
    }
}

impl Color {
    fn write(self, xml: &mut String, opacity: Option<u32>) {
        let (tag, value) = match self {
            Self::Rgb(c) => ("srgbClr", c.to_string()),
            Self::Scheme(c) => ("schemeClr", c.token().to_owned()),
        };
        let _ = write!(xml, "<a:{tag} val=\"{value}\"");
        if let Some(alpha) = opacity {
            let _ = write!(xml, "><a:alpha val=\"{alpha}\"/></a:{tag}>");
        } else {
            xml.push_str("/>");
        }
    }
}

// Following siblings in the ECMA-376 Part 1 chart sequences.
const CHART_CHILDREN_AFTER_VIEW: &str =
    "floor sideWall backWall plotArea legend plotVisOnly dispBlanksAs showDLblsOverMax extLst";
const SERIES_AFTER_SHAPE: &str = "invertIfNegative pictureOptions explosion marker dPt dLbls trendline errBars cat val xVal yVal bubbleSize bubble3D smooth shape extLst";
const CHART_TAIL: &str = "clrMapOvr pivotSource protection chart";
const AFTER_TEXT: &str = "dLblPos showLegendKey showVal showCatName showSerName showPercent showBubbleSize separator showLeaderLines leaderLines extLst";
const LABEL_TAIL: &str = "dropLines hiLowLines upDownBars marker smooth gapWidth gapDepth overlap serLines firstSliceAng holeSize bubble3D bubbleScale showNegBubbles sizeRepresents axId shape extLst";

impl Formatting {
    /// Collect additional formatting from the model's retained fragments.
    /// Leave series caches alone, even for a large chart.
    pub(crate) fn of(chart: &crate::chart::Chart) -> Self {
        fn shape(sp: &crate::chart::ShapeProperties) -> Option<Element<'_>> {
            let xml = sp.as_xml();
            let doc = Document::parse_root(xml, b"spPr").ok()?;
            Element::read(&doc, std::str::from_utf8(xml).ok()?, doc.root, 0).ok()
        }
        fn font(tx: Option<&crate::chart::TextProperties>) -> Font {
            tx.and_then(|p| Font::read(p.as_xml(), Default::default()))
                .unwrap_or_default()
        }
        let root = chart.shape_properties.as_ref().and_then(shape);
        let mut values = Self {
            rounded: chart.rounded_corners.then_some(true),
            style: chart.style.map(Some),
            overlay: chart.title_overlay.then_some(true),
            title: font(chart.title_text_properties.as_ref()),
            legend: font(
                chart
                    .legend
                    .as_ref()
                    .and_then(|l| l.text_properties.as_ref()),
            ),
            chart: root.as_ref().map(Element::area).unwrap_or_default(),
            plot: chart
                .plot_area
                .shape_properties
                .as_ref()
                .and_then(shape)
                .map(|s| s.area())
                .unwrap_or_default(),
            ..Self::default()
        };
        values.opacity = root.and_then(|sp| {
            let color = sp
                .get("solidFill")
                .or_else(|| sp.get("gradFill")?.get("gsLst")?.get("gs"))?;
            color
                .children
                .iter()
                .find_map(|node| node.val("alpha")?.parse().ok())
        });
        for group in &chart.plot_area.type_groups {
            let common = group.common();
            if let Some(labels) = &common.data_labels {
                values.labels = font(labels.text_properties.as_ref());
            }
            for series in &common.series {
                if let Some(fill) = series
                    .shape_properties
                    .as_ref()
                    .and_then(shape)
                    .and_then(|s| s.fill())
                {
                    values.series.push(fill);
                }
                if let Some(labels) = &series.data_labels
                    && labels.text_properties.is_some()
                {
                    values.labels = font(labels.text_properties.as_ref());
                }
            }
        }
        values
    }

    pub(crate) fn apply(&self, xml: &[u8], limit: usize) -> Result<Vec<u8>> {
        for font in [&self.title, &self.legend, &self.labels] {
            if font
                .name
                .as_ref()
                .is_some_and(|s| s.is_empty() || s.len() > 255 || s.chars().any(char::is_control))
            {
                return Err(Error::Invalid("invalid chart font".into()));
            }
        }
        if self.rotate_x.is_some_and(|x| !(-90..=90).contains(&x))
            || self.rotate_y.is_some_and(|y| y >= 360)
            || self.perspective.is_some_and(|p| p > 240)
        {
            return Err(Error::Invalid("invalid 3D chart view".into()));
        }
        let doc = Document::parse(xml)?;
        let xml =
            std::str::from_utf8(xml).map_err(|_| Error::Invalid("invalid chart UTF-8".into()))?;
        let n = doc.node(doc.root);
        let mut root = Element::read(&doc, xml, doc.root, 0)?;
        self.chart_space(&mut root, &doc)?;
        if self.opacity.is_some_and(|v| v > 100000) {
            return Err(Error::Invalid("invalid chart opacity".into()));
        }
        root.set_area(&self.chart, self.opacity)?;
        let chart = root
            .children
            .iter_mut()
            .find(|n| n.tag == "chart")
            .ok_or_else(|| Error::Invalid("missing chart".into()))?;
        self.text(chart)?;
        self.view(chart)?;
        let plot = chart
            .children
            .iter_mut()
            .find(|n| n.tag == "plotArea")
            .ok_or_else(|| Error::Invalid("missing chart plot".into()))?;
        plot.set_area(&self.plot, self.opacity)?;
        self.groups(plot)?;
        let mut out = xml[..n.start].to_owned();
        root.emit(&mut out, limit)?;
        out.push_str(&xml[n.end..]);
        if out.len() > limit {
            return Err(Error::limit(
                crate::LimitKind::OutputBytes,
                out.len(),
                limit,
            ));
        }
        Ok(out.into_bytes())
    }

    fn chart_space(&self, root: &mut Element<'_>, doc: &Document) -> Result<()> {
        let strict = doc.namespace_uri(&doc.node(doc.root).qname) == Some(CHART_STRICT);
        for (prefix, uri) in [
            (
                "c",
                if strict {
                    CHART_STRICT
                } else {
                    CHART_TRANSITIONAL
                },
            ),
            (
                "a",
                if strict {
                    DRAWING_STRICT
                } else {
                    DRAWING_TRANSITIONAL
                },
            ),
        ] {
            if !doc
                .namespaces
                .iter()
                .any(|(p, u)| p == prefix.as_bytes() && u == uri)
            {
                if doc.namespaces.iter().any(|(p, _)| p == prefix.as_bytes()) {
                    return Err(Error::Invalid("conflicting chart namespace".into()));
                }
                root.set(&format!("xmlns:{prefix}"), &String::from_utf8_lossy(uri))?;
            }
        }
        if let Some(rounded) = self.rounded {
            root.flag(
                "c:roundedCorners",
                rounded,
                "style mc:AlternateContent clrMapOvr pivotSource protection chart",
            )?;
        }
        if let Some(style) = self.style {
            super::validation::validate_style(style)?;
            let mut found = false;
            for alt in root
                .children
                .iter_mut()
                .filter(|e| e.tag == "mc:AlternateContent")
            {
                for branch in &mut alt.children {
                    for node in &mut branch.children {
                        if matches!(node.tag, "c14:style" | "style") {
                            found = true;
                            if let Some(style) = style {
                                node.set(
                                    "val",
                                    &(style + if node.tag == "style" { 0 } else { 100 })
                                        .to_string(),
                                )?;
                            }
                        }
                    }
                    if style.is_none() {
                        branch
                            .children
                            .retain(|e| !matches!(e.tag, "c14:style" | "style"));
                    }
                }
            }
            if let Some(style) = style {
                if !found || root.get("style").is_some() {
                    root.ensure("c:style", CHART_TAIL)
                        .set("val", &style.to_string())?;
                }
            } else {
                root.children.retain(|n| n.tag != "style");
            }
        }
        Ok(())
    }

    fn text(&self, chart: &mut Element<'_>) -> Result<()> {
        if self.title != Font::default() || self.overlay.is_some() {
            let title = chart
                .children
                .iter_mut()
                .find(|c| c.tag == "title")
                .ok_or_else(|| Error::Invalid("title formatting requires a chart title".into()))?;
            if let Some(overlay) = self.overlay {
                title.flag("c:overlay", overlay, "spPr txPr extLst")?;
            }
            if self.title != Font::default() {
                title.font(&self.title)?;
            }
        }
        if self.legend != Font::default() {
            let legend = chart
                .children
                .iter_mut()
                .find(|c| c.tag == "legend")
                .ok_or_else(|| Error::Invalid("legend formatting requires a legend".into()))?;
            legend.font(&self.legend)?;
        }
        Ok(())
    }

    fn view(&self, chart: &mut Element<'_>) -> Result<()> {
        if self.rotate_x.is_some() || self.rotate_y.is_some() || self.perspective.is_some() {
            if !chart
                .get("plotArea")
                .is_some_and(|p| p.children.iter().any(|e| e.tag.ends_with("3DChart")))
            {
                return Err(Error::Invalid("view settings require a 3D chart".into()));
            }
            let view = chart.ensure("c:view3D", CHART_CHILDREN_AFTER_VIEW);
            if let Some(x) = self.rotate_x {
                view.ensure(
                    "c:rotX",
                    "hPercent rotY depthPercent rAngAx perspective extLst",
                )
                .set("val", &x.to_string())?;
            }
            if let Some(y) = self.rotate_y {
                view.ensure("c:rotY", "depthPercent rAngAx perspective extLst")
                    .set("val", &y.to_string())?;
            }
            if let Some(p) = self.perspective {
                view.flag("c:rAngAx", false, "perspective extLst")?;
                view.ensure("c:perspective", "extLst")
                    .set("val", &p.to_string())?;
            }
        }
        Ok(())
    }

    fn groups(&self, plot: &mut Element<'_>) -> Result<()> {
        if self.series.is_empty() && self.labels == Font::default() {
            return Ok(());
        }
        let mut i = 0;
        for group in plot
            .children
            .iter_mut()
            .filter(|e| !e.tag.contains(':') && e.tag.ends_with("Chart"))
        {
            if self.labels != Font::default() {
                if group.tag.starts_with("surface") {
                    return Err(Error::Invalid(
                        "surface charts do not have data labels".into(),
                    ));
                }
                let labels = group.ensure("c:dLbls", LABEL_TAIL);
                if labels.get("delete").is_some() {
                    return Err(Error::Invalid("data labels are deleted".into()));
                }
                labels.font(&self.labels)?;
            }
            for series in group.children.iter_mut().filter(|n| n.tag == "ser") {
                if self.labels != Font::default()
                    && let Some(labels) = series
                        .children
                        .iter_mut()
                        .find(|n| n.tag == "dLbls" && n.get("delete").is_none())
                {
                    labels.font(&self.labels)?;
                }
                if let Some(fill) = self.series.get(if self.series.len() == 1 { 0 } else { i }) {
                    let shape = series.ensure("c:spPr", SERIES_AFTER_SHAPE);
                    shape.paint(fill, None)?;
                }
                i += 1;
            }
        }
        if !self.series.is_empty() && (i == 0 || self.series.len() != 1 && self.series.len() != i) {
            return Err(Error::Invalid(
                "chart fills do not match series count".into(),
            ));
        }
        Ok(())
    }
}
