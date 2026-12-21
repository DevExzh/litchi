//! Chart-space text, fill and camera edits on the chart editor's byte ranges.

use super::NamespaceKind::{Chart as C, Drawing as A};
use super::{
    CHART_STRICT, DRAWING_STRICT, DRAWING_TRANSITIONAL, Document, NamespaceKind, append_to_parent,
    element, ensure_namespace, fill_child, insert_at, parse_namespace_attributes, remove_node,
    replace_attribute_if_changed, set_style,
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

    // Ordinal indices remain valid for earlier siblings when editing in reverse.
    fn direct(&self, parent: usize) -> impl Iterator<Item = usize> + '_ {
        self.nodes
            .iter()
            .enumerate()
            .skip(parent + 1)
            .take_while(move |(_, n)| n.start < self.node(parent).end)
            .filter_map(move |(i, n)| (n.parent == Some(parent)).then_some(i))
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

fn color_xml(a: &[u8], color: Color) -> String {
    let (name, value) = match color {
        Color::Rgb(v) => ("srgbClr", v.to_string()),
        Color::Scheme(v) => ("schemeClr", v.token().to_owned()),
    };
    element(a, name, &format!(r#" val="{value}""#), "")
}

fn fill_xml(a: &[u8], fill: &Fill) -> Result<String> {
    Ok(match fill {
        Fill::None => element(a, "noFill", "", ""),
        Fill::Solid(c) => element(a, "solidFill", "", &color_xml(a, *c)),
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
                    &color_xml(a, *c),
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

// Only the following siblings of a new element matter. Leave other markup,
// including extension lists and cached values, in the original byte stream.
const SHAPE_TAIL: &[&[u8]] = &[
    b"ln",
    b"effectLst",
    b"effectDag",
    b"scene3d",
    b"sp3d",
    b"extLst",
];
const LINE_TAIL: &[&[u8]] = &[
    b"prstDash",
    b"custDash",
    b"round",
    b"bevel",
    b"miter",
    b"headEnd",
    b"tailEnd",
    b"extLst",
];
const RUN_TAIL: &[&[u8]] = &[
    b"effectLst",
    b"effectDag",
    b"highlight",
    b"uLnTx",
    b"uLn",
    b"uFillTx",
    b"uFill",
    b"latin",
    b"ea",
    b"cs",
    b"sym",
    b"hlinkClick",
    b"hlinkMouseOver",
    b"rtl",
    b"extLst",
];
const AFTER_TEXT: &str = "dLblPos showLegendKey showVal showCatName showSerName showPercent showBubbleSize separator showLeaderLines leaderLines extLst";
const AFTER_LABELS: &str = "dropLines hiLowLines upDownBars marker smooth gapWidth gapDepth overlap serLines firstSliceAng holeSize bubble3D bubbleScale showNegBubbles sizeRepresents axId shape extLst";
const AFTER_SERIES_SHAPE: &str = "invertIfNegative pictureOptions explosion marker dPt dLbls trendline errBars cat val xVal yVal bubbleSize bubble3D smooth shape extLst";

struct Update {
    xml: Vec<u8>,
    doc: Document,
    chart: Vec<u8>,
    drawing: Vec<u8>,
}

impl Update {
    fn replace(&mut self, xml: Vec<u8>) -> Result<()> {
        if self.xml != xml {
            self.doc = Document::parse(&xml)?;
            self.xml = xml;
        }
        Ok(())
    }

    fn attr(&mut self, i: usize, key: &[u8], value: &str) -> Result<()> {
        self.replace(replace_attribute_if_changed(
            &self.xml, &self.doc, i, key, value,
        )?)
    }

    fn ensure(
        &mut self,
        parent: usize,
        kind: NamespaceKind,
        name: &str,
        before: &str,
        body: &str,
    ) -> Result<usize> {
        if let Some(i) = self.doc.child(parent, name.as_bytes(), kind)? {
            return Ok(i);
        }
        let prefix = if kind == C {
            &self.chart
        } else {
            &self.drawing
        };
        let fragment = element(prefix, name, "", body);
        let anchor = self.doc.direct(parent).find(|&i| {
            let n = self.doc.node(i);
            (self.doc.matches_namespace(n, kind) || n.local == b"AlternateContent")
                && before
                    .split_ascii_whitespace()
                    .any(|s| s.as_bytes() == n.local)
        });
        let xml = match anchor {
            Some(i) => insert_at(&self.xml, self.doc.node(i).start, fragment.as_bytes())?,
            None => append_to_parent(&self.xml, &self.doc, parent, &fragment)?,
        };
        self.replace(xml)?;
        self.doc
            .child(parent, name.as_bytes(), kind)?
            .ok_or_else(|| Error::Invalid("missing inserted chart child".into()))
    }

    fn val(&mut self, parent: usize, name: &str, before: &str, value: i32) -> Result<()> {
        let i = self.ensure(parent, C, name, before, "")?;
        self.attr(i, b"val", &value.to_string())
    }

    fn fill(&mut self, i: usize, fill: &Fill, before: &[&[u8]]) -> Result<()> {
        let xml = fill_xml(&self.drawing, fill)?;
        let _ = before;
        self.replace(
            super::Update {
                xml: &self.xml,
                doc: &self.doc,
                worksheet: false,
            }
            .fill(i, Some(xml))?,
        )
    }

    fn area(&mut self, parent: usize, area: &Area) -> Result<()> {
        if area.fill.is_none() && area.border.is_none() {
            return Ok(());
        }
        let sp = self.ensure(
            parent,
            C,
            "spPr",
            "txPr externalData printSettings userShapes extLst",
            "",
        )?;
        if let Some(fill) = &area.fill {
            self.fill(sp, fill, SHAPE_TAIL)?;
        }
        if let Some(border) = area.border {
            let ln = self.ensure(sp, A, "ln", "effectLst effectDag scene3d sp3d extLst", "")?;
            if let Some(b) = border {
                if b.width > 20_116_800 {
                    return Err(Error::Invalid("invalid chart border width".into()));
                }
                self.attr(ln, b"w", &b.width.to_string())?;
                self.fill(ln, &Fill::Solid(b.color), LINE_TAIL)?;
                if let Some(dash) = b.dash {
                    if let Some(i) = self.doc.child(ln, b"custDash", A)? {
                        self.replace(remove_node(&self.xml, &self.doc, i)?)?;
                    }
                    let i = self.ensure(
                        ln,
                        A,
                        "prstDash",
                        "round bevel miter headEnd tailEnd extLst",
                        "",
                    )?;
                    self.attr(i, b"val", dash.as_str())?;
                }
            } else {
                self.fill(ln, &Fill::None, LINE_TAIL)?;
            }
        }
        Ok(())
    }

    fn run(&mut self, i: usize, font: &Font, title: bool) -> Result<()> {
        if let Some(size) = font.size {
            self.attr(i, b"sz", &size.to_string())?;
        }
        if let Some(b) = font.bold {
            self.attr(i, b"b", if b { "1" } else { "0" })?;
        }
        if let Some(c) = font.color {
            self.fill(i, &Fill::Solid(c), RUN_TAIL)?;
        }
        if let Some(name) = &font.name {
            let latin = self.ensure(
                i,
                A,
                "latin",
                "ea cs sym hlinkClick hlinkMouseOver rtl extLst",
                "",
            )?;
            self.attr(latin, b"typeface", name)?;
            if title {
                let ea = self.ensure(
                    i,
                    A,
                    "ea",
                    "cs sym hlinkClick hlinkMouseOver rtl extLst",
                    "",
                )?;
                self.attr(ea, b"typeface", name)?;
            }
        }
        Ok(())
    }

    fn font(&mut self, parent: usize, font: &Font, title: bool) -> Result<()> {
        let rich = self
            .doc
            .child(parent, b"tx", C)?
            .map(|tx| self.doc.child(tx, b"rich", C))
            .transpose()?
            .flatten();
        let body = if let Some(rich) = rich {
            rich
        } else {
            self.ensure(parent, C, "txPr", AFTER_TEXT, "")?
        };
        self.ensure(body, A, "bodyPr", "lstStyle p", "")?;
        let mut paragraphs = self.doc.children(body, b"p", A);
        if paragraphs.is_empty() {
            paragraphs.push(self.ensure(body, A, "p", "", "")?)
        }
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
            let pp = self.ensure(p, A, "pPr", "r br fld endParaRPr", "")?;
            let i = self.ensure(pp, A, "defRPr", "extLst", "")?;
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
                self.font(i, &change.labels, false)?;
            }
            if let Some(fill) = change.series.get(index).or(change.all_series.as_ref()) {
                let sp = self.ensure(ser, C, "spPr", AFTER_SERIES_SHAPE, "")?;
                self.fill(sp, fill, SHAPE_TAIL)?;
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
            let mut hidden = String::new();
            for name in [
                "showLegendKey",
                "showVal",
                "showCatName",
                "showSerName",
                "showPercent",
                "showBubbleSize",
            ] {
                hidden.push_str(&element(&self.chart, name, r#" val="0""#, ""));
            }
            for group in groups.into_iter().rev() {
                let d = self.ensure(group, C, "dLbls", AFTER_LABELS, &hidden)?;
                if self.doc.child(d, b"delete", C)?.is_some() {
                    return Err(Error::Invalid("data labels are deleted".into()));
                }
                self.font(d, &change.labels, false)?;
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
        let chart = doc.prefix(doc.root);
        let mut u = Update {
            drawing: doc.namespace_prefix(A).unwrap_or_default(),
            chart,
            xml,
            doc,
        };
        let needs_drawing = [&self.title, &self.legend, &self.labels]
            .iter()
            .any(|f| **f != Font::default())
            || self.all_series.is_some()
            || !self.series.is_empty()
            || self.chart != Area::default()
            || self.plot != Area::default();
        if needs_drawing && u.doc.namespace_prefix(A).is_none() {
            let uri = if u.doc.namespace_uri(&u.doc.node(u.doc.root).qname) == Some(CHART_STRICT) {
                DRAWING_STRICT
            } else {
                DRAWING_TRANSITIONAL
            };
            u.drawing = b"a".to_vec();
            while u.doc.namespaces.iter().any(|(p, _)| p == &u.drawing) {
                u.drawing.push(b'a');
            }
            u.replace(ensure_namespace(&u.xml, &u.doc, &u.drawing, uri)?)?;
        }
        if let Some(v) = self.rounded {
            u.val(
                u.doc.root,
                "roundedCorners",
                "style AlternateContent clrMapOvr pivotSource protection chart",
                i32::from(v),
            )?;
        }
        u.area(u.doc.root, &self.chart)?;
        let chart = u.doc.chart()?;
        if self.overlay.is_some() || self.title != Font::default() {
            let title = u
                .doc
                .child(chart, b"title", C)?
                .ok_or_else(|| Error::Invalid("chart has no title".into()))?;
            if let Some(v) = self.overlay {
                u.val(title, "overlay", "spPr txPr extLst", i32::from(v))?;
            }
            if self.title != Font::default() {
                u.font(title, &self.title, true)?;
            }
        }
        if self.legend != Font::default() {
            let legend = u
                .doc
                .child(chart, b"legend", C)?
                .ok_or_else(|| Error::Invalid("chart has no legend".into()))?;
            u.font(legend, &self.legend, false)?;
        }
        let plot = u.doc.plot_area()?;
        u.area(plot, &self.plot)?;
        u.groups(plot, self)?;
        if self.rotate_x.is_some() || self.rotate_y.is_some() || self.perspective.is_some() {
            let before = "floor sideWall backWall plotArea legend plotVisOnly dispBlanksAs showDLblsOverMax extLst";
            let view = u.ensure(chart, C, "view3D", before, "")?;
            if let Some(x) = self.rotate_x {
                u.val(
                    view,
                    "rotX",
                    "hPercent rotY depthPercent rAngAx perspective extLst",
                    x.into(),
                )?;
            }
            if let Some(y) = self.rotate_y {
                u.val(
                    view,
                    "rotY",
                    "depthPercent rAngAx perspective extLst",
                    y.into(),
                )?;
            }
            if let Some(p) = self.perspective {
                u.val(view, "perspective", "extLst", p.into())?;
            }
        }
        Ok(u.xml)
    }
}
