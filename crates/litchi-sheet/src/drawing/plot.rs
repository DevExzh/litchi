//! Formatting of existing Excel chart axes and line series.

use super::{Layout, Node, Result, Unsupported};
use std::collections::BTreeMap;

/// Optional local axis assignments, keyed by the axis identifier.
#[derive(Debug, Default, Clone, PartialEq)]
#[non_exhaustive]
pub struct Axis {
    /// Whether the axis is displayed.
    pub visible: Option<bool>,
    /// Major gridlines.
    pub major_gridlines: Option<bool>,
    /// Minor gridlines.
    pub minor_gridlines: Option<bool>,
    /// Positive value-axis major interval.
    pub major_unit: Option<f64>,
    /// Positive value-axis minor interval.
    pub minor_unit: Option<f64>,
    /// Local number format of the axis labels.
    pub format: Option<String>,
}

/// Optional local line-series assignments, keyed by the series identifier.
#[derive(Debug, Default, Clone, PartialEq)]
#[non_exhaustive]
pub struct Series {
    /// Stored smoothing flag. Read-only because renderers can apply it to the entire plot.
    pub smooth: Option<bool>,
    /// The marker symbol.
    pub marker: Option<String>,
    /// Marker size in points.
    pub marker_size: Option<u8>,
    /// Explicit marker fill.
    pub marker_color: Option<[u8; 3]>,
    /// Line width in EMUs.
    pub line_width: Option<u32>,
    /// Preset dash token.
    pub line_dash: Option<String>,
}

/// The chart children whose properties can be edited without rebuilding a plot.
#[derive(Debug, Default)]
pub struct Properties {
    /// Axis properties by `axId`.
    pub axes: BTreeMap<u32, Axis>,
    /// Line-series properties by `idx`.
    pub series: BTreeMap<u32, Series>,
}

/// A partial edit of an axis or a line series at its stored ID.
#[derive(Debug)]
pub enum Change {
    /// Axis properties.
    Axis(u32, Axis),
    /// Line-series properties.
    Series(u32, Series),
}

impl Node {
    fn child(&self, name: &str) -> Result<Option<&Self>> {
        Ok(self.position(name)?.map(|i| &self.children[i]))
    }
    fn value(&self, name: &str) -> Result<Option<&str>> {
        Ok(self.child(name)?.and_then(|n| n.attr("val")))
    }
    fn numeric_id(&self, name: &str) -> Result<u32> {
        let raw = self.value(name)?.ok_or(Unsupported)?;
        if !raw.bytes().all(|c| c.is_ascii_digit()) {
            return Err(Unsupported);
        }
        raw.parse().map_err(|_| Unsupported)
    }
    fn flag(&self, name: &str) -> Result<Option<bool>> {
        let Some(node) = self.child(name)? else {
            return Ok(None);
        };
        match node.attr("val") {
            Some("1" | "true") | None => Ok(Some(true)),
            Some("0" | "false") => Ok(Some(false)),
            _ => Err(Unsupported),
        }
    }
    fn set_flag(&mut self, name: &str, value: bool, before: &[&str]) -> Result<()> {
        if self.flag(name)? != Some(value) {
            self.ensure(name, before)?
                .set("val", u8::from(value).to_string());
        }
        Ok(())
    }
    fn color(&self) -> Result<Option<[u8; 3]>> {
        let Some(solid) = self.child("a:solidFill")? else {
            return Ok(None);
        };
        let Some(raw) = solid.value("a:srgbClr")? else {
            return Ok(None);
        };
        if raw.len() != 6 || !raw.bytes().all(|b| b.is_ascii_hexdigit()) {
            return Err(Unsupported);
        }
        let [_, r, g, b] = u32::from_str_radix(raw, 16)
            .map_err(|_| Unsupported)?
            .to_be_bytes();
        Ok(Some([r, g, b]))
    }
}

const AXES: &[&str] = &["c:valAx", "c:catAx", "c:dateAx", "c:serAx"];

impl Properties {
    fn read(plot: &Node) -> Result<Self> {
        let mut out = Self::default();
        for child in &plot.children {
            if AXES.contains(&child.name.as_str()) {
                let id = child.numeric_id("c:axId")?;
                let interval = |name| -> Result<Option<f64>> {
                    let Some(raw) = child.value(name)? else {
                        return Ok(None);
                    };
                    let value = raw.parse::<f64>().map_err(|_| Unsupported)?;
                    if !value.is_finite() || value <= 0.0 {
                        return Err(Unsupported);
                    }
                    Ok(Some(value))
                };
                let axis = Axis {
                    visible: Some(!child.flag("c:delete")?.unwrap_or(false)),
                    major_gridlines: Some(child.child("c:majorGridlines")?.is_some()),
                    minor_gridlines: Some(child.child("c:minorGridlines")?.is_some()),
                    major_unit: interval("c:majorUnit")?,
                    minor_unit: interval("c:minorUnit")?,
                    format: child
                        .child("c:numFmt")?
                        .and_then(|n| n.attr("formatCode"))
                        .map(str::to_owned),
                };
                if out.axes.insert(id, axis).is_some() {
                    return Err(Unsupported);
                }
            }
            if !matches!(child.name.as_str(), "c:lineChart" | "c:scatterChart") {
                continue;
            }
            for series in child.children.iter().filter(|c| c.name == "c:ser") {
                let id = series.numeric_id("c:idx")?;
                let mut properties = Series {
                    smooth: series.flag("c:smooth")?,
                    ..Default::default()
                };
                if let Some(marker) = series.child("c:marker")? {
                    properties.marker = marker.value("c:symbol")?.map(str::to_owned);
                    properties.marker_size = marker
                        .value("c:size")?
                        .map(str::parse)
                        .transpose()
                        .map_err(|_| Unsupported)?;
                    if let Some(props) = marker.child("c:spPr")? {
                        properties.marker_color = props.color()?;
                    }
                }
                if let Some(props) = series.child("c:spPr")?
                    && let Some(line) = props.child("a:ln")?
                {
                    properties.line_width = line
                        .attr("w")
                        .map(str::parse)
                        .transpose()
                        .map_err(|_| Unsupported)?;
                    properties.line_dash = line.value("a:prstDash")?.map(str::to_owned);
                }
                if out.series.insert(id, properties).is_some() {
                    return Err(Unsupported);
                }
            }
        }
        Ok(out)
    }
}

impl Axis {
    fn apply(&self, n: &mut Node) -> Result<()> {
        const ORDER: &[&str] = &[
            "c:delete",
            "c:axPos",
            "c:majorGridlines",
            "c:minorGridlines",
            "c:title",
            "c:numFmt",
            "c:majorTickMark",
            "c:minorTickMark",
            "c:tickLblPos",
            "c:spPr",
            "c:txPr",
            "c:crossAx",
            "c:crosses",
            "c:crossesAt",
            "c:crossBetween",
            "c:majorUnit",
            "c:minorUnit",
            "c:dispUnits",
            "c:extLst",
        ];
        if let Some(v) = self.visible
            && n.flag("c:delete")?.unwrap_or(false) == v
        {
            n.set_flag("c:delete", !v, &ORDER[1..])?;
        }
        for (pos, requested) in [(2, self.major_gridlines), (3, self.minor_gridlines)] {
            if let Some(on) = requested {
                if on {
                    n.ensure(ORDER[pos], &ORDER[pos + 1..])?;
                } else if let Some(i) = n.position(ORDER[pos])? {
                    n.children[i].removed = true;
                }
            }
        }
        if let Some(format) = &self.format {
            if !matches!(
                format.as_str(),
                "General" | "0" | "0.0" | "0.00" | "#,##0" | "#,##0.00" | "0%" | "0.0%" | "0.00%"
            ) {
                return Err(Unsupported);
            }
            let fmt = n.ensure("c:numFmt", &ORDER[6..])?;
            if fmt.attr("formatCode") != Some(format) {
                fmt.set("formatCode", format.clone());
                fmt.set("sourceLinked", "0".into());
            }
        }
        if self.major_unit.is_some() || self.minor_unit.is_some() {
            if n.name != "c:valAx" || n.required("c:scaling")?.child("c:logBase")?.is_some() {
                return Err(Unsupported);
            }
            // Calc stores the minor spacing as a whole number of equal
            // subdivisions. Check the effective pair, including an unchanged
            // interval, before changing either XML element.
            let interval = |name, supplied: Option<f64>| -> Result<Option<f64>> {
                let value = match (supplied, n.child(name)?) {
                    (Some(v), _) => v,
                    (None, Some(tag)) => tag
                        .attr("val")
                        .ok_or(Unsupported)?
                        .parse::<f64>()
                        .map_err(|_| Unsupported)?,
                    (None, None) => return Ok(None),
                };
                if !(1e-12..=1e12).contains(&value) {
                    return Err(Unsupported);
                }
                Ok(Some(value))
            };
            let major = interval(ORDER[15], self.major_unit)?;
            if let Some(minor) = interval(ORDER[16], self.minor_unit)? {
                let divisions = major.ok_or(Unsupported)? / minor;
                let whole = divisions.round();
                if !(2.0..=10.0).contains(&whole)
                    || (whole - divisions).abs() > f64::EPSILON * whole
                {
                    return Err(Unsupported);
                }
            }
            for (pos, value) in [(15, self.major_unit), (16, self.minor_unit)] {
                if let Some(v) = value {
                    if n.value(ORDER[pos])?
                        .and_then(|s| s.trim_ascii().parse::<f64>().ok())
                        == Some(v)
                    {
                        continue;
                    }
                    n.ensure(ORDER[pos], &ORDER[pos + 1..])?
                        .set("val", v.to_string());
                }
            }
        }
        Ok(())
    }
}

impl Series {
    fn apply(&self, n: &mut Node, main: bool) -> Result<()> {
        if self.smooth.is_some() {
            return Err(Unsupported);
        }
        const AFTER_MARKER: &[&str] = &[
            "c:dPt",
            "c:dLbls",
            "c:trendline",
            "c:errBars",
            "c:cat",
            "c:val",
            "c:xVal",
            "c:yVal",
            "c:smooth",
            "c:extLst",
        ];
        if self.marker.is_some() || self.marker_size.is_some() || self.marker_color.is_some() {
            let marker = n.ensure("c:marker", AFTER_MARKER)?;
            if let Some(symbol) = &self.marker {
                if !matches!(
                    symbol.as_str(),
                    "circle"
                        | "dash"
                        | "diamond"
                        | "dot"
                        | "plus"
                        | "square"
                        | "star"
                        | "triangle"
                        | "x"
                        | "none"
                        | "auto"
                ) {
                    return Err(Unsupported);
                }
                marker
                    .ensure("c:symbol", &["c:size", "c:spPr", "c:extLst"])?
                    .set("val", symbol.clone());
            }
            if (self.marker_size.is_some() || self.marker_color.is_some())
                && matches!(marker.value("c:symbol")?, None | Some("none" | "picture"))
            {
                return Err(Unsupported);
            }
            if let Some(size) = self.marker_size {
                if !(2..=72).contains(&size) {
                    return Err(Unsupported);
                }
                marker
                    .ensure("c:size", &["c:spPr", "c:extLst"])?
                    .set_integer("val", size.into());
            }
            if let Some(color) = self.marker_color {
                if !main {
                    return Err(Unsupported);
                }
                marker.ensure("c:spPr", &["c:extLst"])?.paint(
                    Some(color),
                    &["a:ln", "a:effectLst", "a:effectDag", "a:extLst"],
                )?;
            }
        }
        if self.line_width.is_some() || self.line_dash.is_some() {
            if !main {
                return Err(Unsupported);
            }
            let props = n.ensure(
                "c:spPr",
                &[
                    "c:marker",
                    "c:dPt",
                    "c:dLbls",
                    "c:trendline",
                    "c:errBars",
                    "c:cat",
                    "c:val",
                    "c:xVal",
                    "c:yVal",
                    "c:smooth",
                    "c:extLst",
                ],
            )?;
            let line = props.ensure("a:ln", &["a:effectLst", "a:effectDag", "a:extLst"])?;
            if line.child("a:noFill")?.is_some() {
                return Err(Unsupported);
            }
            if let Some(width) = self.line_width {
                if !(1..=20_116_800).contains(&width) {
                    return Err(Unsupported);
                }
                line.set_integer("w", width.into());
            }
            if let Some(dash) = &self.line_dash {
                if !matches!(
                    dash.as_str(),
                    "solid"
                        | "dash"
                        | "dot"
                        | "dashDot"
                        | "lgDash"
                        | "lgDashDot"
                        | "lgDashDotDot"
                        | "sysDash"
                        | "sysDot"
                        | "sysDashDot"
                        | "sysDashDotDot"
                ) || line.child("a:custDash")?.is_some()
                {
                    return Err(Unsupported);
                }
                line.ensure(
                    "a:prstDash",
                    &[
                        "a:round",
                        "a:bevel",
                        "a:miter",
                        "a:headEnd",
                        "a:tailEnd",
                        "a:extLst",
                    ],
                )?
                .set("val", dash.clone());
            }
        }
        Ok(())
    }
}

impl Node {
    // Compatibility containers affect which object a consumer displays,
    // but they do not introduce an owner. Keep them in the namespace path
    // and inspect all alternatives, including those another reader skips.
    fn collect_chart_links<'a>(
        &'a self,
        path: &mut Vec<&'a Node>,
        ids: &mut Vec<String>,
    ) -> Result<()> {
        if self.name == "c:chart" {
            let mut parents = path.iter().rev().filter(|node| {
                !matches!(
                    node.name.as_str(),
                    "mc:AlternateContent" | "mc:Choice" | "mc:Fallback"
                )
            });
            let data = parents.next().ok_or(Unsupported)?;
            if data.name != "a:graphicData"
                || data.attr("uri")
                    != Some("http://schemas.openxmlformats.org/drawingml/2006/chart")
                || parents.next().is_none_or(|n| n.name != "a:graphic")
                || parents.next().is_none_or(|n| n.name != "xdr:graphicFrame")
                || parents.next().is_none_or(|n| {
                    !matches!(
                        n.name.as_str(),
                        "xdr:oneCellAnchor" | "xdr:twoCellAnchor" | "xdr:absoluteAnchor"
                    )
                })
                || parents.next().is_none_or(|n| n.name != "xdr:wsDr")
                || parents.next().is_some()
            {
                return Err(Unsupported);
            }
            let mut id = None;
            for (key, value) in &self.attrs {
                let Some((prefix, "id")) = key.split_once(':') else {
                    continue;
                };
                let declaration = format!("xmlns:{prefix}");
                let binding = self
                    .attr(&declaration)
                    .or_else(|| path.iter().rev().find_map(|n| n.attr(&declaration)));
                if matches!(
                    binding,
                    Some(
                        "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
                            | "http://purl.oclc.org/ooxml/officeDocument/relationships"
                    )
                ) && id.replace(value).is_some()
                {
                    return Err(Unsupported);
                }
            }
            ids.push(id.filter(|v| !v.is_empty()).ok_or(Unsupported)?.clone());
        }
        let first = ids.len();
        path.push(self);
        for child in &self.children {
            child.collect_chart_links(path, ids)?;
        }
        path.pop();
        if self.name == "xdr:graphicFrame" && ids.len() > first + 1 {
            if ids[first..].iter().any(|id| *id != ids[first]) {
                return Err(Unsupported);
            }
            ids.truncate(first + 1);
        }
        Ok(())
    }
}

impl Layout {
    fn plot(&mut self) -> Result<&mut Node> {
        let root = self.root.as_mut().ok_or(Unsupported)?;
        if !self.stack.is_empty() || !self.chart || root.name != "c:chartSpace" {
            return Err(Unsupported);
        }
        root.required("c:chart")?.required("c:plotArea")
    }

    /// Resolve only frames directly under top-level anchors, in the order
    /// exposed by the worksheet chart index. Choices inside a selected frame
    /// must still agree on its relationship.
    pub fn top_level_chart_relationships(self) -> Result<Vec<String>> {
        self.chart_links(super::Purpose::TopLevelChartLinks)
    }

    /// Check all chart links in the drawing, including compatibility branches,
    /// before matching a chart by its content.
    pub fn chart_relationships(self) -> Result<Vec<String>> {
        self.chart_links(super::Purpose::ChartLinks)
    }

    fn chart_links(mut self, purpose: super::Purpose) -> Result<Vec<String>> {
        self.resolve(purpose)?;
        let root = self.root.as_ref().ok_or(Unsupported)?;
        if root.name != "xdr:wsDr" {
            return Err(Unsupported);
        }
        let mut ids = Vec::new();
        root.collect_chart_links(&mut Vec::new(), &mut ids)?;
        Ok(ids)
    }

    /// Read local chart properties without changing the chart summary.
    pub fn plot_properties(mut self) -> Result<Properties> {
        Properties::read(self.plot()?)
    }

    /// Edit the single matching axis or series by its stable identifier.
    pub fn edit_plot(
        mut self,
        bytes: &[u8],
        change: &Change,
        maximum: usize,
    ) -> Result<Option<Vec<u8>>> {
        self.check_edit()?;
        let main = self.main;
        let plot = self.plot()?;
        let mut target = None;
        for part in &mut plot.children {
            match change {
                Change::Axis(id, _) if AXES.contains(&part.name.as_str()) => {
                    if part.numeric_id("c:axId")? == *id && target.replace(part).is_some() {
                        return Err(Unsupported);
                    }
                },
                Change::Series(id, _) => {
                    let line = matches!(part.name.as_str(), "c:lineChart" | "c:scatterChart");
                    for series in part.children.iter_mut().filter(|c| c.name == "c:ser") {
                        if series.numeric_id("c:idx")? == *id
                            && (!line || target.replace(series).is_some())
                        {
                            return Err(Unsupported);
                        }
                    }
                },
                _ => {},
            }
        }
        let node = target.ok_or(Unsupported)?;
        match change {
            Change::Axis(_, axis) => axis.apply(node)?,
            Change::Series(_, series) => series.apply(node, main)?,
        }
        let mut output = Vec::with_capacity(bytes.len());
        output.extend_from_slice(bytes.get(..node.start).ok_or(Unsupported)?);
        node.emit(bytes, &mut output)?;
        output.extend_from_slice(bytes.get(node.end..).ok_or(Unsupported)?);
        if output.len() > maximum {
            return Err(Unsupported);
        }
        Ok((output != bytes).then_some(output))
    }
}
