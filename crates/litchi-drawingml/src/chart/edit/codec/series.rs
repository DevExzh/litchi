//! Apply one property across a plot in one pass over its XML ranges.
use super::super::SeriesFormat;
use super::*;
use crate::chart::series::{ErrorBarValueType as Bars, TrendlineType as Trend};
use NamespaceKind::{Chart, Drawing};

use super::order::Update;
mod point;
mod rule;

pub(super) enum ColorTarget {
    Area,
    Line,
    Marker,
}

impl Update<'_> {
    // A scatter group can contain both connected and marker-only series.
    // A 3D line paints the band itself, independently of its outline.
    pub(super) fn color_target(&self, ser: usize) -> Result<ColorTarget> {
        let group = self.doc.node(ser).parent.ok_or_else(invalid)?;
        let line = match self.doc.node(group).local.as_slice() {
            b"lineChart" | b"stockChart" => true,
            b"scatterChart" => {
                let hidden = self
                    .find(ser, "spPr", Chart)
                    .and_then(|sp| self.find(sp, "ln", Drawing))
                    .and_then(|ln| self.find(ln, "noFill", Drawing))
                    .is_some();
                return Ok(if hidden {
                    ColorTarget::Marker
                } else {
                    ColorTarget::Line
                });
            },
            b"radarChart" => match self.doc.child(group, b"radarStyle", Chart)? {
                Some(i) => {
                    self.doc.attribute_from(self.xml, i, b"val")?.as_deref() != Some(b"filled")
                },
                None => true,
            },
            _ => false,
        };
        Ok(if line {
            ColorTarget::Line
        } else {
            ColorTarget::Area
        })
    }

    fn marker_fill(
        &self,
        group: usize,
        series: usize,
        change: SeriesFormat,
    ) -> Result<Option<String>> {
        let attr = |id| self.doc.attribute_from(self.xml, id, b"val");
        let symbol = self
            .find(series, "marker", Chart)
            .and_then(|m| self.find(m, "symbol", Chart))
            .map(attr)
            .transpose()?
            .flatten();
        let visible = if let Some(v) = symbol {
            v != b"none"
        } else {
            let (key, hidden): (&str, &[&[u8]]) = match self.doc.node(group).local.as_slice() {
                b"lineChart" => ("marker", &[b"0", b"false"]),
                b"scatterChart" => ("scatterStyle", &[b"line", b"smooth", b"none"]),
                b"radarChart" => ("radarStyle", &[b"standard", b"filled"]),
                _ => return Ok(None),
            };
            let style = self
                .find(group, key, Chart)
                .map(attr)
                .transpose()?
                .flatten();
            !style.is_some_and(|v| hidden.contains(&v.as_slice()))
        };
        if !visible {
            return Ok(None);
        }
        let source = if change == SeriesFormat::MatchMarkerOutline {
            let shape = self
                .find(series, "marker", Chart)
                .and_then(|m| self.find(m, "spPr", Chart));
            if shape
                .and_then(|sp| self.find(sp, "ln", Drawing))
                .and_then(|ln| self.find(ln, "noFill", Drawing))
                .is_some()
            {
                return Ok(None);
            }
            shape
        } else {
            self.find(series, "spPr", Chart)
                .and_then(|sp| self.find(sp, "ln", Drawing))
        };
        let Some(fill) = source.and_then(|i| self.find(i, "solidFill", Drawing)) else {
            return Ok(None);
        };
        let node = self.doc.node(fill);
        Ok(Some(
            std::str::from_utf8(&self.xml[node.start..node.end])
                .map_err(|_| invalid())?
                .to_owned(),
        ))
    }

    // Only the type and its parameters belong to the assignment. Preserve
    // the producer's spelling of every other child, including extensions.
    fn parameters(
        &self,
        parent: usize,
        kind: &str,
        token: &str,
        params: &str,
        replace: &[&str],
    ) -> Result<String> {
        let node = self.doc.node(parent);
        let ty = self.find(parent, kind, Chart).ok_or_else(invalid)?;
        let attr = self
            .doc
            .find_attribute(self.xml, ty, b"val")?
            .ok_or_else(invalid)?;
        let mut out = self.xml[node.start..attr.value_range.start].to_vec();
        out.extend_from_slice(token.as_bytes());
        let mut cursor = attr.value_range.end;
        let mut at = self.doc.node(ty).end;
        if kind == "errValType"
            && let Some(cap) = self.find(parent, "noEndCap", Chart)
        {
            at = self.doc.node(cap).end;
        }
        if at < cursor {
            return Err(invalid());
        }
        out.extend_from_slice(&self.xml[cursor..at]);
        out.extend_from_slice(params.as_bytes());
        cursor = at;
        for child in self.children(parent) {
            let item = self.doc.node(child);
            if self.doc.matches_namespace(item, Chart)
                && replace.iter().any(|name| item.local == name.as_bytes())
            {
                if item.start < cursor || self.children(child).next().is_some() {
                    return Err(invalid());
                }
                out.extend_from_slice(&self.xml[cursor..item.start]);
                cursor = item.end;
            }
        }
        out.extend_from_slice(&self.xml[cursor..node.end]);
        String::from_utf8(out).map_err(|_| invalid())
    }

    // A sparse cache can skip positions even below ptCount. Never attach
    // an override to a missing value, or to a label at the same index.
    fn point_cache(&self, ser: usize) -> Result<usize> {
        let values = self
            .find(ser, "val", Chart)
            .or_else(|| self.find(ser, "yVal", Chart))
            .ok_or_else(invalid)?;
        let data = self
            .find(values, "numLit", Chart)
            .or_else(|| {
                self.find(values, "numRef", Chart)
                    .and_then(|r| self.find(r, "numCache", Chart))
            })
            .ok_or_else(invalid)?;
        Ok(data)
    }

    fn point_number(&self, i: usize) -> Result<f64> {
        let v = self.doc.node(self.find(i, "v", Chart).ok_or_else(invalid)?);
        let text = &self.xml[v.open_end..v.close_start.ok_or_else(invalid)?];
        std::str::from_utf8(text)
            .ok()
            .and_then(|s| s.trim().parse::<f64>().ok())
            .filter(|n| n.is_finite())
            .ok_or_else(invalid)
    }

    fn point_value(&self, ser: usize, index: u32) -> Result<f64> {
        let data = self.point_cache(ser)?;
        for i in self.children(data) {
            let n = self.doc.node(i);
            if n.local == b"pt"
                && self.doc.matches_namespace(n, Chart)
                && parse_u32(
                    &self
                        .doc
                        .attribute_from(self.xml, i, b"idx")?
                        .ok_or_else(invalid)?,
                )? == index
            {
                return self.point_number(i);
            }
        }
        Err(Error::Invalid(
            "the series has no value at this position".into(),
        ))
    }

    fn patch(
        &self,
        ser: usize,
        change: SeriesFormat,
        chart: &[u8],
        drawing: &[u8],
        point: &mut point::Point,
    ) -> Result<Option<(Range<usize>, String)>> {
        use SeriesFormat as F;
        let group = self.doc.node(ser).parent.ok_or_else(invalid)?;
        let family = self.doc.node(group).local.as_slice();
        let line = matches!(family, b"lineChart" | b"scatterChart");
        let supported = match change {
            F::SliceColor(..) => matches!(family, b"pieChart" | b"pie3DChart" | b"doughnutChart"),
            F::SeriesMarker(..) => line || family == b"radarChart",
            F::Marker(_) | F::MarkerSize(_) | F::MarkerColor(_) => {
                line || matches!(family, b"radarChart" | b"line3DChart")
            },
            F::Smooth(_) => line,
            F::ColorRule(..) | F::ClearColorRule(..) => {
                matches!(family, b"barChart" | b"bar3DChart")
            },
            F::Invert(_) => matches!(family, b"barChart" | b"bar3DChart" | b"bubbleChart"),
            F::Trend(_) | F::ErrorBars(_) => {
                line || matches!(family, b"areaChart" | b"barChart" | b"bubbleChart")
            },
            _ => true,
        };
        if !supported {
            return Ok(None);
        }
        let c = |name: &str, v: &str| element(chart, name, &format!(r#" val="{v}""#), "");
        let a = |name: &str, attr: &str, body: &str| element(drawing, name, attr, body);
        let color = |rgb: crate::color::Rgb| self.solid_fill(drawing, rgb.into());
        let mut body = String::new();
        let mut attr = "val";
        let mut value = String::new();
        let mut clear = false;
        let mut parameters = None;
        let mut parent = ser;

        let path = match change {
            F::ColorRule(..) | F::ClearColorRule(..) => {
                return self.rule_points(ser, chart, drawing, change);
            },
            F::Marker(v) | F::SeriesMarker(_, v) => {
                value = v.xml_value().into();
                "marker symbol"
            },
            F::MarkerSize(v @ 2..=72) => {
                value = v.to_string();
                "marker size"
            },
            F::MatchMarkerColor | F::MatchMarkerOutline => {
                let Some(fill) = self.marker_fill(group, ser, change)? else {
                    return Ok(Some((0..0, String::new())));
                };
                body = fill;
                if change == F::MatchMarkerOutline {
                    "marker spPr ln solidFill"
                } else {
                    "marker spPr solidFill"
                }
            },
            F::MarkerColor(v) => {
                body = color(v);
                "marker spPr solidFill"
            },
            F::SliceColor(index, _)
            | F::PointColor(index, _)
            | F::PointLine(index, _)
            | F::PointExplosion(index, _)
            | F::PointMarker(index, _) => {
                let slice = matches!(change, F::SliceColor(..));
                let marker = line || family == b"radarChart";
                let pie = matches!(family, b"pieChart" | b"pie3DChart" | b"doughnutChart");
                // Validate the addressed cache position for every override.
                // Preset slice palettes already account for differing ring sizes.
                let negative = !slice && self.point_value(ser, index)? < 0.;
                // Excel otherwise inverts even an explicit negative fill to white.
                let negative_fill = negative
                    && matches!(change, F::PointColor(..))
                    && matches!(family, b"barChart" | b"bar3DChart" | b"bubbleChart");
                let mut before = None;
                for point in self.children(ser) {
                    let node = self.doc.node(point);
                    if node.local != b"dPt" || !self.doc.matches_namespace(node, Chart) {
                        continue;
                    }
                    let mut ids = self.children(point).filter(|&i| {
                        let n = self.doc.node(i);
                        n.local == b"idx" && self.doc.matches_namespace(n, Chart)
                    });
                    let id = ids.next().ok_or_else(invalid)?;
                    if !slice && ids.next().is_some() {
                        return Err(invalid());
                    }
                    let val = self
                        .doc
                        .attribute_from(self.xml, id, b"val")?
                        .ok_or_else(invalid)?;
                    let current = parse_u32(&val)?;
                    if current > index && before.is_none() {
                        before = Some(node.start);
                    }
                    if current == index {
                        if parent != ser {
                            return Err(invalid());
                        }
                        parent = point;
                    }
                }
                if parent == ser && slice {
                    // Rings can have different numbers of slices.
                    if let Some(values) = self.find(ser, "val", Chart)
                        && let Some(cache) = self.find(values, "numLit", Chart).or_else(|| {
                            self.find(values, "numRef", Chart)
                                .and_then(|r| self.find(r, "numCache", Chart))
                        })
                        && let Some(count) = self.find(cache, "ptCount", Chart)
                        && let Some(n) = self.doc.attribute_from(self.xml, count, b"val")?
                        && index >= parse_u32(&n)?
                    {
                        return Ok(Some((0..0, String::new())));
                    }
                }
                let explosion = matches!(change, F::PointExplosion(..));
                let root = if marker { "marker" } else { "spPr" };
                let template = if slice {
                    None
                } else {
                    self.find(ser, root, Chart)
                };
                // The order of an outline and a color must not matter, so a color
                // also adds the flag to a point that an outline created.
                let unflagged = matches!(change, F::PointColor(..))
                    && matches!(family, b"barChart" | b"bar3DChart" | b"bubbleChart")
                    && self.find(ser, "invertIfNegative", Chart).is_none()
                    && self.find(parent, "invertIfNegative", Chart).is_none();
                if parent != ser && (negative_fill || unflagged) {
                    point.with_change = !negative_fill;
                    point.inversion =
                        Some(match self.doc.child(parent, b"invertIfNegative", Chart)? {
                            Some(i) => self.attribute(i, "val", "0", false)?,
                            None => self.insert_ordered(
                                parent,
                                "invertIfNegative",
                                Chart,
                                c("invertIfNegative", "0"),
                            )?,
                        });
                }
                if parent == ser
                    || (!explosion
                        && template.is_some()
                        && self.find(parent, root, Chart).is_none())
                {
                    let invert = if matches!(family, b"barChart" | b"bar3DChart" | b"bubbleChart") {
                        if self.find(ser, "invertIfNegative", Chart).is_some() {
                            Some(!negative_fill && self.switch(ser, "invertIfNegative")?)
                        } else {
                            // Office inverts negative values when the flag is
                            // missing, so an outline must not write one.
                            (!matches!(change, F::PointLine(..))).then_some(false)
                        }
                    } else {
                        None
                    };
                    let alternate = if negative
                        && parent == ser
                        && invert != Some(false)
                        && matches!(family, b"barChart" | b"bar3DChart")
                        && matches!(change, F::PointLine(..))
                    {
                        self.negative_fill(ser)?
                    } else {
                        None
                    };
                    // Expanding an empty shape twice would overlap the two insertions.
                    let template =
                        template.filter(|&i| alternate.is_none() || !self.doc.node(i).is_empty());
                    point.new = Some(point::NewPoint {
                        index,
                        before: if slice { None } else { before },
                        invert: if alternate.is_some() {
                            Some(false)
                        } else {
                            invert
                        },
                        alternate,
                        template,
                        target: (parent != ser).then_some(parent),
                    });
                    parent = ser;
                }
                match change {
                    F::PointExplosion(_, n @ 0..=400) if pie => {
                        value = n.to_string();
                        "explosion"
                    },
                    F::PointMarker(_, symbol) if marker => {
                        value = symbol.xml_value().into();
                        "marker symbol"
                    },
                    F::PointColor(_, color) | F::PointLine(_, color) | F::SliceColor(_, color)
                        if marker
                            || pie
                            || matches!(
                                family,
                                b"barChart" | b"bar3DChart" | b"bubbleChart" | b"areaChart"
                            ) =>
                    {
                        body = Self {
                            worksheet: false,
                            ..*self
                        }
                        .solid_fill(drawing, color);
                        match (marker, matches!(change, F::PointLine(..))) {
                            (true, true) => "marker spPr ln solidFill",
                            (true, false) => "marker spPr solidFill",
                            (false, true) => "spPr ln solidFill",
                            (false, false) => "spPr solidFill",
                        }
                    },
                    _ => return Err(invalid()),
                }
            },
            F::Width(v @ 1..=20_116_800) => {
                attr = "w";
                value = v.to_string();
                "spPr ln"
            },
            F::Dash(v) => {
                value = v.as_str().into();
                "spPr ln prstDash"
            },
            F::Outline(v) => {
                body = v.map_or_else(|| a("noFill", "", ""), color);
                "spPr ln solidFill"
            },
            F::Smooth(v) => {
                value = u8::from(v).to_string();
                "smooth"
            },
            F::Invert(v) => {
                value = u8::from(v).to_string();
                "invertIfNegative"
            },
            F::Alpha(v @ 0..=100_000) | F::AlphaWithoutTheme(v @ 0..=100_000) => {
                if family == b"scatterChart"
                    && self.find(group, "scatterStyle", Chart).is_some_and(|i| {
                        self.doc
                            .attribute_from(self.xml, i, b"val")
                            .ok()
                            .flatten()
                            .as_deref()
                            == Some(b"marker")
                    })
                {
                    return Err(Error::Invalid(
                        "series transparency needs a visible line on a marker-only scatter chart"
                            .into(),
                    ));
                }
                value = v.to_string();
                if line || matches!(family, b"line3DChart" | b"stockChart") {
                    "spPr ln solidFill srgbClr alpha"
                } else {
                    "spPr solidFill srgbClr alpha"
                }
            },
            F::Shadow(shadow) => {
                if let Some((rgb, blur, dist, dir, opacity)) = shadow {
                    let color = crate::chart::edit::formatting::Color::Rgb(rgb);
                    body = crate::fill::shadow_xml(
                        drawing,
                        (color, blur, dist, dir, opacity),
                        false,
                        false,
                    )
                    .map_err(|_| invalid())?;
                } else {
                    clear = true;
                }
                "spPr effectLst outerShdw"
            },
            F::ErrorBars(bars) => {
                if let Some((kind, n)) = bars {
                    if !n.is_finite() || n < 0.0 {
                        return Err(invalid());
                    }
                    let ty = match kind {
                        Bars::Fixed => "fixedVal",
                        Bars::Percentage => "percentage",
                        Bars::StdDev => "stdDev",
                        Bars::StdErr => "stdErr",
                        Bars::Custom => return Err(invalid()),
                    };
                    let horizontal = self.find(group, "barDir", Chart).is_some_and(|i| {
                        self.doc
                            .attribute_from(self.xml, i, b"val")
                            .ok()
                            .flatten()
                            .as_deref()
                            == Some(b"bar")
                    });
                    let scalar = if kind == Bars::StdErr {
                        String::new()
                    } else {
                        c("val", &n.to_string())
                    };
                    let fields = c("errDir", if horizontal { "x" } else { "y" })
                        + &c("errBarType", "both")
                        + &c("errValType", ty)
                        + &scalar;
                    body = element(chart, "errBars", "", &fields);
                    parameters = Some(("errValType", ty, scalar, &["plus", "minus", "val"][..]));
                } else {
                    clear = true;
                }
                "errBars"
            },
            F::Trend(trend) => {
                if let Some((kind, n, f, b)) = trend {
                    if !f.is_finite() || !b.is_finite() || f < 0.0 || b < 0.0 {
                        return Err(invalid());
                    }
                    let ty = match kind {
                        Trend::Linear => "linear",
                        Trend::Logarithmic => "log",
                        Trend::Exponential => "exp",
                        Trend::Polynomial if (2..=6).contains(&n) => "poly",
                        Trend::Power => "power",
                        Trend::MovingAverage if (2..=255).contains(&n) => "movingAvg",
                        _ => return Err(invalid()),
                    };
                    let mut fields = String::new();
                    if kind == Trend::Polynomial {
                        fields += &c("order", &n.to_string());
                    }
                    if kind == Trend::MovingAverage {
                        fields += &c("period", &n.to_string());
                    }
                    if f > 0.0 {
                        fields += &c("forward", &f.to_string());
                    }
                    if b > 0.0 {
                        fields += &c("backward", &b.to_string());
                    }
                    // Some consumers display both labels when these flags are absent.
                    let new =
                        c("trendlineType", ty) + &fields + &c("dispRSqr", "0") + &c("dispEq", "0");
                    body = element(chart, "trendline", "", &new);
                    let replace = if f > 0.0 || b > 0.0 {
                        &["order", "period", "forward", "backward"][..]
                    } else {
                        &["order", "period"][..]
                    };
                    parameters = Some(("trendlineType", ty, fields, replace));
                } else {
                    clear = true;
                }
                "trendline"
            },
            _ => return Err(invalid()),
        };
        let mut parts = path.split_ascii_whitespace().peekable();
        while let Some(name) = parts.next() {
            let last = parts.peek().is_none();
            let p = self.doc.node(parent);
            let ns = if matches!(p.local.as_slice(), b"ser" | b"marker" | b"dPt") {
                Chart
            } else {
                Drawing
            };
            let mut matching = self.children(parent).filter(|&i| {
                let node = self.doc.node(i);
                self.doc.matches_namespace(node, ns)
                    && match name {
                        "srgbClr" => matches!(
                            node.local.as_slice(),
                            b"schemeClr"
                                | b"srgbClr"
                                | b"sysClr"
                                | b"prstClr"
                                | b"scrgbClr"
                                | b"hslClr"
                        ),
                        "solidFill" => FILLS.contains(&node.local.as_slice()),
                        "prstDash" => matches!(node.local.as_slice(), b"prstDash" | b"custDash"),
                        _ => node.local == name.as_bytes(),
                    }
            });
            if point
                .new
                .as_ref()
                .is_none_or(|n| n.template.is_some() && !matches!(change, F::PointExplosion(..)))
                && let Some(i) = matching.next()
            {
                let node = self.doc.node(i);
                if matching.next().is_some() {
                    return Err(invalid());
                }
                if !last {
                    if name == "solidFill" && node.local != b"solidFill" {
                        if family == b"scatterChart" && node.local == b"noFill" {
                            return Err(Error::Invalid("series transparency is unavailable for a scatter series with no line".into()));
                        }
                        return Err(invalid());
                    }
                    parent = i;
                    continue;
                }
                if let F::PointColor(_, color) | F::PointLine(_, color) | F::SliceColor(_, color) =
                    change
                {
                    if self.shows(parent, color)? {
                        return Ok(Some((0..0, String::new())));
                    }
                    if point.new.is_none()
                        && !matches!(change, F::SliceColor(..))
                        && node.local == b"solidFill"
                        && let Some(rgb) = self.doc.child(i, b"srgbClr", Drawing)?
                    {
                        // A transformed color must not be mistaken for plain RGB.
                        // Preserve unknown children instead of overwriting them.
                        if self.children(rgb).any(|child| {
                            let n = self.doc.node(child);
                            n.local != b"alpha" || !self.doc.matches_namespace(n, Drawing)
                        }) {
                            return Err(invalid());
                        }
                        if color.alpha().is_none()
                            && self.children(rgb).next().is_none()
                            && self
                                .doc
                                .attribute_from(self.xml, rgb, b"val")?
                                .is_some_and(|v| {
                                    v.eq_ignore_ascii_case(color.rgb().to_string().as_bytes())
                                })
                        {
                            return Ok(Some((0..0, String::new())));
                        }
                    }
                }
                if body.is_empty() && !clear && node.local == name.as_bytes() {
                    return self
                        .attribute(
                            i,
                            attr,
                            &value,
                            matches!(name, "symbol" | "size" | "prstDash"),
                        )
                        .map(Some);
                }
                if let Some((field, ty, params, replace)) = &parameters {
                    body = self.parameters(i, field, ty, params, replace)?;
                    return Ok(Some((node.start..node.end, body)));
                }
                if self.children(i).any(|j| {
                    self.doc.node(j).local == b"extLst"
                        || !self.doc.matches_namespace(self.doc.node(j), ns)
                }) {
                    return Err(invalid());
                }
                if body.is_empty() && !clear {
                    body = a(name, &format!(r#" val="{value}""#), "");
                }
                return Ok(Some((node.start..node.end, body)));
            }
            if clear {
                return Ok(Some((0..0, String::new())));
            }
            if name == "effectLst" && self.find(parent, "effectDag", Drawing).is_some() {
                return Err(invalid());
            }
            let mut missing = std::iter::once(name).chain(parts).collect::<Vec<_>>();
            if !body.is_empty() {
                missing.pop();
            }
            for mut tag in missing.into_iter().rev() {
                let attributes = if tag == "srgbClr" {
                    // A workbook can have no theme. Use the Office accent palette
                    // only for an implicit color, keeping any existing color node.
                    const ACCENTS: [&str; 6] =
                        ["4472C4", "ED7D31", "A5A5A5", "FFC000", "5B9BD5", "70AD47"];
                    let order = self.find(ser, "order", Chart).ok_or_else(invalid)?;
                    let order = self
                        .doc
                        .attribute_from(self.xml, order, b"val")?
                        .ok_or_else(invalid)?;
                    let slot = parse_u32(&order)? as usize % ACCENTS.len();
                    if matches!(change, F::AlphaWithoutTheme(_)) {
                        format!(r#" val="{}""#, ACCENTS[slot])
                    } else {
                        tag = "schemeClr";
                        format!(r#" val="accent{}""#, slot + 1)
                    }
                } else if body.is_empty() {
                    format!(r#" {attr}="{value}""#)
                } else {
                    String::new()
                };
                let prefix = if matches!(
                    tag,
                    "explosion"
                        | "marker"
                        | "symbol"
                        | "size"
                        | "spPr"
                        | "smooth"
                        | "invertIfNegative"
                ) {
                    chart
                } else {
                    drawing
                };
                if tag == "spPr"
                    && let Some(fill) = point.new.as_ref().and_then(|p| p.alternate.as_deref())
                {
                    body.insert_str(0, fill);
                }
                body = if body.is_empty() && matches!(tag, "prstDash" | "symbol" | "size") {
                    self.leaf(prefix, tag, &attributes)
                } else {
                    element(prefix, tag, &attributes, &body)
                };
                // Excel draws automatic markers at nine points, but uses
                // five for a newly specified symbol without a size.
                if tag == "symbol"
                    && !matches!(value.as_str(), "none" | "auto")
                    && matches!(change, F::SeriesMarker(..) | F::PointMarker(..))
                    && (p.local != b"marker" || self.find(parent, "size", Chart).is_none())
                {
                    body.push_str(&c("size", "9"));
                }
            }
            return self.insert_ordered(parent, name, ns, body).map(Some);
        }
        Err(invalid())
    }
}

fn invalid() -> Error {
    Error::Invalid("invalid or ambiguous chart series formatting".into())
}

pub(crate) fn apply(xml: &[u8], index: Option<u32>, change: SeriesFormat) -> Result<Vec<u8>> {
    apply_one(xml, index, change, false)
}

/// Format a series on a worksheet chart identified by its stable index.
/// The host checks exclusive ownership. Validate the combined result once
/// so a compound marker or line edit does not repeatedly parse the model.
///
/// # Errors
/// Returns an error if a requested change is invalid or ambiguous, or
/// the updated chart cannot be read.
pub fn format_worksheet_series(
    xml: &[u8],
    index: u32,
    changes: &[SeriesFormat],
) -> Result<Option<Vec<u8>>> {
    let mut result = None;
    for &change in changes {
        result = Some(apply_one(
            result.as_deref().unwrap_or(xml),
            Some(index),
            change,
            true,
        )?);
    }
    if let Some(updated) = result.as_deref() {
        if updated == xml {
            return Ok(None);
        }
        read(updated)?;
    }
    Ok(result)
}

pub(crate) fn apply_one(
    xml: &[u8],
    index: Option<u32>,
    change: SeriesFormat,
    worksheet: bool,
) -> Result<Vec<u8>> {
    use SeriesFormat as F;
    let (index, worksheet) = match change {
        F::PointColor(..) | F::PointLine(..) | F::PointExplosion(..) | F::PointMarker(..) => {
            (index.or(Some(0)), false)
        },
        F::SeriesMarker(id, _) => {
            if index.is_some_and(|i| i != id) {
                return Err(invalid());
            }
            (Some(id), false)
        },
        _ => (index, worksheet),
    };
    let mut doc = Document::parse(xml)?;
    let (drawing, amended) = order::drawing_prefix(&mut doc, xml)?;
    let xml = amended.as_deref().unwrap_or(xml);
    let chart = doc.prefix(doc.root);
    let u = Update {
        xml,
        doc: &doc,
        worksheet,
    };
    let plot = doc.plot_area()?;
    let mut output = Vec::with_capacity(xml.len());
    let mut offset = 0;
    let mut count = 0;
    for g in u.children(plot).filter(|&i| {
        doc.matches_namespace(doc.node(i), Chart) && doc.node(i).local.ends_with(b"Chart")
    }) {
        for s in u
            .children(g)
            .filter(|&i| doc.node(i).local == b"ser" && doc.matches_namespace(doc.node(i), Chart))
        {
            if let Some(index) = index {
                let id = u.find(s, "idx", Chart).ok_or_else(invalid)?;
                if parse_u32(&doc.attribute_from(xml, id, b"val")?.ok_or_else(invalid)?)? != index {
                    continue;
                }
            }
            let mut point = point::Point::default();
            let Some(mut patch) = u.patch(s, change, &chart, &drawing, &mut point)? else {
                continue;
            };
            count += 1;
            if let Some(new) = point.new {
                patch = u.new_point(s, &chart, change, new, patch)?;
            }
            // A positive point that already has the color stays as it is.
            if point.with_change && patch.0.end == 0 {
                point.inversion = None;
            }
            for (range, body) in point.inversion.into_iter().chain([patch]) {
                if range.end == 0 {
                    continue;
                }
                output.extend_from_slice(xml.get(offset..range.start).ok_or_else(invalid)?);
                output.extend_from_slice(body.as_bytes());
                offset = range.end;
                if output.len() > validation::MAX_XML_BYTES {
                    return Err(validation::limit(
                        crate::LimitKind::XmlBytes,
                        output.len(),
                        validation::MAX_XML_BYTES,
                    ));
                }
            }
        }
    }
    if count == 0 && matches!(change, F::ColorRule(..)) {
        return Err(Error::Invalid(
            "a color rule needs at least one cached column or bar value".into(),
        ));
    }
    if count == 0 && !matches!(change, F::ClearColorRule(..)) || index.is_some() && count != 1 {
        return Err(Error::Invalid(
            "the selected chart series does not support this property".into(),
        ));
    }
    if let F::ColorRule(t, low, high) | F::ClearColorRule(t, low, high) = change {
        let value = matches!(change, F::ColorRule(..)).then(|| format!("{t}:{low}:{high}"));
        let (range, body) = u.remember(&chart, value.as_deref())?;
        if range.end != 0 {
            output.extend_from_slice(xml.get(offset..range.start).ok_or_else(invalid)?);
            output.extend_from_slice(body.as_bytes());
            offset = range.end;
        }
    }
    output.extend_from_slice(&xml[offset..]);
    Ok(output)
}
