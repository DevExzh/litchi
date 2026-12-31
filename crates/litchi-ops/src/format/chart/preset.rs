//! Presets fill in ordinary properties after all explicit assignments.
use super::formatting::Field;
use super::{
    AddProps, Argb, ChartEdit, FormatKey as Key, Kind, LegendPosition, Result, Scalar,
    SeriesFormat, Summary, Variant, admission, argb, axis, invalid,
};

struct Preset {
    name: &'static str,
    legend: Option<LegendPosition>,
    palette: &'static str,
    properties: &'static str,
}

// Names and values follow OfficeCLI's chart presets. Store the assignments
// together so hosts share the strings and the normal property parsers.
static PRESETS: &[Preset] = &[
    Preset {
        name: "minimal",
        legend: Some(LegendPosition::Bottom),
        palette: "4472C4,ED7D31,A5A5A5,FFC000,5B9BD5,70AD47",
        properties: "gridlines=E0E0E0:0.3 minorGridlines=none plotborder=none chartborder=none
                     axisLine=none majorTickMark=none minorTickMark=none tickLabelPos=nextTo
                     axisFont=9:808080 legendFont=9:808080 plotFill=none chartFill=none roundedCorners=false",
    },
    Preset {
        name: "dark",
        legend: Some(LegendPosition::Bottom),
        palette: "5B9BD5,FF6B6B,51CF66,FCC419,CC5DE8,22B8CF",
        properties: "chartFill=1E1E1E plotFill=2D2D2D gridlines=404040:0.3 minorGridlines=none
                     axisLine=555555:0.5 majorTickMark=none axisFont=9:AAAAAA legendFont=9:CCCCCC
                     title.color=FFFFFF title.size=16 plotborder=none chartborder=444444:0.5 roundedCorners=true",
    },
    Preset {
        name: "corporate",
        legend: Some(LegendPosition::Right),
        palette: "2E75B6,44546A,4472C4,A5A5A5,5B9BD5,264478",
        properties: "gridlines=D6DCE4:0.4 minorGridlines=none axisLine=8B949E:0.5 majorTickMark=out
                     minorTickMark=none axisFont=10:44546A legendFont=10:44546A title.bold=true
                     title.size=14 title.color=44546A plotFill=none chartFill=none
                     plotborder=D6DCE4:0.3 chartborder=none roundedCorners=false",
    },
    Preset {
        name: "magazine",
        legend: None,
        palette: "E15759,4E79A7,F28E2B,76B7B2,59A14F,EDC948",
        properties: "gridlines=none minorGridlines=none axisVisible=false axisLine=none majorTickMark=none
                     title.bold=true title.size=20 title.color=333333 plotFill=none chartFill=none
                     plotborder=none chartborder=none dataLabels=value labelPos=outsideEnd
                     labelFont.size=11 labelFont.color=555555 roundedCorners=false",
    },
    Preset {
        name: "dashboard",
        legend: Some(LegendPosition::Bottom),
        palette: "4CAF50,2196F3,FF9800,9C27B0,F44336,00BCD4",
        properties: "gridlines=EEEEEE:0.2 minorGridlines=none axisLine=CCCCCC:0.3 majorTickMark=none
                     axisFont=8:999999 legendFont=8:999999 title.size=11 title.bold=true title.color=555555
                     plotFill=none chartFill=none plotborder=none chartborder=E0E0E0:0.3 roundedCorners=true gapWidth=80",
    },
    Preset {
        name: "colorful",
        legend: Some(LegendPosition::Bottom),
        palette: "FF6384,36A2EB,FFCE56,4BC0C0,9966FF,FF9F40,C9CBCF,7BC8A4",
        properties: "gridlines=E8E8E8:0.3 minorGridlines=none axisLine=none majorTickMark=none
                     axisFont=10:666666 legendFont=10:444444 plotFill=none chartFill=none
                     plotborder=none chartborder=none roundedCorners=true",
    },
    Preset {
        name: "monochrome",
        legend: Some(LegendPosition::Bottom),
        palette: "1A3A5C,2E6B8A,4A9BBF,7BC0E0,B0D9EF,D6EBF5",
        properties: "gridlines=E0E0E0:0.3 minorGridlines=none axisLine=999999:0.4 majorTickMark=out
                     axisFont=9:666666 legendFont=9:666666 plotFill=none chartFill=none
                     plotborder=none chartborder=none roundedCorners=false",
    },
];

// A palette is only a hint. The caller must compare the entire rebuilt chart.
#[cfg(any(feature = "docx", feature = "pptx"))]
pub(super) fn candidate(summary: &Summary) -> Option<&'static str> {
    let colors = summary.format(Key::Colors)?;
    let colors = colors.as_str()?;
    PRESETS
        .iter()
        .find(|p| p.palette.starts_with(colors))
        .map(|p| p.name)
}

pub(super) fn is_key(key: &str) -> bool {
    ["preset", "theme", "style.preset"]
        .iter()
        .any(|name| key.eq_ignore_ascii_case(name))
}

fn parse(value: Option<Scalar<'_>>) -> Result<&'static Preset> {
    let name = match value {
        Some(Scalar::Text(s)) => s.trim(),
        _ => "",
    };
    let name = if name.eq_ignore_ascii_case("mono") {
        "monochrome"
    } else {
        name
    };
    PRESETS
        .iter()
        .find(|p| p.name.eq_ignore_ascii_case(name))
        .ok_or_else(|| invalid("unknown chart preset. Choose minimal, dark, corporate, magazine, dashboard, colorful or monochrome (mono)", "preset"))
}

impl Preset {
    fn fields(
        &self,
        variant: Variant,
        title: bool,
        legend: &mut Option<Option<LegendPosition>>,
        explicit: &[Key],
        labels: Option<super::Labels>,
    ) -> Result<Vec<(Key, Scalar<'static>)>> {
        use Key::{Axis as A, Formatting as F};
        use axis::Key as Axis;
        let kind = variant.kind;
        let axes = !matches!(
            kind,
            Kind::Pie | Kind::Doughnut | Kind::Treemap | Kind::Sunburst
        );
        let position = if explicit.contains(&F(Field::LegendFont)) {
            self.legend.or(Some(LegendPosition::Bottom))
        } else {
            self.legend
        };
        let show = legend.get_or_insert(position).is_some();
        let assigned = labels.filter(|_| explicit.contains(&Key::DataLabels));
        let hidden = assigned.is_some_and(|l| !(l.value || l.category || l.series || l.percent));
        let positioned = assigned.is_some_and(|l| l.position.is_some());
        let mut fields = Vec::with_capacity(15);
        for pair in self.properties.split_ascii_whitespace() {
            let (name, text) = pair.split_once('=').expect("preset assignment");
            let (mut key, spec) =
                super::FORMAT_PROPS[super::format_index(name).expect("registered preset key")];
            if explicit.contains(&key) {
                continue;
            }
            let fits = match key {
                A(Axis::AxisFont) => axes,
                A(_) => axes && !kind.is_extended(),
                Key::Gridlines | Key::MinorGridlines => axes && kind != Kind::Funnel,
                Key::GapWidth => matches!(kind, Kind::Bar | Kind::Column),
                Key::LabelPos => {
                    !hidden
                        && !variant.three_d
                        && !positioned
                        && (kind == Kind::Pie
                            || matches!(kind, Kind::Bar | Kind::Column)
                                && variant.grouping == super::Grouping::Standard)
                },
                F(Field::TitleColor | Field::TitleSize | Field::TitleBold) => title,
                F(Field::ChartFill) => !explicit.contains(&F(Field::ChartAreaFill)),
                F(Field::PlotFill | Field::ChartBorder | Field::PlotBorder) => true,
                F(_) if kind.is_extended() => false,
                F(Field::LabelSize | Field::LabelColor) => {
                    !hidden && !explicit.contains(&F(Field::LabelFont))
                },
                F(Field::LegendFont) => show,
                _ => true,
            };
            if !fits {
                continue;
            }
            for (combined, cat, val) in [
                (Axis::AxisLine, Axis::CatAxisLine, Axis::ValAxisLine),
                (
                    Axis::AxisVisible,
                    Axis::CatAxisVisible,
                    Axis::ValAxisVisible,
                ),
            ] {
                if key == A(combined) {
                    if explicit.contains(&A(cat)) {
                        key = A(val);
                    } else if explicit.contains(&A(val)) {
                        key = A(cat);
                    }
                }
            }
            if !explicit.contains(&key) {
                let value = spec
                    .ty
                    .coerce(text)
                    .map_err(|_| invalid("invalid chart preset property", "preset"))?;
                fields.push((key, value));
            }
        }
        Ok(fields)
    }

    fn colors(&self, explicit: &[Key]) -> Result<Vec<Argb>> {
        let overridden = explicit.iter().any(|key| {
            matches!(
                key,
                Key::Colors | Key::Formatting(Field::AreaFill | Field::Gradient | Field::Gradients)
            )
        });
        if overridden {
            return Ok(Vec::new());
        }
        self.palette
            .split(',')
            .map(|color| argb(color, "preset"))
            .collect()
    }
}

impl AddProps {
    pub(super) fn finish_preset(&mut self, spec: &mut super::Spec, count: usize) {
        if !self.requested.contains(&Key::Preset) {
            return;
        }
        let kind = spec.variant().kind;
        if matches!(kind, Kind::Line | Kind::Radar | Kind::Scatter | Kind::Combo)
            && !spec.variant().three_d
            && self.appearance.marker_color.is_none()
            && !self.requested.contains(&Key::Series(0))
        {
            self.formats.push(SeriesFormat::MatchMarkerColor);
            self.formats.push(SeriesFormat::MatchMarkerOutline);
        }
        if kind.is_extended() && !self.requested.contains(&Key::Colors) {
            self.appearance.colors.truncate(count);
        } else if matches!(kind, Kind::Pie | Kind::Doughnut) && !self.appearance.colors.is_empty() {
            spec.use_slice_palette();
            if self.appearance.vary_colors == Some(false) && !self.requested.contains(&Key::Colors)
            {
                let first = self.appearance.colors[0];
                self.appearance.colors.fill(first);
            }
        }
    }

    pub(super) fn preset(&mut self, value: Option<Scalar<'_>>) -> Result<()> {
        let preset = parse(value)?;
        let variant = self.variant.unwrap_or(Variant::new(Kind::Column));
        let kind = variant.kind;
        for (key, value) in preset.fields(
            variant,
            self.title.is_some(),
            &mut self.legend,
            &self.requested,
            self.appearance.labels,
        )? {
            self.format(key, Some(value))?;
        }
        // Excel removes series area fills when it saves a stock chart.
        if kind != Kind::Stock && self.appearance.colors.is_empty() {
            self.appearance.colors = preset.colors(&self.requested)?;
        }
        Ok(())
    }
}

fn value_axis(summary: &Summary, kind: Kind) -> Option<u32> {
    use litchi_drawingml::chart::types::AxisPosition;
    if matches!(kind, Kind::Scatter | Kind::Bubble)
        && let Some(vertical) = summary.chart.as_ref()?.plot_area.axes.iter().find(|a| {
            matches!(
                a.common().position,
                AxisPosition::Left | AxisPosition::Right
            )
        })
    {
        return Some(vertical.axis_id());
    }
    summary.axis(super::Role::Value).map(|a| a.id)
}

impl ChartEdit {
    fn apply_defaults(
        &mut self,
        summary: &Summary,
        preset: &Preset,
        variant: Variant,
        mut plot: AddProps,
    ) -> Result<()> {
        use litchi_drawingml::chart::edit::AxisChange;
        let title = self.title.as_ref().unwrap_or(&summary.title).is_some();
        let labels = self
            .rebuild
            .as_ref()
            .and_then(|s| s.appearance().labels)
            .or(plot.appearance.labels);
        for (key, value) in
            preset.fields(variant, title, &mut self.legend, &self.requested, labels)?
        {
            let name = admission::property(key);
            if !summary.extended && self.rebuild.is_none() {
                match key {
                    Key::Gridlines | Key::MinorGridlines => {
                        let Some(id) = value_axis(summary, variant.kind) else {
                            continue;
                        };
                        let Scalar::Text(text) = value else {
                            unreachable!()
                        };
                        let change = match super::gridline(text, name)? {
                            Some(Some(line)) => AxisChange::MajorGridlineStyle(line),
                            _ if key == Key::MinorGridlines => AxisChange::MinorGridlines(false),
                            _ => AxisChange::MajorGridlines(false),
                        };
                        self.axis_changes.push((id, change));
                        continue;
                    },
                    Key::GapWidth | Key::DataLabels | Key::LabelPos => {
                        plot.format(key, Some(value))?;
                        continue;
                    },
                    _ => {},
                }
            } else if !summary.extended
                && let Key::Axis(i) = key
            {
                axis::chart_changes(&mut self.axis_changes, None, i, Some(value))?;
                continue;
            }
            self.format(summary, key, name, Some(value))?;
        }
        if let Some(id) = value_axis(summary, variant.kind) {
            if let Some(Some(line)) = plot.appearance.gridlines {
                self.axis_changes
                    .push((id, AxisChange::MajorGridlineStyle(line)));
            }
            if let Some(Some(line)) = plot.appearance.minor_gridlines {
                self.axis_changes
                    .push((id, AxisChange::MinorGridlineStyle(line)));
            }
        }
        if plot.appearance.labels.is_some()
            || plot.appearance.gap_width.is_some()
            || plot.appearance.vary_colors.is_some()
        {
            let style = self.formatting.get_or_insert_default();
            style.gap = plot.appearance.gap_width;
            style.vary = plot.appearance.vary_colors;
            style.labels = plot.appearance.labels;
        }
        Ok(())
    }

    pub(super) fn preset(&mut self, summary: &Summary, value: Option<Scalar<'_>>) -> Result<()> {
        let preset = parse(value)?;
        let variant = self
            .rebuild
            .as_ref()
            .map(super::Spec::variant)
            .or(summary.variant)
            .ok_or_else(|| {
                admission::unsupported("preset", "this chart has no supported preset")
            })?;
        let kind = variant.kind;
        if summary.extended {
            // A preceding paint assignment can be patched on its own.
            // Attribute a failed rebuild to the preset, not its implicit fields.
            self.rebuild_format.get_or_insert(Key::Preset);
            self.rebuild(summary, "preset")?;
        }
        let mut plot = self.local_overrides(summary);
        let mut colors = if kind == Kind::Stock {
            Vec::new()
        } else if self.requested.contains(&Key::Colors) && !summary.extended {
            let ap = self
                .rebuild
                .as_mut()
                .map_or(&mut plot.appearance, super::Spec::appearance_mut);
            std::mem::take(&mut ap.colors)
        } else {
            preset.colors(&self.requested)?
        };
        let uniform = plot.appearance.vary_colors == Some(false);
        self.apply_defaults(summary, preset, variant, plot)?;
        if colors.is_empty() {
            return Ok(());
        }
        if matches!(kind, Kind::Line | Kind::Radar | Kind::Scatter | Kind::Combo)
            && !self
                .formats
                .iter()
                .any(|(_, _, f)| matches!(f, SeriesFormat::MarkerColor(_)))
        {
            self.formats
                .push((None, "preset", SeriesFormat::MatchMarkerColor));
            self.formats
                .push((None, "preset", SeriesFormat::MatchMarkerOutline));
        }
        let slices = matches!(kind, Kind::Pie | Kind::Doughnut);
        if uniform && slices && !self.requested.contains(&Key::Colors) {
            let first = colors[0];
            colors.fill(first);
        }
        if let Some(spec) = &mut self.rebuild {
            if slices {
                if self.requested.contains(&Key::VaryColors)
                    && !self.requested.contains(&Key::Colors)
                    && spec.appearance().vary_colors == Some(false)
                {
                    let first = colors[0];
                    colors.fill(first);
                }
                spec.use_slice_palette();
                for series in spec.series_mut() {
                    series.color = None;
                }
                spec.appearance_mut().colors = colors;
                return Ok(());
            }
            for (series, color) in spec.series_mut().iter_mut().zip(colors) {
                series.color = Some(color);
            }
        } else if slices {
            // All rings share category indices. A dotted override applies to
            // the slices of the specified ring, never to the series fill.
            let count = summary
                .series
                .iter()
                .map(|s| s.values.len())
                .max()
                .unwrap_or(0);
            colors.truncate(count);
            for (id, override_color) in self.series_colors.drain(..) {
                if let Some(rgb) = override_color {
                    for i in 0..colors.len() {
                        self.formats.push((
                            Some(id),
                            "preset",
                            SeriesFormat::SliceColor(i as u32, rgb),
                        ));
                    }
                }
            }
            self.formatting.get_or_insert_default().slices = colors;
        } else {
            for (series, color) in summary.series.iter().zip(colors) {
                if !self.series_colors.iter().any(|(i, _)| *i == series.index) {
                    self.series_colors.push((series.index, Some(color)));
                }
            }
        }
        Ok(())
    }

    // Some explicit assignments normally trigger a rebuild. When the
    // preset can apply all of them locally, keep the rest of the original
    // chart intact, including any previous preset formatting.
    fn local_overrides(&mut self, summary: &Summary) -> AddProps {
        let mut plot = AddProps::default();
        if self.rebuild_format.is_none() || summary.extended || self.data_replaced {
            return plot;
        }
        let Some(spec) = self.rebuild.as_ref() else {
            return plot;
        };
        let ap = spec.appearance();
        if self.requested.contains(&Key::Colors)
            && (ap.colors.len() > 8 || spec.variant().kind == Kind::Stock)
        {
            return plot;
        }
        for key in &self.requested {
            match key {
                Key::Colors => plot.appearance.colors.clone_from(&ap.colors),
                Key::Gridlines => plot.appearance.gridlines.clone_from(&ap.gridlines),
                Key::MinorGridlines => plot
                    .appearance
                    .minor_gridlines
                    .clone_from(&ap.minor_gridlines),
                Key::DataLabels | Key::LabelPos => plot.appearance.labels = ap.labels,
                Key::GapWidth => plot.appearance.gap_width = ap.gap_width,
                Key::VaryColors => plot.appearance.vary_colors = ap.vary_colors,
                Key::Axis(_)
                | Key::Formatting(_)
                | Key::Series(_)
                | Key::Preset
                | Key::Marker
                | Key::MarkerSize
                | Key::LineWidth
                | Key::Smooth
                | Key::AxisMin
                | Key::AxisMax
                | Key::MajorUnit => {},
                _ => return AddProps::default(),
            }
        }
        // Leave invalid assignments for the normal deferred validation so
        // warning retries see the explicit key rather than the preset alias.
        if admission::check(spec, &self.requested).is_err() || spec.validate_appearance().is_err() {
            return AddProps::default();
        }
        self.rebuild = None;
        self.rebuild_format = None;
        plot
    }
}
