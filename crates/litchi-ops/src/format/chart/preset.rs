//! Chart presets supply ordinary assignments after the explicit keys have
//! been admitted. Only the resulting formatting is stored in the file.
use super::SeriesFormat;
use super::formatting::Field;
use super::{
    AddProps, Argb, ChartEdit, FormatKey as Key, Kind, LegendPosition, Result, Scalar, Summary,
    admission, argb, axis, invalid,
};
use crate::value::{Color, ColorContext};

#[derive(Debug)]
struct Preset {
    name: &'static str,
    palette: &'static str,
    background: &'static str,
    font: &'static str,
    legend: Option<LegendPosition>,
    gridlines: bool,
}

use LegendPosition::{Bottom, Top};
static PRESETS: &[Preset] = &[
    Preset {
        name: "minimal",
        palette: "374151,9CA3AF,6B7280,D1D5DB,4B5563,111827",
        background: "none",
        font: "10:4B5563:Calibri",
        legend: None,
        gridlines: false,
    },
    Preset {
        name: "dark",
        palette: "60A5FA,34D399,FBBF24,F87171,A78BFA,22D3EE",
        background: "1F2937",
        font: "10:F3F4F6:Calibri",
        legend: Some(Bottom),
        gridlines: false,
    },
    Preset {
        name: "corporate",
        palette: "4472C4,ED7D31,A5A5A5,FFC000,5B9BD5,70AD47",
        background: "FFFFFF",
        font: "10:203864:Calibri",
        legend: Some(Bottom),
        gridlines: true,
    },
    Preset {
        name: "magazine",
        palette: "B91C1C,1F2937,D97706,0369A1,047857,7C3AED",
        background: "FFFBF5",
        font: "11:292524:Georgia",
        legend: Some(Top),
        gridlines: true,
    },
    Preset {
        name: "dashboard",
        palette: "0D9488,2563EB,F59E0B,EF4444,8B5CF6,64748B",
        background: "F8FAFC",
        font: "9:334155:Segoe UI",
        legend: Some(Top),
        gridlines: false,
    },
    Preset {
        name: "colorful",
        palette: "2563EB,EC4899,16A34A,F97316,9333EA,06B6D4",
        background: "FFFFFF",
        font: "10:334155:Calibri",
        legend: Some(Bottom),
        gridlines: true,
    },
    Preset {
        name: "monochrome",
        palette: "222222,666666,AAAAAA,444444,888888,CCCCCC",
        background: "FFFFFF",
        font: "10:333333:Calibri",
        legend: Some(Bottom),
        gridlines: true,
    },
];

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
        kind: Kind,
        title: bool,
        legend: &mut Option<Option<LegendPosition>>,
        explicit: &[Key],
    ) -> Result<Vec<(Key, Scalar<'static>)>> {
        use Key::Formatting as F;
        use Scalar::Text;
        let mut fields = Vec::with_capacity(8);
        let position = if explicit.contains(&F(Field::LegendFont)) {
            self.legend.or(Some(Bottom))
        } else {
            self.legend
        };
        let show = legend.get_or_insert(position).is_some();
        if !matches!(
            kind,
            Kind::Pie | Kind::Doughnut | Kind::Treemap | Kind::Sunburst
        ) {
            fields.push((Key::Axis(axis::Key::AxisFont), Text(self.font)));
            if kind != Kind::Funnel {
                fields.push((
                    Key::Gridlines,
                    Text(if self.gridlines { "true" } else { "none" }),
                ));
            }
        }
        if title {
            let mut parts = self.font.split(':').skip(1);
            let color = Color::parse(parts.next().unwrap_or_default(), ColorContext::Drawing)
                .map_err(|_| invalid("invalid chart preset color", "preset"))?;
            fields.push((F(Field::TitleColor), Scalar::Color(color)));
            fields.push((F(Field::TitleFont), Text(parts.next().unwrap_or_default())));
        }
        if !kind.is_extended() {
            if !explicit.contains(&F(Field::ChartAreaFill)) {
                fields.push((F(Field::ChartFill), Text(self.background)));
            }
            fields.push((F(Field::PlotFill), Text(self.background)));
            fields.push((F(Field::ChartBorder), Text("none")));
            if show {
                fields.push((F(Field::LegendFont), Text(self.font)));
            }
        }
        fields.retain(|(key, _)| !explicit.contains(key));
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
        let kind = self.variant.map_or(Kind::Column, |v| v.kind);
        for (key, value) in preset.fields(
            kind,
            self.title.is_some(),
            &mut self.legend,
            &self.requested,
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

impl ChartEdit {
    pub(super) fn preset(&mut self, summary: &Summary, value: Option<Scalar<'_>>) -> Result<()> {
        let preset = parse(value)?;
        let kind = self
            .rebuild
            .as_ref()
            .map(super::Spec::variant)
            .or(summary.variant)
            .ok_or_else(|| admission::unsupported("preset", "this chart has no supported preset"))?
            .kind;
        if summary.extended && self.rebuild.is_none() {
            self.rebuild_format = Some(Key::Preset);
            self.rebuild(summary, "preset")?;
        }
        let title = self.title.as_ref().unwrap_or(&summary.title).is_some();
        for (key, value) in preset.fields(kind, title, &mut self.legend, &self.requested)? {
            self.format(summary, key, admission::property(key), Some(value))?;
        }
        if kind == Kind::Stock {
            return Ok(());
        }
        let mut colors = self.preset_palette(summary, preset)?;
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
        }
        let slices = matches!(kind, Kind::Pie | Kind::Doughnut);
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
            for (i, color) in colors.into_iter().take(count).enumerate() {
                self.formats
                    .push((None, "preset", SeriesFormat::SliceColor(i as u32, color)));
                for &(id, override_color) in &self.series_colors {
                    if let Some(rgb) = override_color {
                        self.formats.push((
                            Some(id),
                            "preset",
                            SeriesFormat::SliceColor(i as u32, rgb),
                        ));
                    }
                }
            }
            self.series_colors.clear();
        } else {
            for (series, color) in summary.series.iter().zip(colors) {
                if !self.series_colors.iter().any(|(i, _)| *i == series.index) {
                    self.series_colors.push((series.index, Some(color)));
                }
            }
        }
        Ok(())
    }

    // An explicit palette has already been validated by the colors setter.
    // When it was the only reason to rebuild a classic chart, apply it through
    // the same series edits as the preset. Rebuilding would lose prior styling.
    fn preset_palette(&mut self, summary: &Summary, preset: &Preset) -> Result<Vec<Argb>> {
        if !summary.extended
            && self.requested.contains(&Key::Colors)
            && let Some(spec) = &mut self.rebuild
            && let Some(source) = summary.spec()
        {
            let colors = std::mem::take(&mut spec.appearance_mut().colors);
            // Only a preset-sized palette can use individual series edits.
            // Longer explicit lists stay on the one-pass authoring path.
            if self.rebuild_format == Some(Key::Colors)
                && !self.data_replaced
                && colors.len() <= preset.palette.split(',').count()
            {
                spec.appearance_mut()
                    .colors
                    .clone_from(&source.appearance().colors);
                if spec == source {
                    self.rebuild = None;
                    self.rebuild_format = None;
                }
            }
            return Ok(colors);
        }
        preset.colors(&self.requested)
    }
}
