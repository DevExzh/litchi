//! Family-specific format admission shared by chart creation and edits.
use super::{
    ChartTable, Code, Error, FORMAT_PROPS, FormatKey, Kind, Result, ScatterStyle, Spec, axis,
    formatting, invalid,
};
use crate::Props;
use litchi_drawingml::chart::edit::{AxisChange, formatting::Color};
use litchi_drawingml::text::TextSize;

pub(super) fn unsupported(property: &'static str, message: &'static str) -> Error {
    Error::new(Code::UnsupportedProperty, message).with_property_wire(property)
}

/// ChartEx writes a series palette as individual fills. Compare that form
/// with the parsed series after applying any explicit series overrides.
pub(super) fn resolve_palette(spec: &mut Spec) {
    let colors = &spec.appearance().colors;
    if !colors.is_empty() && colors.len() <= spec.series().len() {
        let colors = std::mem::take(&mut spec.appearance_mut().colors);
        for (series, color) in spec.series_mut().iter_mut().zip(colors) {
            series.color.get_or_insert(color);
        }
    }
}

pub(super) fn cannot_rebuild(key: &'static str) -> Error {
    unsupported(key, "the chart contains content this edit cannot preserve")
}

impl FormatKey {
    fn is_axis(self) -> bool {
        use FormatKey as F;
        matches!(
            self,
            F::Axis(_) | F::AxisMin | F::AxisMax | F::MajorUnit | F::Gridlines | F::MinorGridlines
        )
    }
}

impl super::ChartEdit {
    /// A request that cannot be spliced must name its own key on warning retries.
    pub(super) fn rebuild_key(&self, original: &Spec) -> Option<&'static str> {
        if let Some(&key) = self
            .requested
            .iter()
            .find(|k| !k.is_axis() && !matches!(k, FormatKey::Formatting(_)))
        {
            return Some(property(key));
        }
        if self
            .rebuild
            .as_ref()
            .is_some_and(|s| s.variant() != original.variant())
        {
            Some("chartType")
        } else if self.categories.is_some() {
            Some("categories")
        } else if self.data_replaced {
            Some("data")
        } else {
            self.changed_series_key(original)
        }
    }

    // A retry must remove exactly the property that would rebuild the
    // chart. An equal assignment on another series is still supported.
    fn changed_series_key(&self, original: &Spec) -> Option<&'static str> {
        use super::{NUMBERED_SERIES, SeriesField, dotted_key};
        let key = |index: u32, field: SeriesField, name: &'static str| match self.numbered_inputs {
            None => name,
            Some(mask) if !matches!(field, SeriesField::Color) && mask & (1 << index) != 0 => {
                NUMBERED_SERIES[index as usize]
            },
            Some(_) => dotted_key(index as usize + 1, field),
        };
        let series = original.series();
        for (i, name) in &self.series_names {
            if series
                .get(*i as usize)
                .is_none_or(|s| s.name != name.as_deref().unwrap_or_default())
            {
                return Some(key(*i, SeriesField::Name, "name"));
            }
        }
        for (i, values) in &self.series_values {
            if series.get(*i as usize).is_none_or(|s| s.values != *values) {
                return Some(key(*i, SeriesField::Values, "values"));
            }
        }
        for (i, color) in &self.series_colors {
            if series.get(*i as usize).is_none_or(|s| s.color != *color) {
                return Some(key(*i, SeriesField::Color, "color"));
            }
        }
        None
    }
}

#[cfg(any(feature = "docx", feature = "pptx"))]
pub(crate) fn unsupported_categories() -> Error {
    unsupported(
        "categories",
        "the chart's embedded workbook cannot follow this category change",
    )
}

impl<S: Copy, const N: usize, const A: usize> ChartTable<S, N, A> {
    /// Workbook and DOCX chart sets take the last assignment to each key.
    /// Resolve repeats before checking chart types or marker conflicts.
    #[cfg(any(feature = "docx", feature = "xlsx", feature = "xlsb"))]
    pub(crate) fn last_values<'p>(&self, props: &'p Props<'_>) -> Option<Props<'p>> {
        if props.len() < 2 {
            return None;
        }
        let mut seen = super::Assigned::default();
        let mut skipped = Vec::new();
        for (pos, (key, _)) in props.as_slice().iter().enumerate().rev() {
            if let Some((index, entry)) = self.lookup(key.as_str())
                && !matches!(entry.spec.name, "preset" | "referenceline" | "colorrule")
                && !self
                    .format_key(index)
                    .is_some_and(|k| k.is_layout() || matches!(k, FormatKey::Detail(_)))
                && !seen.insert(index)
            {
                skipped.push(pos);
            }
        }
        if skipped.is_empty() {
            return None;
        }
        let mut kept = Props::with_capacity(props.len() - skipped.len());
        for (pos, (key, value)) in props.iter().enumerate() {
            if skipped.last() == Some(&pos) {
                skipped.pop();
            } else {
                kept.push(key.reborrow(), value.reborrow());
            }
        }
        Some(kept)
    }

    #[cfg(any(feature = "docx", feature = "xlsx", feature = "xlsb"))]
    pub(crate) fn check_extended_duplicates(&self, props: &Props<'_>, paints: bool) -> Result<()> {
        use formatting::Field as T;
        let mut seen = super::Assigned::default();
        for (key, _) in props.iter() {
            let Some((i, entry)) = self.lookup(key.as_str()) else {
                continue;
            };
            if seen.insert(i) {
                continue;
            }
            let format = self.format_key(i);
            let area = matches!(
                format,
                Some(FormatKey::Formatting(
                    T::ChartFill | T::ChartAreaFill | T::PlotFill | T::ChartBorder | T::PlotBorder
                ))
            );
            if (paints && area)
                || format.is_some_and(FormatKey::is_axis)
                || matches!(
                    entry.spec.name,
                    "axisTitle" | "catTitle" | "title" | "legend"
                )
            {
                return Err(super::Assigned::duplicate(entry.spec.name, key.as_str()));
            }
        }
        Ok(())
    }

    /// Delayed validation works with canonical names. Warning retries must see
    /// the original key, including aliases such as series.shadow.
    #[cold]
    pub(crate) fn named(&self, error: Error, props: &Props<'_>) -> Error {
        let Some(name) = error.property_wire() else {
            return error;
        };
        for (key, _) in props.iter() {
            if self
                .lookup(key.as_str())
                .is_some_and(|(_, entry)| entry.spec.name == name)
            {
                return error.with_property_wire(key.as_str());
            }
        }
        error
    }
}

impl super::Assigned {
    pub(crate) fn assign(&mut self, index: usize, name: &'static str, wire: &str) -> Result<()> {
        if self.insert(index) {
            return Ok(());
        }
        Err(Self::duplicate(name, wire))
    }

    pub(crate) fn duplicate(name: &str, wire: &str) -> Error {
        if super::format_index(name).is_some() {
            super::defaults::Notices::duplicate();
        }
        Error::new(
            Code::InvalidArgument,
            "the chart property was assigned more than once",
        )
        .with_property_wire(wire)
    }
}

pub(super) fn property(key: FormatKey) -> &'static str {
    FORMAT_PROPS
        .iter()
        .find(|(k, _)| *k == key)
        .expect("registered format key")
        .1
        .name
}

pub(super) fn axis_title(spec: Spec, category: bool, title: Option<String>) -> Result<Spec> {
    let kind = spec.variant().kind;
    let name = if category { "catTitle" } else { "axisTitle" };
    if matches!(
        kind,
        Kind::Pie | Kind::Doughnut | Kind::Treemap | Kind::Sunburst
    ) || !category && kind == Kind::Funnel
    {
        return Err(unsupported(name, "the chart has no such axis"));
    }
    let Some(title) = title else {
        if !kind.is_extended() {
            return Err(unsupported(
                name,
                "a rebuilt chart cannot clear an axis title",
            ));
        }
        return Ok(if category {
            spec.without_category_axis_title()
        } else {
            spec.without_value_axis_title()
        });
    };
    Ok(if category {
        spec.with_category_axis_title(title)
    } else {
        spec.with_value_axis_title(title)
    })
}

/// Check the final combination, independent of the order of chartType,
/// scatterStyle, series and the keys they affect.
pub(super) fn check(spec: &Spec, keys: &[FormatKey]) -> Result<()> {
    use FormatKey as F;
    use Kind as K;
    use formatting::Field;
    let variant = spec.variant();
    let kind = variant.kind;
    let axes = !matches!(kind, K::Pie | K::Doughnut | K::Treemap | K::Sunburst);
    let numeric = axes && kind != K::Funnel;
    let mut chart_fill = false;
    if kind.is_extended() {
        super::extended::check_visibility(keys)?;
    }
    for &key in keys {
        let extended = kind.is_extended();
        let applies = match key {
            F::Formatting(Field::ChartFill | Field::ChartAreaFill) if extended => {
                if chart_fill {
                    return Err(super::Assigned::duplicate("chartFill", property(key)));
                }
                chart_fill = true;
                true
            },
            F::Formatting(Field::PlotFill | Field::ChartBorder | Field::PlotBorder) if extended => {
                true
            },
            F::Formatting(field) if extended => {
                if !matches!(
                    field,
                    Field::TitleBold | Field::TitleColor | Field::TitleSize | Field::TitleFont
                ) {
                    return Err(super::plot::unsupported(
                        field,
                        &super::variant_name(variant),
                    ));
                }
                if spec.extended_settings().is_some_and(|s| s.linked_title) {
                    return Err(unsupported(
                        property(key),
                        "formatting a linked title would replace the cell reference",
                    ));
                }
                if spec.title().is_none_or(str::is_empty) {
                    return Err(unsupported(
                        property(key),
                        "formatting requires a chart title",
                    ));
                }
                true
            },
            F::Detail(i) => super::points::supports(spec, i)?,
            F::Axis(axis::Key::AxisFont) => axes,
            F::Axis(axis::Key::AxisVisible | axis::Key::CatAxisVisible) if extended => axes,
            F::Axis(axis::Key::ValAxisVisible | axis::Key::MinorUnit) if extended => numeric,
            F::Axis(axis::Key::AxisNumFmt) | F::AxisMin | F::AxisMax | F::MajorUnit => numeric,
            F::Gridlines => numeric || spec.appearance().hide_gridlines,
            F::MinorGridlines => numeric || spec.appearance().minor_gridlines.is_none(),
            F::Axis(_) => axes && !kind.is_extended(),
            F::Series(i) => {
                let compatible = |k| match i {
                    0 | 1 => matches!(k, K::Line | K::Radar | K::Scatter),
                    3 => matches!(k, K::Column | K::Bar | K::Bubble),
                    4 | 5 => {
                        !variant.three_d
                            && matches!(
                                k,
                                K::Line | K::Scatter | K::Area | K::Column | K::Bar | K::Bubble
                            )
                    },
                    8 => {
                        k != K::Scatter
                            || spec.appearance().scatter_style != Some(ScatterStyle::Marker)
                    },
                    _ => true,
                };
                !kind.is_extended()
                    && if kind == K::Combo {
                        (0..spec.series().len()).any(|i| compatible(spec.series_kind(i)))
                    } else {
                        compatible(kind)
                    }
            },
            F::AutoTitleDeleted if extended => {
                spec.appearance().auto_title_deleted == Some(spec.title().is_none())
            },
            F::VaryColors => !extended || spec.appearance().vary_colors == Some(false),
            F::View3d => !extended,
            F::GapWidth => matches!(kind, K::Column | K::Bar | K::Combo) || extended && axes,
            F::Overlap => !variant.three_d && matches!(kind, K::Column | K::Bar | K::Combo),
            F::HoleSize => kind == K::Doughnut,
            F::FirstSliceAngle => !variant.three_d && matches!(kind, K::Pie | K::Doughnut),
            F::Explosion => matches!(kind, K::Pie | K::Doughnut),
            F::RadarStyle => kind == K::Radar,
            F::IncreaseColor | F::DecreaseColor | F::TotalColor => kind == K::Waterfall,
            F::BinSize | F::BinCount | F::OverflowBin | F::UnderflowBin | F::IntervalClosed => {
                kind == K::Histogram || (kind == K::Pareto && spec.categories().is_empty())
            },
            F::QuartileMethod => kind == K::BoxWhisker,
            F::ParentLabelLayout => kind == K::Treemap,
            F::Smooth => {
                kind != K::Line || !variant.three_d || spec.appearance().smooth != Some(true)
            },
            F::ShowMarkers => {
                matches!(kind, K::Line | K::Scatter | K::Radar | K::Combo)
                    || spec.appearance().marker == Some(super::MarkerStyle::None)
            },
            F::ColorRule => {
                matches!(kind, K::Column | K::Bar)
                    || kind == K::Combo
                        && (0..spec.series().len())
                            .any(|i| matches!(spec.series_kind(i), K::Column | K::Bar))
            },
            F::ComboTypes | F::ComboSplit => kind == K::Combo,
            _ => true,
        };
        if !applies {
            return Err(unsupported(
                property(key),
                "this chart cannot store that property",
            ));
        }
    }
    Ok(())
}

pub(super) fn validate(spec: &Spec, keys: &[FormatKey]) -> Result<()> {
    use FormatKey as F;
    let Err(error) = spec.validate() else {
        return check(spec, keys);
    };
    // The authoring API can reject entire classes of options before it
    // validates their ranges. Recover the particular assignment in those cases.
    if spec.variant().kind.is_extended()
        && keys
            .iter()
            .any(|k| matches!(k, F::Series(_) | F::Detail(_)))
        || spec.variant().kind != Kind::Combo
            && keys
                .iter()
                .any(|k| matches!(k, F::ComboTypes | F::ComboSplit))
    {
        check(spec, keys)?;
    }
    Err(invalid_spec(error, keys))
}

pub(super) fn invalid_spec(error: litchi_drawingml::Error, keys: &[FormatKey]) -> Error {
    use FormatKey as F;
    let message = error.to_string();
    if message.contains("data-label position") {
        let name = if keys.contains(&F::LabelPos) {
            "labelPos"
        } else if keys.contains(&F::DataLabels) {
            "dataLabels"
        } else {
            "chartType"
        };
        return Error::new(Code::UnsupportedProperty, message).with_property_wire(name);
    }
    if message.contains("secondary axis") {
        return Error::new(Code::UnsupportedProperty, message).with_property_wire("secondaryAxis");
    }
    static GROUPS: &[(&str, &[F])] = &[
        (
            "format value",
            &[
                F::GapWidth,
                F::Overlap,
                F::HoleSize,
                F::FirstSliceAngle,
                F::Explosion,
            ],
        ),
        (
            "marker, line width or 3D view",
            &[F::Marker, F::MarkerSize, F::LineWidth, F::View3d],
        ),
        ("axis", &[F::AxisMin, F::AxisMax, F::MajorUnit]),
        (
            "bin",
            &[F::BinCount, F::BinSize, F::OverflowBin, F::UnderflowBin],
        ),
        ("combo", &[F::ComboTypes, F::ComboSplit]),
        ("color", &[F::Colors]),
    ];
    let name = GROUPS
        .iter()
        .find(|(needle, _)| message.contains(needle))
        .and_then(|(_, group)| keys.iter().find(|key| group.contains(key)))
        .copied()
        .map(property);
    Error::new(Code::InvalidValue, message).with_property_wire(name.unwrap_or("data"))
}

/// Consume the ChartEx options here so no classic editor sees a cx part.
pub(super) fn extended(
    spec: &mut Spec,
    axes: &mut axis::Changes,
    formatting: &mut Option<Box<formatting::Changes>>,
) -> Result<()> {
    if !spec.variant().kind.is_extended() {
        return Ok(());
    }
    if let Some(change) = formatting.take() {
        super::extended::merge(spec, change.format);
    }
    for (id, change) in axes.drain(..) {
        apply_axis(spec, id, change)?;
    }
    Ok(())
}

fn apply_axis(spec: &mut Spec, id: u32, change: AxisChange) -> Result<()> {
    match change {
        AxisChange::Visible(show) => {
            let value = id != 0 && id != super::CATEGORY_AXIS_ID;
            if !value || spec.variant().kind != Kind::Funnel {
                spec.extended_settings_mut().hidden[usize::from(value)] = !show;
            }
        },
        AxisChange::MinorUnit(unit) => spec
            .extended_settings_mut()
            .set_minor_unit(unit)
            .map_err(|_| invalid("invalid minor interval", "minorUnit"))?,
        AxisChange::MajorUnit(unit) => spec.appearance_mut().major_unit = Some(unit),
        AxisChange::MajorGridlines(show) => spec.appearance_mut().hide_gridlines = !show,
        AxisChange::MinorGridlines(show) => {
            if show {
                spec.appearance_mut().minor_gridlines.get_or_insert(None);
            } else {
                spec.appearance_mut().minor_gridlines = None;
            }
        },
        AxisChange::Font(size, color, name) => {
            let font = &mut spec.extended_text_mut().axis;
            if let Some(size) = size {
                font.size = Some(
                    TextSize::new(size)
                        .map_err(|_| invalid("invalid axis font size", "axisFont"))?,
                );
            }
            if let Some(c) = color {
                font.color = Some(Color::Rgb(c));
            }
            if name.is_some() {
                font.name = name;
            }
        },
        AxisChange::Format(code) => {
            let settings = spec.extended_settings_mut();
            settings.linked_number_format = false;
            settings.text.number_format = Some(code);
        },
        _ => {
            return Err(unsupported(
                "chartType",
                "the new chart cannot store these axis changes",
            ));
        },
    }
    Ok(())
}

pub(super) fn axis_error(error: Error, property: &'static str) -> Error {
    if error.code() == Code::UnsupportedCapability {
        error
            .caused_by_argument(Code::UnsupportedProperty)
            .with_property_wire(property)
    } else {
        error
    }
}
