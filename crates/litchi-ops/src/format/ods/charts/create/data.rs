//! Bind Excel chart inputs to Calc sheet references or a chart-local table.
use super::{
    Code, Error, Frame, Kind, Ods, Result, SemanticLimits, Variant, invalid, parse_rect, shared,
    unsupported,
};
use litchi_drawingml::chart::authoring::{Grouping, Series, Spec};
use litchi_odf_common::{
    chart::{
        Class, Dimension, Labels, Position,
        authoring::{
            AxisSpec, CachedCell, CachedRow, CachedTable, CachedValue, ChartClass, DataPointSpec,
            Definition, DomainSpec, ExtensionAttribute, Extensions, GridSpec, LegendSpec,
            SeriesSpec, serialize_content,
        },
    },
    namespace,
    value::{Length, LengthUnit},
};
use litchi_ods::advanced::sheet_features::{Rect, address};
use std::collections::{BTreeMap, BTreeSet};

const LOCAL: &str = "local-table";

/// What an add says about the data of its chart.
#[derive(Default)]
pub(super) struct Source {
    pub(super) input: shared::AddProps,
    pub(super) range: Option<String>,
    /// The numbers with a series of their own.
    pub(super) numbers: BTreeSet<usize>,
    /// Series values given as a cell range, by series number.
    pub(super) references: BTreeMap<usize, String>,
    /// The key that a refusal of the first such series names.
    pub(super) refused: Option<&'static str>,
}

/// The cells of one series.
struct Bound {
    values: String,
    /// The cell of the name. A series without one carries the name itself.
    label: Option<String>,
    /// The Y cells of a bubble series, whose values are the sizes.
    y: String,
    points: u32,
}

#[inline(never)]
fn cache(spec: &Spec, n: usize, xy: bool, width: usize) -> CachedTable {
    // Calc takes the first local column for labels only, so X values need a
    // column of their own behind it.
    let lead = 1 + usize::from(xy);
    let mut table = CachedTable::new(LOCAL, (spec.series().len() * width + lead) as u32);
    table.header_columns = 1;
    let mut headers = vec![CachedCell::new(CachedValue::Empty); lead];
    for series in spec.series() {
        headers.resize(
            headers.len() + width - 1,
            CachedCell::new(CachedValue::Empty),
        );
        headers.push(CachedCell::new(CachedValue::String(series.name.clone())));
    }
    table.header_rows.push(CachedRow::new(headers));
    let numbers = if xy { spec.x_values() } else { Vec::new() };
    for i in 0..n {
        let category = match (numbers.get(i), spec.categories().get(i)) {
            (Some(&x), _) => CachedValue::Float(x),
            (None, Some(label)) => CachedValue::String(label.clone()),
            (None, None) => CachedValue::String((i + 1).to_string()),
        };
        let mut cells = vec![CachedCell::new(CachedValue::Empty); lead - 1];
        cells.push(CachedCell::new(category));
        for series in spec.series() {
            let value = series.values.get(i);
            let cell =
                CachedCell::new(value.map_or(CachedValue::Empty, |&v| CachedValue::Float(v)));
            cells.resize(cells.len() + width, cell);
        }
        table.rows.push(CachedRow::new(cells));
    }
    table
}

/// Resolve `Sheet1!A1:C5`, or a range on the chart's own sheet.
fn resolve(file: &Ods, sheet: u32, text: &str, key: &'static str) -> Result<(String, Rect)> {
    let (name, cells) = match text.trim().rsplit_once('!') {
        None => (None, text),
        Some((name, cells)) => (Some(name.trim()), cells),
    };
    let rect = parse_rect(cells).ok_or_else(|| invalid(key, "expected a worksheet A1 range"))?;
    let sheets = file.worksheets()?;
    let found = match name {
        None => sheets.get(sheet as usize),
        Some(name) => {
            let name = name
                .strip_prefix('\'')
                .and_then(|name| name.strip_suffix('\''))
                .map_or_else(|| name.to_owned(), |name| name.replace("''", "'"));
            // Sheet names do not depend on case.
            sheets.iter().find(|s| s.name == name).or_else(|| {
                let name = name.to_lowercase();
                sheets.iter().find(|s| s.name.to_lowercase() == name)
            })
        },
    };
    let found = found.ok_or_else(|| invalid(key, "the range names no worksheet"))?;
    Ok((found.name.clone(), rect))
}

/// The series of a worksheet table: names in the first row, labels in the
/// first column.
fn table(
    file: &Ods,
    sheet: u32,
    input: &mut shared::AddProps,
    text: &str,
) -> Result<(String, Rect)> {
    if input.data.is_some() || input.defines_series() {
        return Err(Error::new(
            Code::InvalidArgument,
            "a chart takes dataRange or series of its own, not both",
        )
        .with_property_wire("dataRange"));
    }
    if input.categories.is_some() {
        return Err(unsupported(
            "categories",
            "an ODF chart over dataRange takes its categories from the first column",
        ));
    }
    let (name, rect) = resolve(file, sheet, text, "dataRange")?;
    let count = rect.3 - rect.1;
    if rect.0 == rect.2 || !(1..=255).contains(&count) {
        return Err(invalid(
            "dataRange",
            "expected a range with labels and one to 255 series",
        ));
    }
    // The shared checks need the number of series, not their values.
    input.data = Some(vec![Series::new("Series", vec![0.]); count as usize]);
    Ok((name, rect))
}

/// The series that name their value cells one by one.
fn references(file: &Ods, sheet: u32, kind: Kind, source: &mut Source) -> Result<Vec<Bound>> {
    let refuse = |reason| Err(unsupported(source.refused.unwrap_or("data"), reason));
    if source.range.is_some() || source.numbers.len() != source.references.len() {
        return refuse("an ODF chart cannot mix series over cell ranges with other data");
    }
    if matches!(kind, Kind::Scatter | Kind::Bubble | Kind::Stock) {
        return refuse("series over cell ranges need a chart with categories");
    }
    if source.input.categories.is_some() {
        return Err(unsupported(
            "categories",
            "an ODF chart over cell ranges cannot hold categories of its own",
        ));
    }
    let mut bound = Vec::new();
    for (&number, text) in &source.references {
        let key = shared::dotted_key(number, shared::SeriesField::Values);
        let (name, rect) = resolve(file, sheet, text, key)?;
        if rect.0 != rect.2 && rect.1 != rect.3 {
            return Err(invalid(key, "the series range is one row or one column"));
        }
        // A range of one cell still names both ends.
        let mut values = address(&name, rect);
        if rect.0 == rect.2 && rect.1 == rect.3 {
            values = format!("{values}:{values}");
        }
        bound.push(Bound {
            values,
            label: None,
            y: String::new(),
            points: (rect.2 - rect.0).max(rect.3 - rect.1) + 1,
        });
        source
            .input
            .dotted_series(number, shared::SeriesField::Values, "0")?;
    }
    Ok(bound)
}

/// The colors of a series style.
fn paint(series: &Series, palette: Option<&str>) -> Option<String> {
    let (rgb, alpha) = match &series.color {
        Some(color) => (color.rgb().to_string(), color.alpha()),
        None => (palette?.to_owned(), None),
    };
    let mut text = format!(
        r##"<style:graphic-properties draw:fill="solid" draw:fill-color="#{rgb}" svg:stroke-color="#{rgb}""##
    );
    if let Some(alpha) = alpha {
        let percent = (u32::from(alpha) * 100 + 127) / 255;
        text.push_str(&format!(
            r#" draw:opacity="{percent}%" svg:stroke-opacity="{percent}%""#
        ));
    }
    text.push_str("/>");
    Some(text)
}

#[cold]
pub(super) fn frame(
    file: &Ods,
    sheet: u32,
    mut source: Source,
    bounds: [f64; 4],
    limits: &SemanticLimits,
) -> Result<Frame> {
    let variant = source.input.variant.unwrap_or(Variant::new(Kind::Column));
    let kind = variant.kind;
    let xy = matches!(kind, Kind::Scatter | Kind::Bubble);
    let circular = matches!(kind, Kind::Pie | Kind::Doughnut);
    let family = match kind {
        Kind::Column | Kind::Bar | Kind::Combo => "chart:bar",
        Kind::Line => "chart:line",
        Kind::Area => "chart:area",
        Kind::Pie => "chart:circle",
        Kind::Doughnut => "chart:ring",
        Kind::Scatter => "chart:scatter",
        Kind::Bubble => "chart:bubble",
        Kind::Radar => "chart:radar",
        Kind::Stock => "chart:stock",
        _ => return Err(unsupported("chartType", "ODF has no such chart type")),
    };
    let class = ChartClass::parse(family, Some(namespace::CHARTNS))?;
    let mut definition = Definition::new(class.clone());
    definition.width = Some(Length::new(bounds[2], LengthUnit::Centimeter));
    definition.height = Some(Length::new(bounds[3], LengthUnit::Centimeter));
    definition.legend = Some(LegendSpec {
        position: Position::Bottom,
        ..Default::default()
    });
    let mut series_cells = if source.references.is_empty() {
        Vec::new()
    } else {
        references(file, sheet, kind, &mut source)?
    };
    let linked = !series_cells.is_empty();
    let range = source.range;
    let bound = range
        .as_deref()
        .map(|text| table(file, sheet, &mut source.input, text))
        .transpose()?;
    let (mut spec, _, _) = source.input.into_chart().map_err(|e| {
        if range.is_some() && e.property_wire() == Some("data") {
            e.with_property_wire("dataRange")
        } else {
            e
        }
    })?;
    // Excel uses high, low, close. Calc uses low, high, close.
    // Stock charts with four series have a leading open in both.
    let count = spec.series().len();
    if kind == Kind::Stock {
        spec.series_mut().swap(count - 3, count - 2);
    }
    // Calc drops the name of a bubble series whose sizes are its Y cells, so
    // the local table holds both.
    let width = if kind == Kind::Bubble && bound.is_none() {
        2
    } else {
        1
    };
    let (name, (row, col, end, last)) = if let Some(bound) = bound {
        bound
    } else {
        let mut n = spec.series().iter().map(|s| s.values.len()).max();
        if !xy {
            n = n.max(Some(spec.categories().len()));
        }
        let n = n.unwrap_or(0);
        let lead = usize::from(xy);
        if n.saturating_mul(count * width + 1 + lead) > limits.max_expanded_targets() {
            return Err(Error::new(
                Code::LimitExceeded,
                "chart data exceeds the expanded target limit",
            ));
        }
        if !linked {
            definition.cached_table = Some(cache(&spec, n, xy, width));
        }
        let first = lead as u32;
        (
            LOCAL.to_owned(),
            (0, first, n as u32, first + (count * width) as u32),
        )
    };
    let column = |c| address(&name, (row + 1, c, end.max(row + 1), c));
    if !linked {
        for i in 0..count {
            let c = match range {
                // The local table already has Calc's order.
                Some(_) if kind == Kind::Stock && i + 3 == count => last - 1,
                Some(_) if kind == Kind::Stock && i + 2 == count => last - 2,
                _ => col + ((i + 1) * width) as u32,
            };
            series_cells.push(Bound {
                values: column(c),
                y: column(c + 1 - width as u32),
                label: Some(address(&name, (row, c, row, c))),
                points: end - row,
            });
        }
    }
    // The cells whose changes refresh the chart.
    let range = if linked {
        let cells: Vec<_> = series_cells.iter().map(|s| s.values.as_str()).collect();
        Some(cells.join(" "))
    } else {
        range.map(|_| address(&name, (row, col, end, last)))
    };
    for (key, v) in [
        ("href", if range.is_some() { ".." } else { "." }),
        ("type", "simple"),
    ] {
        definition.extensions.attributes.push(ExtensionAttribute {
            namespace_uri: Some(namespace::XLINKNS.into()),
            local_name: key.into(),
            value: v.into(),
        });
    }
    let plot = &mut definition.plot_area;
    if !linked {
        plot.cell_range_address = range.clone();
        plot.data_source_labels = Some(if xy { Labels::Row } else { Labels::Both });
    }
    let mut styles = String::new();
    let mut options = String::new();
    if kind == Kind::Bar {
        options.push_str(r#" chart:vertical="true""#);
    }
    if variant.grouping != Grouping::Standard {
        options.push_str(r#" chart:stacked="true""#);
    }
    if variant.grouping == Grouping::PercentStacked {
        options.push_str(r#" chart:percentage="true""#);
    }
    if kind == Kind::Stock && count == 4 {
        options.push_str(r#" chart:japanese-candle-stick="true""#);
    }
    if !options.is_empty() {
        plot.style_name = Some("plot".into());
        styles.push_str(&format!(r##"<style:style style:name="plot" style:family="chart"><style:chart-properties{options}/></style:style>"##));
    }
    let mut x = AxisSpec::new(Dimension::X);
    if !xy && !linked {
        x.categories_cell_range_address = Some(column(col));
    }
    x.name = Some("primary-x".into());
    if !circular {
        styles.push_str(r#"<style:style style:name="axis" style:family="chart"><style:chart-properties chart:display-label="true"/></style:style>"#);
        x.style_name = Some("axis".into());
    }
    plot.axes.push(x);
    if !circular {
        let mut y = AxisSpec::new(Dimension::Y);
        y.name = Some("primary-y".into());
        y.style_name = Some("axis".into());
        y.grids.push(GridSpec {
            class: Class::Major,
            style_name: None,
            extensions: Extensions::default(),
        });
        plot.axes.push(y);
    }
    // Without graphic properties Calc uses the same color for every
    // series. Pie slices and stock markers have their own drawing rules.
    static COLORS: [&str; 8] = [
        "004586", "ff420e", "ffd320", "579d1c", "7e0021", "83caff", "314004", "aecf00",
    ];
    let colored = !circular && kind != Kind::Stock;
    for (i, (cells, data)) in series_cells.into_iter().zip(spec.series()).enumerate() {
        let class = if kind == Kind::Combo && i > 0 {
            ChartClass::line()
        } else if kind == Kind::Doughnut {
            // Calc writes a ring chart with circle series.
            ChartClass::circle()
        } else {
            class.clone()
        };
        let mut series = SeriesSpec {
            values_cell_range_address: Some(cells.values),
            label_cell_address: cells.label,
            ..Default::default()
        };
        if let Some(paint) = paint(data, colored.then(|| COLORS[i % COLORS.len()])) {
            // Excel marks the points of these charts unless told otherwise.
            let marked = matches!(kind, Kind::Line | Kind::Scatter | Kind::Radar)
                || kind == Kind::Combo && i > 0;
            let symbol = if marked {
                r#"<style:chart-properties chart:symbol-type="automatic"/>"#
            } else {
                ""
            };
            let name = format!("s{i}");
            styles.push_str(&format!(r#"<style:style style:name="{name}" style:family="chart">{symbol}{paint}</style:style>"#));
            if circular {
                // Calc colors the slices one by one.
                series.data_points.push(DataPointSpec {
                    repeated: cells.points,
                    style_name: Some(name.clone()),
                    ..Default::default()
                });
            }
            series.style_name = Some(name);
        }
        if series.label_cell_address.is_none() {
            // Calc keeps a name that is not in a cell as a quoted string.
            series.extensions.attributes.push(ExtensionAttribute {
                namespace_uri: Some(namespace::LOEXTNS.into()),
                local_name: "label-string".into(),
                value: format!("\"{}\"", data.name.replace('"', "\"\"")),
            });
        }
        if xy {
            let domains = [
                (kind == Kind::Bubble).then(|| Some(cells.y)),
                Some(Some(column(col))),
            ];
            for cell_range_address in domains.into_iter().flatten().flatten() {
                series.domains.push(DomainSpec {
                    cell_range_address,
                    extensions: Extensions::default(),
                });
            }
        }
        series.class = Some(class);
        plot.series.push(series);
    }
    let mut xml =
        serialize_content(&definition).map_err(|_| invalid("data", "invalid chart content"))?;
    // Calc reads the plot and axis styles before the chart body.
    if !styles.is_empty() {
        let at = xml
            .find("<office:body>")
            .ok_or_else(|| invalid("data", "missing ODF chart body"))?;
        xml.insert_str(
            at,
            &format!(
                r#"<office:automatic-styles xmlns:draw="{}">{styles}</office:automatic-styles>"#,
                namespace::DRAWNS
            ),
        );
    }
    Ok(Frame {
        name: None,
        range,
        bounds,
        xml,
    })
}
