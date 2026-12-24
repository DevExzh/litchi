//! Bind Excel chart inputs to Calc sheet references or a chart-local table.
use super::{
    Code, Error, Frame, Kind, Ods, Result, SemanticLimits, Variant, invalid, shared, unsupported,
};
use litchi_drawingml::chart::authoring::{Grouping, Spec};
use litchi_odf_common::{
    chart::{
        Dimension, Labels, Position,
        authoring::{
            AxisSpec, CachedCell, CachedRow, CachedTable, CachedValue, ChartClass, Definition,
            DomainSpec, ExtensionAttribute, LegendSpec, SeriesSpec, serialize_content,
        },
    },
    namespace,
    value::{Length, LengthUnit},
};
use litchi_ods::advanced::sheet_features::address;

#[inline(never)]
fn cache(spec: &Spec, n: u32, xy: bool) -> CachedTable {
    let mut table = CachedTable::new("local-table", spec.series().len() as u32 + 1);
    // Calc reserves the first local column for labels even when the
    // X domain occupies that column and carries numeric values.
    table.header_columns = 1;
    let mut headers = vec![CachedCell::new(CachedValue::Empty)];
    for series in spec.series() {
        headers.push(CachedCell::new(CachedValue::String(series.name.clone())));
    }
    table.header_rows.push(CachedRow::new(headers));
    for i in 0..n as usize {
        let label = spec.categories().get(i);
        let category = if xy {
            CachedValue::Float(label.and_then(|s| s.parse().ok()).unwrap_or((i + 1) as f64))
        } else {
            CachedValue::String(label.cloned().unwrap_or_else(|| (i + 1).to_string()))
        };
        let mut cells = vec![CachedCell::new(category)];
        for series in spec.series() {
            cells.push(CachedCell::new(CachedValue::Float(series.values[i])));
        }
        table.rows.push(CachedRow::new(cells));
    }
    table
}

#[cold]
pub(super) fn build(
    file: &Ods,
    sheet: u32,
    key: &str,
    input: shared::AddProps,
    range: Option<&str>,
    bounds: [f64; 4],
    limits: &SemanticLimits,
) -> Result<Frame> {
    let variant = input.variant.unwrap_or(Variant::new(Kind::Column));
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
        _ => return Err(unsupported(key)),
    };
    let class = ChartClass::parse(family, Some(namespace::CHARTNS))?;
    let mut definition = Definition::new(class.clone());
    definition.width = Some(Length::new(bounds[2], LengthUnit::Centimeter));
    definition.height = Some(Length::new(bounds[3], LengthUnit::Centimeter));
    definition.legend = Some(LegendSpec {
        position: Position::Bottom,
        ..Default::default()
    });
    let mut styles = String::new();
    let (name, (row, col, end, last)) = if let Some(range) = range {
        if input.data.is_some() || !input.numbered.is_empty() || input.categories.is_some() {
            return Err(Error::new(
                Code::InvalidArgument,
                "dataRange conflicts with inline chart data",
            )
            .with_property_wire("dataRange"));
        }
        let sheets = file.worksheets()?;
        let (name, cells) = match range.trim().rsplit_once('!') {
            None => (sheets[sheet as usize].name.clone(), range),
            Some((name, cells)) => (name.trim_matches('\'').replace("''", "'"), cells),
        };
        let rect = super::parse_rect(cells)
            .ok_or_else(|| invalid("dataRange", "expected a worksheet A1 range"))?;
        if !sheets.iter().any(|s| s.name == name)
            || rect.0 == rect.2
            || rect.1 == rect.3
            || rect.3 - rect.1 > 255
        {
            return Err(invalid(
                "dataRange",
                "expected a sheet range with labels and one to 255 series",
            ));
        }
        (name, rect)
    } else {
        let (mut spec, _, _) = input.into_chart()?;
        // Excel uses high, low, close. Calc uses low, high, close.
        // Stock charts with four series have a leading open in both.
        if kind == Kind::Stock {
            let n = spec.series().len();
            spec.series_mut().swap(n - 3, n - 2);
        }
        let n = spec.series()[0].values.len();
        if spec.series().iter().any(|s| s.values.len() != n)
            || (!spec.categories().is_empty() && spec.categories().len() != n)
        {
            return Err(invalid(
                "data",
                "chart series and categories need equal lengths",
            ));
        }
        if xy
            && spec
                .categories()
                .iter()
                .any(|v| !v.parse::<f64>().is_ok_and(f64::is_finite))
        {
            return Err(invalid("categories", "expected numeric X values"));
        }
        if n.saturating_mul(spec.series().len() + 1) > limits.max_expanded_targets() {
            return Err(Error::new(
                Code::LimitExceeded,
                "chart data exceeds the expanded target limit",
            ));
        }
        definition.cached_table = Some(cache(&spec, n as u32, xy));
        (
            "local-table".into(),
            (0, 0, n as u32, spec.series().len() as u32),
        )
    };
    let count = last - col;
    if (kind == Kind::Combo && count < 2)
        || (kind == Kind::Stock && !matches!(count, 3 | 4))
        || (kind == Kind::Pie && count != 1)
    {
        return Err(unsupported(key));
    }
    let range = range.map(|_| address(&name, (row, col, end, last)));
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
    plot.cell_range_address = range.clone();
    plot.data_source_labels = Some(if xy { Labels::Row } else { Labels::Both });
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
    let values = |c| address(&name, (row + 1, c, end, c));
    let mut x = AxisSpec::new(Dimension::X);
    if !xy {
        x.categories_cell_range_address = Some(values(col));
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
        plot.axes.push(y);
    }
    // Without graphic properties Calc uses the same color for every
    // series. Pie slices and stock markers have their own drawing rules.
    static COLORS: [&str; 8] = [
        "004586", "ff420e", "ffd320", "579d1c", "7e0021", "83caff", "314004", "aecf00",
    ];
    let colored = !circular && kind != Kind::Stock;
    for i in 0..count {
        let color = i as usize % COLORS.len();
        if colored && (i as usize) < COLORS.len() {
            let rgb = COLORS[color];
            styles.push_str(&format!(r##"<style:style style:name="s{color}" style:family="chart"><style:graphic-properties draw:fill-color="#{rgb}" svg:stroke-color="#{rgb}"/></style:style>"##));
        }
        let c = if kind == Kind::Stock && range.is_some() && i == count - 3 {
            last - 1
        } else if kind == Kind::Stock && range.is_some() && i == count - 2 {
            last - 2
        } else {
            col + 1 + i
        };
        let mut series = SeriesSpec {
            style_name: colored.then(|| format!("s{color}")),
            class: Some(if kind == Kind::Combo && i > 0 {
                ChartClass::line()
            } else if kind == Kind::Doughnut {
                // Calc writes a ring chart with circle series.
                ChartClass::circle()
            } else {
                class.clone()
            }),
            values_cell_range_address: Some(values(c)),
            label_cell_address: Some(address(&name, (row, c, row, c))),
            ..Default::default()
        };
        if xy {
            if kind == Kind::Bubble {
                series.domains.push(DomainSpec {
                    cell_range_address: values(c),
                    extensions: Default::default(),
                });
            }
            series.domains.push(DomainSpec {
                cell_range_address: values(col),
                extensions: Default::default(),
            });
        }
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
    Ok(Frame { range, bounds, xml })
}
