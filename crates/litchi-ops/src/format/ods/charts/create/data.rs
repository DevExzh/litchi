//! Bind Excel chart inputs to Calc sheet references or a chart-local table.
use super::{
    Code, Error, Frame, Kind, Ods, Result, SemanticLimits, Variant, invalid, parse_rect, shared,
    unsupported,
};
use litchi_core::xml::{AttributeEscapes, is_xml_text};
use litchi_drawingml::chart::authoring::{Grouping, Series, Spec};
use litchi_ods::advanced::sheet_features::{Rect, address};

const LOCAL: &str = "local-table";
/// The highest number of a numbered series.
const SERIES: usize = shared::NUMBERED_SERIES.len();

/// The root of a chart document with the prefixes its parts and later title
/// edits use.
const HEAD: &str = r#"<?xml version="1.0" encoding="UTF-8"?><office:document-content office:version="1.2" xmlns:xlink="http://www.w3.org/1999/xlink" xmlns:chart="urn:oasis:names:tc:opendocument:xmlns:chart:1.0" xmlns:draw="urn:oasis:names:tc:opendocument:xmlns:drawing:1.0" xmlns:fo="urn:oasis:names:tc:opendocument:xmlns:xsl-fo-compatible:1.0" xmlns:loext="urn:org:documentfoundation:names:experimental:office:xmlns:loext:1.0" xmlns:office="urn:oasis:names:tc:opendocument:xmlns:office:1.0" xmlns:style="urn:oasis:names:tc:opendocument:xmlns:style:1.0" xmlns:svg="urn:oasis:names:tc:opendocument:xmlns:svg-compatible:1.0" xmlns:table="urn:oasis:names:tc:opendocument:xmlns:table:1.0" xmlns:text="urn:oasis:names:tc:opendocument:xmlns:text:1.0"><office:automatic-styles>"#;

/// Append markup with an escaped value in place of each `^`.
#[inline(never)]
fn put(out: &mut String, markup: &str, values: &[&str]) {
    let mut values = values.iter();
    for (i, part) in markup.split('^').enumerate() {
        if i > 0 {
            let value = values.next().copied().unwrap_or_default();
            AttributeEscapes::WITH_GREATER_THAN
                .decimal()
                .write_string(out, value);
        }
        out.push_str(part);
    }
}

/// What an add says about the data of its chart.
#[derive(Default)]
pub(super) struct Source {
    pub(super) input: shared::AddProps,
    pub(super) range: Option<String>,
    /// Whether each number has a series of its own.
    pub(super) numbers: [bool; SERIES],
    /// Series values given as a cell range, by series number less one.
    pub(super) references: [Option<String>; SERIES],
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

/// Append one cell of the local table.
#[inline(never)]
fn cell(out: &mut String, value: Option<f64>) {
    match value {
        Some(value) => put(
            out,
            r#"<table:table-cell office:value-type="float" office:value="^"/>"#,
            &[&value.to_string()],
        ),
        None => out.push_str("<table:table-cell/>"),
    }
}

#[inline(never)]
fn label(out: &mut String, text: &str) {
    put(
        out,
        r#"<table:table-cell office:value-type="string"><text:p>^</text:p></table:table-cell>"#,
        &[text],
    );
}

/// The table inside the chart. Calc takes its first column for labels only,
/// so X values need a column of their own behind it.
#[inline(never)]
fn cache(out: &mut String, spec: &Spec, n: usize, xy: bool, width: usize) {
    let columns = spec.series().len() * width + usize::from(xy);
    put(
        out,
        r#"<table:table table:name="local-table"><table:table-header-columns><table:table-column/></table:table-header-columns><table:table-columns><table:table-column table:number-columns-repeated="^"/></table:table-columns><table:table-header-rows><table:table-row>"#,
        &[&columns.to_string()],
    );
    for _ in 0..=usize::from(xy) {
        cell(out, None);
    }
    for series in spec.series() {
        for _ in 1..width {
            cell(out, None);
        }
        label(out, &series.name);
    }
    out.push_str("</table:table-row></table:table-header-rows><table:table-rows>");
    let numbers = if xy { spec.x_values() } else { Vec::new() };
    for i in 0..n {
        out.push_str("<table:table-row>");
        if xy {
            cell(out, None);
            cell(out, numbers.get(i).copied());
        } else {
            match spec.categories().get(i) {
                Some(text) => label(out, text),
                None => label(out, &(i + 1).to_string()),
            }
        }
        for series in spec.series() {
            for _ in 0..width {
                cell(out, series.values.get(i).copied());
            }
        }
        out.push_str("</table:table-row>");
    }
    out.push_str("</table:table-rows></table:table>");
}

/// The cells of one column below the row of names.
#[inline(never)]
fn cells_of(sheet: &str, row: u32, end: u32, column: u32) -> String {
    address(sheet, (row + 1, column, end.max(row + 1), column))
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
    input.data = Some(
        (0..count)
            .map(|_| Series::new("Series", vec![0.]))
            .collect(),
    );
    Ok((name, rect))
}

/// The series that name their value cells one by one.
fn references(file: &Ods, sheet: u32, kind: Kind, source: &mut Source) -> Result<Vec<Bound>> {
    let refuse = |reason| Err(unsupported(source.refused.unwrap_or("data"), reason));
    if source.range.is_some()
        || source
            .numbers
            .iter()
            .zip(&source.references)
            .any(|(used, reference)| *used != reference.is_some())
    {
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
    for (index, text) in source.references.iter().enumerate() {
        let Some(text) = text else { continue };
        let number = index + 1;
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

/// Append the style of a series, if it has colors.
#[inline(never)]
fn paint(
    styles: &mut String,
    name: &str,
    series: &Series,
    palette: Option<&str>,
    marked: bool,
) -> bool {
    let (rgb, alpha) = match (&series.color, palette) {
        (Some(color), _) => (color.rgb().to_string(), color.alpha()),
        (None, Some(rgb)) => (rgb.to_owned(), None),
        (None, None) => return false,
    };
    let symbol = if marked {
        r#"<style:chart-properties chart:symbol-type="automatic"/>"#
    } else {
        ""
    };
    let opacity = alpha.map_or_else(String::new, |alpha| {
        let percent = (u32::from(alpha) * 100 + 127) / 255;
        format!(r#" draw:opacity="{percent}%" svg:stroke-opacity="{percent}%""#)
    });
    styles.push_str(&format!(
        r##"<style:style style:name="{name}" style:family="chart">{symbol}<style:graphic-properties draw:fill="solid" draw:fill-color="#{rgb}" svg:stroke-color="#{rgb}"{opacity}/></style:style>"##
    ));
    true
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
    let mut series_cells = if source.refused.is_none() {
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
    let mut points = 0;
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
        points = n;
        let first = lead as u32;
        (
            LOCAL.to_owned(),
            (0, first, n as u32, first + (count * width) as u32),
        )
    };
    let column = |c| cells_of(&name, row, end, c);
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
    let mut styles = String::from(HEAD);
    let mut body = String::new();
    put(
        &mut body,
        r#"</office:automatic-styles><office:body><office:chart><chart:chart chart:class="^" svg:width="^cm" svg:height="^cm" xlink:href="^" xlink:type="simple"><chart:legend chart:legend-position="bottom"/><chart:plot-area"#,
        &[
            family,
            &bounds[2].to_string(),
            &bounds[3].to_string(),
            if range.is_some() { ".." } else { "." },
        ],
    );
    if !linked {
        if let Some(range) = &range {
            put(&mut body, r#" table:cell-range-address="^""#, &[range]);
        }
        body.push_str(if xy {
            r#" chart:data-source-has-labels="row""#
        } else {
            r#" chart:data-source-has-labels="both""#
        });
    }
    let options = [
        (kind == Kind::Bar, r#" chart:vertical="true""#),
        (
            variant.grouping != Grouping::Standard,
            r#" chart:stacked="true""#,
        ),
        (
            variant.grouping == Grouping::PercentStacked,
            r#" chart:percentage="true""#,
        ),
        (
            kind == Kind::Stock && count == 4,
            r#" chart:japanese-candle-stick="true""#,
        ),
    ];
    if options.iter().any(|(used, _)| *used) {
        body.push_str(r#" chart:style-name="plot""#);
        styles.push_str(
            r#"<style:style style:name="plot" style:family="chart"><style:chart-properties"#,
        );
        for (_, option) in options.iter().filter(|(used, _)| *used) {
            styles.push_str(option);
        }
        styles.push_str("/></style:style>");
    }
    body.push_str(r#"><chart:axis chart:dimension="x" chart:name="primary-x""#);
    if !circular {
        styles.push_str(r#"<style:style style:name="axis" style:family="chart"><style:chart-properties chart:display-label="true"/></style:style>"#);
        body.push_str(r#" chart:style-name="axis""#);
    }
    body.push('>');
    if !xy && !linked {
        put(
            &mut body,
            r#"<chart:categories table:cell-range-address="^"/>"#,
            &[&column(col)],
        );
    }
    body.push_str("</chart:axis>");
    body.push_str(if circular {
        // Excel shows no pie without this axis, and neither program draws it.
        r#"<chart:axis chart:dimension="y" chart:name="primary-y"/>"#
    } else {
        r#"<chart:axis chart:dimension="y" chart:name="primary-y" chart:style-name="axis"><chart:grid chart:class="major"/></chart:axis>"#
    });
    // Without graphic properties Calc uses the same color for every
    // series. Pie slices and stock markers have their own drawing rules.
    static COLORS: [&str; 8] = [
        "004586", "ff420e", "ffd320", "579d1c", "7e0021", "83caff", "314004", "aecf00",
    ];
    let colored = !circular && kind != Kind::Stock;
    // Excel reverses ordinary and percent-stacked area series. Keep the cell
    // ranges, labels and colors together, and leave the cache in column order.
    let pairs = count.min(series_cells.len());
    for position in 0..pairs {
        let i = if kind == Kind::Area && variant.grouping != Grouping::Stacked {
            pairs - 1 - position
        } else {
            position
        };
        let (cells, data) = (&series_cells[i], &spec.series()[i]);
        let line = kind == Kind::Combo && i > 0;
        let class = if line {
            "chart:line"
        } else if kind == Kind::Doughnut {
            // Calc writes a ring chart with circle series.
            "chart:circle"
        } else {
            family
        };
        put(
            &mut body,
            r#"<chart:series chart:class="^" chart:values-cell-range-address="^""#,
            &[class, &cells.values],
        );
        if let Some(label) = &cells.label {
            put(&mut body, r#" chart:label-cell-address="^""#, &[label]);
        } else {
            // Calc keeps a name that is not in a cell as a quoted string.
            let name = data.name.replace('"', "\"\"");
            put(
                &mut body,
                r#" loext:label-string="&quot;^&quot;""#,
                &[&name],
            );
        }
        // Excel marks the points of these charts unless told otherwise.
        let marked = line || matches!(kind, Kind::Line | Kind::Scatter | Kind::Radar);
        let palette = colored.then(|| COLORS[i % COLORS.len()]);
        let name = format!("s{i}");
        let painted = paint(&mut styles, &name, data, palette, marked);
        if painted {
            put(&mut body, r#" chart:style-name="^""#, &[&name]);
        }
        body.push('>');
        if xy {
            let domains = [
                (kind == Kind::Bubble).then_some(&cells.y),
                Some(&column(col)),
            ];
            for address in domains.into_iter().flatten() {
                put(
                    &mut body,
                    r#"<chart:domain table:cell-range-address="^"/>"#,
                    &[address],
                );
            }
        }
        if painted && circular {
            // Calc colors the slices one by one.
            put(
                &mut body,
                r#"<chart:data-point chart:repeated="^" chart:style-name="^"/>"#,
                &[&cells.points.to_string(), &name],
            );
        }
        body.push_str("</chart:series>");
    }
    body.push_str("</chart:plot-area>");
    if range.is_none() {
        cache(&mut body, &spec, points, xy, width);
    }
    body.push_str("</chart:chart></office:chart></office:body></office:document-content>");
    styles.push_str(&body);
    if !is_xml_text(&styles) {
        return Err(invalid("data", "invalid chart content"));
    }
    Ok(Frame {
        name: None,
        range,
        bounds,
        xml: styles,
    })
}
