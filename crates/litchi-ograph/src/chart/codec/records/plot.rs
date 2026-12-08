//! The Graph plot data independently of chart-window and drawing-format records.

use super::{
    cache::graph_cache,
    links::parse_link,
    parse::parse_family,
    text::{parse_short_text, parse_string},
    wire::*,
};
use crate::chart::{
    Binding, Cache, Context, Family, GroupId, Kind, Owner, Ref, Role, Series, Value, cache::Ifmt,
};
use crate::{Error, LimitKind, Result};

/// The plotted series and cache of a Microsoft Graph datasheet.
#[derive(Debug)]
pub struct Plot {
    /// Chart families in chart-group order.
    pub families: Vec<Family>,
    /// Series definitions and their typed data links.
    pub series: Vec<Series>,
    /// The datasheet cells referenced by those links.
    pub cells: Vec<Cache>,
    /// Whether each series occupies one row of the datasheet.
    pub series_in_rows: bool,
    /// Included row intervals as start and exclusive-end pairs.
    pub rows: Vec<(u16, u16)>,
    /// Included column intervals as start and exclusive-end pairs.
    pub columns: Vec<(u16, u16)>,
    /// Cached title attached to the chart.
    pub title: Option<String>,
    /// The legend position when the chart has a legend.
    pub legend: Option<u8>,
}

fn intervals(record: litchi_biff::RecordRef<'_>) -> Result<Vec<(u16, u16)>> {
    let (ranges, trailing) = record.payload().as_chunks::<4>();
    if !trailing.is_empty() {
        return invalid(record, "incomplete Graph datasheet selection interval");
    }
    let mut out = Vec::new();
    for &[a, b, c, d] in ranges {
        let start = u16::from_le_bytes([a, b]);
        let end = u16::from_le_bytes([c, d]);
        if start >= end || end > 4000 || out.last().is_some_and(|&(_, prev)| prev > start) {
            return invalid(record, "invalid Graph datasheet selection interval");
        }
        out.push((start, end));
    }
    Ok(out)
}

impl Ref<'_> {
    /// Reads the data that supplies the plotted points without requiring
    /// the surrounding sheet-window or chart-format records to be editable.
    ///
    /// # Errors
    ///
    /// Returns an error for malformed plot records, an Excel chart, or a
    /// collection exceeding the bounds retained by the chart substream.
    pub fn graph_plot(self) -> Result<Plot> {
        if self.kind() != Kind::Graph {
            return invalid_model("chart", "expected a Microsoft Graph datasheet");
        }
        let limits = self.limits();
        let mut plot = Plot {
            families: Vec::new(),
            series: Vec::new(),
            cells: Vec::new(),
            series_in_rows: false,
            rows: Vec::new(),
            columns: Vec::new(),
            title: None,
            legend: None,
        };
        let mut parents = Vec::new();
        let mut previous = None;
        let mut orientation_seen = false;
        let mut ai = 0usize;
        let mut has_group = false;
        let mut label = None;
        let mut title_link = false;
        for record in self.records()? {
            let record = record?;
            let data = record.payload();
            let kind = record.kind();
            let parent = parents.last().copied();
            match kind {
                BEGIN => {
                    check_add(parents.len(), limits.max_nesting, LimitKind::Nesting)?;
                    parents.push(previous.ok_or(Error::InvalidChart {
                        offset: record.offset(),
                        reason: "chart collection has no owner",
                    })?);
                },
                END => {
                    if parents.pop().is_none() {
                        return invalid(record, "unmatched chart collection end");
                    }
                    if parent == Some(SERIES) && (ai != Role::ALL.len() || !has_group) {
                        return invalid(record, "series data bindings are incomplete");
                    }
                    if parent == Some(TEXT) && title_link {
                        plot.title = label.take();
                    }
                },
                EXCLUDE_ROWS if parent == Some(BOF_DATASHEET) => plot.rows = intervals(record)?,
                EXCLUDE_COLUMNS if parent == Some(BOF_DATASHEET) => {
                    plot.columns = intervals(record)?
                },
                ORIENT if parent == Some(BOF_DATASHEET) => {
                    exact(record, 6)?;
                    if orientation_seen || data[0] > 1 {
                        return invalid(record, "invalid Graph datasheet orientation");
                    }
                    plot.series_in_rows = data[0] == 1;
                    orientation_seen = true;
                },
                GRAPH_NUMBER | GRAPH_BLANK | CELL_LABEL if parent == Some(BOF_DATASHEET) => {
                    add_cell(&mut plot, record, limits.max_cached_values)?;
                },
                // Graph's Label uses the BIFF2 identifier and the Graph cell header.
                other if other.get() == 0x0004 && parent == Some(BOF_DATASHEET) => {
                    add_cell(&mut plot, record, limits.max_cached_values)?;
                },
                SERIES if parent == Some(CHART_REC) => {
                    exact(record, 12)?;
                    check_add(plot.series.len(), limits.max_series, LimitKind::Series)?;
                    let mut series = Series::new(Context::graph());
                    series.category_count = count_at(data, 4, record)?;
                    series.value_count = count_at(data, 6, record)?;
                    series.bubble_count = count_at(data, 10, record)?;
                    plot.series.push(series);
                    ai = 0;
                    has_group = false;
                },
                BRAI if parent == Some(SERIES) => {
                    let link = parse_link(record, Context::graph(), limits)?;
                    if Role::ALL.get(ai) != Some(&link.role()) {
                        return invalid(record, "series bindings are out of order");
                    }
                    if let Some(series) = plot.series.last_mut() {
                        series.ai.set(Binding::new(link, None));
                    }
                    ai += 1;
                },
                SERIES_TEXT if parent == Some(SERIES) && previous == Some(BRAI) && ai == 1 => {
                    if let Some(series) = plot.series.last_mut() {
                        series
                            .ai
                            .get_mut(Role::Name)
                            .set_text(parse_short_text(record)?)?;
                    }
                },
                SER_TO_CRT if parent == Some(SERIES) => {
                    if has_group {
                        return invalid(record, "series has more than one chart group");
                    }
                    has_group = true;
                    exact(record, 2)?;
                    let group = u8::try_from(u16_at(data, 0, record)?)
                        .ok()
                        .and_then(GroupId::new)
                        .ok_or(Error::InvalidChart {
                            offset: record.offset(),
                            reason: "invalid series chart group",
                        })?;
                    if let Some(series) = plot.series.last_mut() {
                        series.owner = Owner::Group(group);
                    }
                },
                SER_PARENT if parent == Some(SERIES) => {
                    return invalid(record, "auxiliary series has no independent plot");
                },
                BAR | LINE | PIE | AREA | SCATTER | RADAR | RADAR_AREA | SURFACE | BOP_POP
                    if parent == Some(CHART_FORMAT) =>
                {
                    check_add(plot.families.len(), limits.max_groups, LimitKind::Groups)?;
                    plot.families.push(parse_family(record)?);
                },
                LEGEND => {
                    exact(record, 20)?;
                    plot.legend = Some(data[16]);
                },
                TEXT => {
                    label = None;
                    title_link = false;
                },
                SERIES_TEXT if parent == Some(TEXT) => label = Some(parse_short_text(record)?),
                OBJECT_LINK if parent == Some(TEXT) => title_link = u16_at(data, 0, record)? == 1,
                _ => {},
            }
            previous = Some(kind);
        }
        if !parents.is_empty()
            || !orientation_seen
            || plot.families.is_empty()
            || plot.series.is_empty()
        {
            return invalid_model("chart", "incomplete Microsoft Graph plot");
        }
        Ok(plot)
    }
}

fn add_cell(plot: &mut Plot, record: litchi_biff::RecordRef<'_>, maximum: usize) -> Result<()> {
    check_add(plot.cells.len(), maximum, LimitKind::CachedValues)?;
    let data = record.payload();
    let format = Ifmt::new(u16_at(data, 5, record)?);
    let value = match record.kind() {
        GRAPH_NUMBER => {
            exact(record, 15)?;
            Value::Number(f64_at(data, 7, record)?)
        },
        GRAPH_BLANK => {
            exact(record, 7)?;
            Value::Blank
        },
        _ => Value::Text(parse_string(&data[7..], record)?),
    };
    plot.cells.push(graph_cache(data, format, value, record)?);
    Ok(())
}
