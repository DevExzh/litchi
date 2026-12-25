//! Worksheet summaries and chart children in workbook order.

use super::{
    Data, Feature, Kind, PropSpec, Result, SheetHandle, Value, ValueType, Xls, int, owned,
};
use litchi_xls::chart::{self, AxisKind, GroupKind};

macro_rules! props {
    ($($name:literal => $ty:ident),+ $(,)?) => { &[$(PropSpec::new($name, ValueType::$ty)),+] };
}
pub(in super::super) const MERGE: &[PropSpec] = props!("ref"=>Text);
pub(in super::super) const TABLE: &[PropSpec] = props!("name"=>Text, "displayName"=>Text, "ref"=>Text, "style"=>Text,
    "bandedRows"=>Bool,"bandedCols"=>Bool,"firstCol"=>Bool,"lastCol"=>Bool,"headerRow"=>Bool,"totalRow"=>Bool,"columns"=>Text);
pub(in super::super) const PIVOT: &[PropSpec] = props!("name"=>Text, "ref"=>Text, "cacheIndex"=>Int, "fieldCount"=>Int,
    "cacheRecordCount"=>Int,"cacheSaved"=>Bool,"cacheFields"=>List,"sourceSheet"=>Text,"sourceRange"=>Text,"sourceName"=>Text);

#[derive(Clone)]
pub(crate) struct Summary {
    pub(in super::super) chart_location: Option<(chart::Location, Option<(AxisKind, usize)>)>,
    pub(super) text: Option<String>,
    pub(super) values: Vec<Option<Value<'static>>>,
    pub(super) parent: Option<u32>,
    pub(in super::super) children: Vec<Feature>,
}

fn feature(
    kind: Kind,
    index: usize,
    text: Option<String>,
    values: Vec<Option<Value<'static>>>,
    parent: Option<u32>,
    children: Vec<Feature>,
) -> Feature {
    Feature {
        kind,
        index: index as u32,
        data: Data::Summary(Box::new(Summary {
            chart_location: None,
            text,
            values,
            parent,
            children,
        })),
    }
}

fn area(r1: u16, c1: u16, r2: u16, c2: u16) -> String {
    crate::format::workbook::Label::range((c1.into(), r1.into()), (c2.into(), r2.into()))
        .as_str()
        .to_string()
}

pub(super) fn list(file: &Xls, handle: &SheetHandle<'_>, kind: Kind) -> Result<Vec<Feature>> {
    if kind == Kind::Chart {
        return Ok(file
            .owner()
            .sheet_chart_sources(handle.position())?
            .enumerate()
            .map(|(i, (entry, details))| chart(file, i, entry, details))
            .collect());
    }
    if !handle.is_grid() {
        return Ok(Vec::new());
    }
    let sheet = handle.eager_worksheet()?;
    Ok(match kind {
        Kind::MergeCell => sheet
            .merged_cells()
            .iter()
            .enumerate()
            .map(|(index, r)| {
                let address = area(r.first_row, r.first_col, r.last_row, r.last_col);
                feature(
                    kind,
                    index,
                    Some(address.clone()),
                    vec![Some(owned(address))],
                    None,
                    vec![],
                )
            })
            .collect(),
        Kind::Table => sheet
            .list_objects()
            .iter()
            .enumerate()
            .map(|(index, table)| {
                let r = table.range();
                let s = table.style();
                feature(
                    kind,
                    index,
                    Some(table.name().into()),
                    vec![
                        Some(owned(table.name().into())),
                        Some(owned(table.name().into())),
                        Some(owned(area(
                            r.first_row(),
                            r.first_column(),
                            r.last_row(),
                            r.last_column(),
                        ))),
                        s.map(|s| owned(s.name().into())),
                        s.map(|s| Value::Bool(s.shows_row_stripes())),
                        s.map(|s| Value::Bool(s.shows_column_stripes())),
                        s.map(|s| Value::Bool(s.shows_first_column())),
                        s.map(|s| Value::Bool(s.shows_last_column())),
                        Some(Value::Bool(table.has_header_row())),
                        Some(Value::Bool(table.has_totals_row())),
                        Some(owned(
                            table
                                .columns()
                                .iter()
                                .map(|col| col.name())
                                .collect::<Vec<_>>()
                                .join(","),
                        )),
                    ],
                    None,
                    vec![],
                )
            })
            .collect(),
        Kind::PivotTable => sheet
            .pivot_tables()
            .iter()
            .enumerate()
            .map(|(index, table)| {
                let v = &table.view;
                // The view references a workbook cache, not its position
                // among the worksheet's tables. A missing cache does not
                // remove the view or any of its existing properties.
                let reader = handle.package().reader_ref().ok();
                let cache = reader.and_then(|r| r.pivot_cache_for_table(table).ok());
                let source =
                    reader.and_then(|r| r.pivot_cache_source(v.cache_index).ok().flatten());
                let (sheet_name, range) = match source {
                    Some(litchi_xls::PivotCacheSource {
                        source_type: litchi_xls::PivotSourceType::Worksheet,
                        reference: Some(litchi_xls::ConsolidationSource::CellRange { range, file }),
                        ..
                    }) if !file.is_external() => (
                        file.encoded_path()
                            .strip_prefix('\u{2}')
                            .map(|s| owned(s.to_owned())),
                        Some(owned(area(
                            range.first_row(),
                            range.first_column().into(),
                            range.last_row(),
                            range.last_column().into(),
                        ))),
                    ),
                    _ => (None, None),
                };
                feature(
                    kind,
                    index,
                    Some(v.name.clone()),
                    vec![
                        Some(owned(v.name.clone())),
                        Some(owned(area(
                            v.first_row,
                            v.first_col,
                            v.last_row,
                            v.last_col,
                        ))),
                        Some(int(v.cache_index)),
                        Some(int(v.field_count)),
                        cache.map(|c| int(c.record_count())),
                        cache.map(|c| Value::Bool(c.has_saved_records())),
                        cache.map(|c| {
                            Value::List(std::borrow::Cow::Owned(
                                c.fields().iter().map(|f| f.name().to_owned()).collect(),
                            ))
                        }),
                        sheet_name,
                        range,
                        source.and_then(|s| match s.reference.as_ref()? {
                            litchi_xls::ConsolidationSource::DefinedName { name, .. } => {
                                Some(owned(name.clone()))
                            },
                            _ => None,
                        }),
                    ],
                    None,
                    vec![],
                )
            })
            .collect(),
        _ => Vec::new(),
    })
}

fn scale(
    axis: Option<&chart::Axis>,
    settings: Option<&chart::AxisSettings>,
) -> [Option<Value<'static>>; 4] {
    let Some(s) = axis.and_then(|a| a.scale.as_ref()) else {
        return [const { None }; 4];
    };
    let field = |mask: u16, value| {
        if s.flags & mask == 0 {
            Value::number(value)
        } else {
            None
        }
    };
    let [min, max] = settings.map(|s| s.bounds).unwrap_or_default();
    [
        min.and_then(Value::number),
        max.and_then(Value::number),
        field(4, s.major),
        field(8, s.minor),
    ]
}

fn chart(
    file: &Xls,
    index: usize,
    source: chart::SeriesSource,
    details: chart::ChartDetails,
) -> Feature {
    let explosion = source.explosion;
    let rows = std::sync::Arc::new(super::super::series::Rows::new(source, index as u32));
    let entry = rows.entry();
    let c = &entry.chart;
    let formats = details.axes.iter().any(|a| a.number_format.is_some());
    let source = file.owner().source_workbook().filter(|_| formats);
    // A chart does not need the cells of a workbook that is still a source.
    let source = source.map(|book| book.formatting().ok());
    let formats = match &source {
        Some(shared) => shared.as_deref(),
        None if formats => file.owner().reader_ref().ok().map(|r| r.formatting()),
        None => None,
    };
    let family = match (c.kind(), c.groups.first().map(|group| &group.kind)) {
        (chart::Kind::Empty, _) => None,
        (chart::Kind::Line, _) => Some("line"),
        (chart::Kind::Bar, Some(GroupKind::Bar { flags, .. })) if flags & 1 == 0 => Some("column"),
        (chart::Kind::Bar, _) => Some("bar"),
        (chart::Kind::Area, _) => Some("area"),
        (chart::Kind::Pie, Some(GroupKind::Pie { hole_size, .. })) if *hole_size != 0 => {
            Some("doughnut")
        },
        (chart::Kind::Pie, _) => Some("pie"),
        (chart::Kind::OfPie, _) => Some("ofPie"),
        (chart::Kind::Scatter, Some(GroupKind::Scatter { flags, .. })) if flags & 1 != 0 => {
            Some("bubble")
        },
        (chart::Kind::Scatter, _) => Some("scatter"),
        (chart::Kind::Radar, _) => Some("radar"),
        (chart::Kind::Surface, _) => Some("surface"),
        (chart::Kind::Stock, _) => Some("stock"),
        (chart::Kind::Combo, _) => Some("combo"),
    };
    let mut children = Vec::new();
    let parent = Some(index as u32);
    for i in 0..c.series.len() {
        children.push(Feature {
            kind: Kind::Series,
            index: i as u32,
            data: Data::Series(rows.clone()),
        });
    }
    use chart::AxisLineKind::{MajorGridlines, MinorGridlines};
    let mut counts = [0usize; 3];
    for axis in &c.axes {
        counts[axis.kind as usize] += 1;
    }
    let unique = |kind: AxisKind| counts[kind as usize] == 1;
    let title = |kind| {
        unique(kind)
            .then(|| details.axis_title(kind))
            .flatten()
            .map(str::to_owned)
            .map(owned)
    };
    let orientation = |i, axis: &chart::Axis| {
        axis.scale
            .as_ref()
            .map(|s| s.flags & 0x40 != 0)
            .or_else(|| details.category_ranges.get(&i).map(|r| r.reversed))
            .map(|reversed| super::text(if reversed { "maxMin" } else { "minMax" }))
    };
    let mut value = None;
    for (i, axis) in c.axes.iter().enumerate() {
        let role = match axis.kind {
            AxisKind::CategoryOrHorizontal => "category",
            AxisKind::ValueOrVertical => {
                if unique(axis.kind) {
                    value = Some((i, axis));
                }
                "value"
            },
            AxisKind::Series => "series",
        };
        let [min, max, major, minor] = scale(Some(axis), details.axes.get(i));
        let caption = title(axis.kind);
        let mut values = vec![
            Some(super::text(role)),
            min.clone(),
            max.clone(),
            major,
            minor,
            caption.clone(),
            min,
            max,
            caption,
            orientation(i, axis),
            Some(Value::Bool(axis.has_visible_line(MajorGridlines))),
            Some(Value::Bool(axis.has_visible_line(MinorGridlines))),
        ];
        super::chart::axis_values(&mut values, details.axes.get(i), formats);
        let mut child = feature(Kind::Axis, i, Some(role.into()), values, parent, vec![]);
        if let Data::Summary(summary) = &mut child.data {
            summary.chart_location = Some((entry.location.clone(), Some((axis.kind, i))));
        }
        children.push(child);
    }
    let [min, max, major, minor] = scale(
        value.map(|(_, a)| a),
        value.and_then(|(i, _)| details.axes.get(i)),
    );
    let grid = |kind| {
        value.map(|(_, a)| {
            super::text(if a.has_visible_line(kind) {
                "true"
            } else {
                "none"
            })
        })
    };
    let group = match c.groups.as_slice() {
        [group] => Some(group),
        _ => None,
    };
    let (gap, overlap) = match group.map(|g| &g.kind) {
        Some(GroupKind::Bar { gap, overlap, .. }) => (
            Some(int(*gap)),
            (!c.is_3d()).then(|| int(-i64::from(*overlap))),
        ),
        _ => (None, None),
    };
    let vary = group
        .filter(|_| {
            c.series.len() == 1
                && !matches!(
                    c.kind(),
                    chart::Kind::Area | chart::Kind::Stock | chart::Kind::Surface
                )
        })
        .map(|g| Value::Bool(g.vary_colors));
    let (angle, hole, bubble) = match group.map(|g| &g.kind) {
        Some(GroupKind::Pie {
            rotation,
            hole_size,
            ..
        }) => (
            (!c.is_3d()).then(|| int(*rotation)),
            (*hole_size != 0).then(|| int(*hole_size)),
            None,
        ),
        Some(GroupKind::Scatter {
            bubble_size_percent,
            flags,
            ..
        }) if flags & 1 != 0 => (None, None, Some(int(*bubble_size_percent))),
        _ => (None, None, None),
    };
    let gap_depth = if group.is_some()
        && matches!(
            c.kind(),
            chart::Kind::Bar | chart::Kind::Line | chart::Kind::Area
        ) {
        c.unknown_records
            .iter()
            .find(|r| r.record_type == 0x103a)
            .and_then(|r| litchi_xls::Chart3d::parse(&r.data).ok())
            .map(|v| int(v.gap()))
    } else {
        None
    };
    let mut values = vec![
        family.map(super::text),
        c.title.clone().map(owned),
        Some(int(c.series.len() as i64)),
        min,
        max,
        major,
        minor,
        title(AxisKind::CategoryOrHorizontal),
        title(AxisKind::ValueOrVertical),
        gap,
        overlap,
        vary,
        value.and_then(|(i, a)| orientation(i, a)),
        grid(MajorGridlines),
        grid(MinorGridlines),
        match &c.legend {
            Some(l) => super::chart::legend(details.legend_position(l)),
            None => Some(super::text("none")),
        },
        details.legend_overlay.map(Value::Bool),
        details.chart_fill.map(super::chart::fill_value),
        details.plot_fill.map(super::chart::fill_value),
        gap_depth,
        angle,
        explosion.map(int),
        hole,
        bubble,
        super::chart::blanks(
            details
                .blank_override
                .unwrap_or((c.sheet_properties >> 16) as u8),
        ),
        Some(Value::Bool(c.sheet_properties & 2 != 0)),
    ];
    super::chart::chart_values(&mut values, c, &details, formats);
    let mut result = feature(Kind::Chart, index, c.title.clone(), values, None, children);
    if let Data::Summary(summary) = &mut result.data {
        summary.chart_location = Some((entry.location.clone(), None));
    }
    result
}
