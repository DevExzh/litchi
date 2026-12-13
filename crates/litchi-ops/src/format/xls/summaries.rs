//! Worksheet summaries and chart children in workbook order.

use super::{
    Data, Feature, Kind, PropSpec, Result, SheetHandle, Value, ValueType, Xls, int, owned,
};
use litchi_xls::chart::{self, AxisKind, CacheKind, GroupKind};

macro_rules! props {
    ($($name:literal => $ty:ident),+ $(,)?) => { &[$(PropSpec::new($name, ValueType::$ty)),+] };
}
pub(in super::super) const SERIES: &[PropSpec] =
    props!("name"=>Text, "values"=>Text, "categories"=>Text);
pub(in super::super) const MERGE: &[PropSpec] = props!("ref"=>Text);
pub(in super::super) const TABLE: &[PropSpec] = props!("name"=>Text, "displayName"=>Text, "ref"=>Text, "style"=>Text,
    "bandedRows"=>Bool,"bandedCols"=>Bool,"firstCol"=>Bool,"lastCol"=>Bool,"headerRow"=>Bool,"totalRow"=>Bool,"columns"=>Text);
pub(in super::super) const PIVOT: &[PropSpec] =
    props!("name"=>Text, "ref"=>Text, "cacheIndex"=>Int, "fieldCount"=>Int);

#[derive(Clone)]
pub(crate) struct Summary {
    pub(in super::super) chart_location: Option<chart::Location>,
    pub(super) text: Option<String>,
    pub(super) values: Vec<Option<Value<'static>>>,
    pub(super) parent: Option<u32>,
    pub(super) children: Vec<Feature>,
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
            .sheet_charts(handle.position())?
            .into_iter()
            .enumerate()
            .map(|(i, entry)| chart(i, entry))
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
                    ],
                    None,
                    vec![],
                )
            })
            .collect(),
        _ => Vec::new(),
    })
}

fn cached(cells: &[chart::Cache], series: usize, kind: CacheKind) -> Option<Value<'static>> {
    let mut values = cells
        .iter()
        .filter(|v| v.kind == kind && usize::from(v.series) == series)
        .collect::<Vec<_>>();
    if values.is_empty() {
        return None;
    }
    values.sort_by_key(|v| v.point);
    Some(owned(
        values
            .iter()
            .map(|v| match &v.value {
                chart::Value::Number(n) => n.to_string(),
                chart::Value::Text(s) => s.clone(),
                chart::Value::Blank => String::new(),
            })
            .collect::<Vec<_>>()
            .join(","),
    ))
}

fn chart(index: usize, entry: chart::Entry) -> Feature {
    let c = entry.chart;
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
    for (i, series) in c.series.iter().enumerate() {
        children.push(feature(
            Kind::Series,
            i,
            series.name.clone(),
            vec![
                series.name.clone().map(owned),
                cached(&c.cached_values, i, CacheKind::Values),
                cached(&c.cached_values, i, CacheKind::Categories),
            ],
            parent,
            vec![],
        ));
    }
    for (i, axis) in c.axes.iter().enumerate() {
        let role = match axis.kind {
            AxisKind::CategoryOrHorizontal => "category",
            AxisKind::ValueOrVertical => "value",
            AxisKind::Series => "series",
        };
        let scale = axis.scale.as_ref();
        let mut child = feature(
            Kind::Axis,
            i,
            Some(role.into()),
            vec![
                Some(owned(role.into())),
                scale
                    .filter(|s| s.flags & 1 == 0)
                    .and_then(|s| Value::number(s.minimum)),
                scale
                    .filter(|s| s.flags & 2 == 0)
                    .and_then(|s| Value::number(s.maximum)),
                scale
                    .filter(|s| s.flags & 4 == 0)
                    .and_then(|s| Value::number(s.major)),
                scale
                    .filter(|s| s.flags & 8 == 0)
                    .and_then(|s| Value::number(s.minor)),
            ],
            parent,
            vec![],
        );
        if let Data::Summary(summary) = &mut child.data
            && axis.kind == AxisKind::ValueOrVertical
        {
            summary.chart_location = Some(entry.location.clone());
        }
        children.push(child);
    }
    let mut result = feature(
        Kind::Chart,
        index,
        c.title.clone(),
        vec![
            family.map(|name| owned(name.into())),
            c.title.map(owned),
            Some(int(c.series.len() as i64)),
        ],
        None,
        children,
    );
    if let Data::Summary(summary) = &mut result.data {
        summary.chart_location = Some(entry.location);
    }
    result
}
