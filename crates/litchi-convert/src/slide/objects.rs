//! Embedded object frames and the cached datasheets of standalone Microsoft Graph charts.

use litchi_opc::constants::content_type as ct;
use litchi_ppt::chart::semantic::{Cache, Family, Link, Plot, Role, Source, ValueRef};
use litchi_ppt::embedded::object::{Definition, ObjectSubtype};
use litchi_ppt::{Presentation, Record, RecordType};
use litchi_pptx::authoring::{
    LegendPosition,
    chart::{Appearance, Binding, Grouping, Kind, Series, Spec, Variant},
};
use std::collections::HashMap;

use super::model::OpaquePayload;

pub(super) fn definitions(
    document: &Record,
    presentation: &Presentation,
) -> HashMap<u32, Definition> {
    let Some(list) = document.find_child(RecordType::ExObjList) else {
        return HashMap::new();
    };
    list.children
        .iter()
        .filter(|record| record.record_type == RecordType::ExternalOleEmbed)
        .filter_map(|record| Definition::parse(record, &presentation.source_limits()).ok())
        .map(|definition| (definition.object.id, definition))
        .collect()
}

pub(super) fn is_graph(definition: &Definition) -> bool {
    definition.object.subtype == ObjectSubtype::Graph
        || definition.program_id.as_deref().is_some_and(|program| {
            program
                .split('.')
                .next()
                .is_some_and(|prefix| prefix.eq_ignore_ascii_case("MSGraph"))
        })
}

pub(super) fn embedding(
    source: &Presentation,
    definition: &Definition,
    remaining: usize,
) -> Option<OpaquePayload> {
    let storage = source.ole_storage(definition.object.persist_id).ok()??;
    let maximum = source.source_limits().max_entry_bytes().min(remaining);
    let bytes = if storage.compression().is_zlib() {
        storage.decompressed_bytes(maximum).ok()?
    } else if storage.stored_payload_len() <= maximum {
        storage.into_stored_bytes()
    } else {
        return None;
    };
    // A CLSID on an empty root storage identifies the server but carries
    // no document. Keep its drawing preview instead of publishing a dead frame.
    let compound =
        litchi_cfb::OleFile::open(std::io::Cursor::new(bytes.as_slice()), Default::default())
            .ok()?;
    if compound.root_entry()?.sid_child == litchi_cfb::consts::NOSTREAM {
        return None;
    }
    Some(OpaquePayload {
        content_type: ct::OFC_OLE_OBJECT.to_owned(),
        bytes,
        media_kind: None,
        target: None,
    })
}

pub(super) fn chart(plot: &Plot) -> Option<Spec> {
    let [family] = plot.families.as_slice() else {
        return None;
    };
    let mut appearance = Appearance::default();
    let (kind, flags) = match *family {
        Family::Bar {
            flags,
            gap,
            overlap,
        } => {
            appearance.gap_width = Some(u32::from(gap.get()));
            appearance.overlap = Some(i32::from(overlap.get()));
            (
                if flags & 1 == 0 {
                    Kind::Column
                } else {
                    Kind::Bar
                },
                flags >> 1,
            )
        },
        Family::Line { flags } => (Kind::Line, flags),
        Family::Area { flags } => (Kind::Area, flags),
        Family::Pie { hole, rotation, .. } => {
            appearance.first_slice_angle = Some(u32::from(rotation));
            if hole != 0 {
                appearance.hole_size = Some(u32::from(hole));
            }
            (if hole == 0 { Kind::Pie } else { Kind::Doughnut }, 0)
        },
        Family::Scatter { flags, .. } if flags & 1 == 0 => (Kind::Scatter, 0),
        Family::Radar { filled: false, .. } => (Kind::Radar, 0),
        _ => return None,
    };
    let grouping = if flags & 2 != 0 {
        Grouping::PercentStacked
    } else if flags & 1 != 0 {
        Grouping::Stacked
    } else {
        Grouping::Standard
    };
    let mut chart = Spec::new(Variant::new(kind).with_grouping(grouping))
        .with_binding(Binding::sheet("Sheet1"))
        .with_appearance(appearance)
        .with_legend(plot.legend.map(|position| match position {
            0 => LegendPosition::Bottom,
            1 => LegendPosition::TopRight,
            2 => LegendPosition::Top,
            4 => LegendPosition::Left,
            _ => LegendPosition::Right,
        }));
    if let Some(title) = &plot.title {
        chart = chart.with_title(title);
    }
    let mut cells = HashMap::with_capacity(plot.cells.len());
    for cell in &plot.cells {
        let Cache::Graph { row, col, .. } = cell else {
            return None;
        };
        let key = if plot.series_in_rows {
            (row.get(), col.get())
        } else {
            (col.get(), row.get())
        };
        if cells.insert(key, cell.value()).is_some() {
            return None;
        }
    }
    let (selected_series, selected_points) = if plot.series_in_rows {
        (&plot.rows, &plot.columns)
    } else {
        (&plot.columns, &plot.rows)
    };
    let mut used_points = Vec::new();
    let mut total_points = 0usize;
    for &(start, end) in selected_points {
        used_points.extend(start.max(1)..end);
    }
    for input in &plot.series {
        let count = input.value_count.get();
        if count == 0 || input.owner.group().is_none() {
            return None;
        }
        let coordinate = |role| match input.ai.get(role).link() {
            Link::Graph {
                row_col, source, ..
            } => Some((row_col.get(), *source)),
            _ => None,
        };
        let (name, _) = coordinate(Role::Name)?;
        let (values, _) = coordinate(Role::Values)?;
        if !selected_series.is_empty()
            && !selected_series
                .iter()
                .any(|&(a, b)| (a..b).contains(&values))
        {
            continue;
        }
        let (categories, cat_source) = coordinate(Role::Categories)?;
        let name = input
            .ai
            .get(Role::Name)
            .text()
            .or_else(|| match cells.get(&(name, 0)) {
                Some(ValueRef::Text(s)) => Some(*s),
                _ => None,
            })
            .unwrap_or_default();
        let mut values_cache = Vec::new();
        let mut labels = Vec::new();
        let consecutive;
        let points = if used_points.is_empty() {
            consecutive = (1..=count).collect::<Vec<_>>();
            &consecutive
        } else {
            &used_points
        };
        total_points = total_points.checked_add(points.len())?;
        if total_points > litchi_pptx::authoring::chart::MAX_TOTAL_POINTS {
            return None;
        }
        for &point in points {
            let ValueRef::Number(v) = cells.get(&(values, point))? else {
                return None;
            };
            values_cache.push(*v);
            let label = if cat_source == Source::Automatic {
                point.to_string()
            } else {
                match cells.get(&(categories, point))? {
                    ValueRef::Text(s) if kind != Kind::Scatter => (*s).to_owned(),
                    ValueRef::Number(n) => n.to_string(),
                    ValueRef::Blank if kind != Kind::Scatter => String::new(),
                    _ => return None,
                }
            };
            labels.push(label);
        }
        if chart.series().is_empty() {
            chart = chart.with_categories(labels);
        } else if chart.categories() != labels {
            return None;
        }
        chart = chart.with_series(Series::new(name, values_cache));
    }
    if chart.series().is_empty() {
        return None;
    }
    chart.validate().ok()?;
    Some(chart)
}

pub(super) fn preview_image(data: &[u8], dib: bool, maximum: usize) -> Option<super::model::Image> {
    use super::model::{Image, PictureFormat};
    if data.is_empty() || data.len() > maximum {
        return None;
    }
    let kind = PictureFormat::sniff(data);
    if kind != PictureFormat::Other {
        return Some(Image {
            kind,
            bytes: data.to_vec(),
        });
    }
    if dib && data.len().checked_add(14)? <= maximum {
        let bmp = litchi_imgconv::dib::Dib::parse(data, Default::default())
            .ok()?
            .to_bmp()
            .ok()?;
        return Some(Image {
            kind: PictureFormat::Bmp,
            bytes: bmp.into_bytes(),
        });
    }
    None
}

pub(super) fn stored_preview(bytes: &[u8], maximum: usize) -> Option<super::model::Image> {
    use litchi_ole_common::ole_streams::{self, ClipboardFormat};
    let limits = ole_streams::Limits::default();
    let mut file =
        litchi_cfb::OleFile::open(std::io::Cursor::new(bytes), Default::default()).ok()?;
    let name = "\u{2}OlePres000";
    if file.stream_len(&[name]).ok()? > limits.max_bytes as u64 {
        return None;
    }
    let data = file.open_stream(&[name]).ok()?;
    let presentation = ole_streams::parse_named_presentation(name, data.into(), limits).ok()?;
    preview_image(
        presentation.data(),
        matches!(
            presentation.clipboard_format(),
            ClipboardFormat::Standard(8 | 17)
        ),
        maximum,
    )
}
