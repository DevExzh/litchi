//! Drawing-group and drawing-container record families.

use zerocopy::IntoBytes;

use litchi_odraw::write::{Sp, record_type, shape_type};

use super::super::{
    BG_SHAPE_PROPERTIES, DGG_DEFAULT_PROPERTIES, Error, EscherDgData, EscherDggHeader,
    EscherSpgrData, FileIdCluster, GroupChild, GroupShape, SplitMenuColors, UserShapeData,
    header_version, ppt_prop_value,
};
use super::shapes::append_user_shape_container;
use super::wire::EscherBuilder;
use crate::writer::FillStyle;
use crate::writer::records::InPlaceRecord;
use litchi_odraw::write::Property;

/// Creates the file-level `DggContainer` without a BLIP store.
#[cfg(test)]
pub(crate) fn create_dgg_container(
    master_shapes: u32,
    slide_shape_counts: &[u32],
) -> Result<Vec<u8>, Error> {
    build_dgg_container(&[master_shapes], slide_shape_counts, 1.., None)
}

/// Build the OfficeArt cluster directory using the drawings' persistent IDs.
pub(crate) fn build_dgg_container(
    master_shape_counts: &[u32],
    slide_shape_counts: &[u32],
    drawing_ids: impl Iterator<Item = u32>,
    bstore_blob: Option<&[u8]>,
) -> Result<Vec<u8>, Error> {
    let mut container =
        EscherBuilder::new(header_version::CONTAINER, 0, record_type::DGG_CONTAINER);
    let slide_count = u32::try_from(slide_shape_counts.len()).map_err(|_err| {
        Error::new(
            std::io::ErrorKind::InvalidInput,
            "slide count exceeds the Escher drawing-group limit",
        )
    })?;
    let master_count = u32::try_from(master_shape_counts.len()).map_err(|_err| {
        Error::new(
            std::io::ErrorKind::InvalidInput,
            "master count exceeds the Escher limit",
        )
    })?;
    let drawing_count = slide_count + master_count;
    let total_slide_shapes: u32 = slide_shape_counts.iter().sum();
    let csp_saved = master_shape_counts
        .iter()
        .copied()
        .sum::<u32>()
        .saturating_add(total_slide_shapes);

    let mut clusters = Vec::new();
    let mut spid_max = 0;
    for (&count, id) in master_shape_counts
        .iter()
        .chain(slide_shape_counts)
        .zip(drawing_ids)
    {
        let slot = usize::try_from(id)
            .ok()
            .and_then(|n| n.checked_sub(1))
            .ok_or_else(|| Error::other("invalid OfficeArt drawing identifier"))?;
        if slot >= clusters.len() {
            clusters.resize(slot + 1, None);
        }
        clusters[slot] = Some(count);
        spid_max = spid_max.max(id.saturating_mul(1024).saturating_add(count));
    }
    let num_clusters = clusters.len().max(3);
    let cidcl = num_clusters as u32 + 1;
    if drawing_count == 1 && master_shape_counts == [ppt_prop_value::POI_MASTER_SHAPE_COUNT] {
        spid_max = ppt_prop_value::POI_SPID_MAX;
    }

    let mut dgg = EscherBuilder::new(header_version::SIMPLE, 0, record_type::DGG);
    let mut dgg_data = Vec::with_capacity(16 + num_clusters * 8);
    dgg_data.extend_from_slice(
        EscherDggHeader {
            spid_max,
            cidcl,
            csp_saved,
            cdg_saved: drawing_count,
        }
        .as_bytes(),
    );
    clusters.resize(num_clusters, None);
    for (index, count) in clusters.into_iter().enumerate() {
        let cluster = count.map_or_else(FileIdCluster::reserved, |n| {
            FileIdCluster::new(index as u32 + 1, n.saturating_add(1))
        });
        dgg_data.extend_from_slice(cluster.as_bytes());
    }
    dgg.add_data(&dgg_data);
    container.add_data(&dgg.build()?);

    if let Some(nonempty_blob) = bstore_blob.filter(|blob| !blob.is_empty()) {
        container.add_data(nonempty_blob);
    }

    let mut opt = EscherBuilder::new(
        header_version::OPT,
        DGG_DEFAULT_PROPERTIES.len() as u16,
        record_type::OPT,
    );
    for property in &DGG_DEFAULT_PROPERTIES {
        opt.add_data(property.as_bytes());
    }
    container.add_data(&opt.build()?);

    let mut colors = EscherBuilder::new(header_version::SIMPLE, 4, record_type::SPLIT_MENU_COLORS);
    colors.add_data(SplitMenuColors::DEFAULT.as_bytes());
    container.add_data(&colors.build()?);
    container.build()
}

/// Creates a drawing container with ordinary top-level shapes.
pub(crate) fn create_dg_container_with_shapes(
    drawing_id: u32,
    shapes: &[UserShapeData],
) -> Result<Vec<u8>, Error> {
    create_dg_container_with_charts(drawing_id, shapes, &[], &[])
}

/// Creates a drawing container with shapes and test-only table groups.
#[cfg(test)]
pub(crate) fn create_dg_container_with_tables(
    drawing_id: u32,
    shapes: &[UserShapeData],
    tables: &[crate::writer::table::PositionedTable],
) -> Result<Vec<u8>, Error> {
    create_dg_container_with_charts(drawing_id, shapes, tables, &[])
}

/// Creates a drawing container with shapes, table groups, and chart frames.
pub(crate) fn create_dg_container_with_charts(
    drawing_id: u32,
    shapes: &[UserShapeData],
    tables: &[crate::writer::table::PositionedTable],
    charts: &[crate::writer::chart::ChartFrame],
) -> Result<Vec<u8>, Error> {
    let mut container = Vec::new();
    append_dg_container_with_charts(&mut container, drawing_id, shapes, tables, charts)?;
    Ok(container)
}

/// Appends a drawing container with shapes, table groups, and chart frames to
/// `output` in place.
///
/// The `DgContainer`, its root `SpgrContainer` and every user shape container
/// are written directly into `output` with their lengths patched afterwards,
/// so shape text is not copied once per nesting level. On error `output` holds
/// a partial record and must be discarded.
pub(crate) fn append_dg_container_with_charts(
    output: &mut Vec<u8>,
    drawing_id: u32,
    shapes: &[UserShapeData],
    tables: &[crate::writer::table::PositionedTable],
    charts: &[crate::writer::chart::ChartFrame],
) -> Result<(), Error> {
    append_dg_container_with_charts_and_groups(
        output,
        drawing_id,
        shapes,
        tables,
        charts,
        &[],
        None,
    )
}

/// Appends a drawing container with flat shapes, tables, charts and nested
/// OfficeArt groups.
pub(crate) fn append_dg_container_with_charts_and_groups(
    output: &mut Vec<u8>,
    drawing_id: u32,
    shapes: &[UserShapeData],
    tables: &[crate::writer::table::PositionedTable],
    charts: &[crate::writer::chart::ChartFrame],
    groups: &[GroupShape],
    background: Option<&FillStyle>,
) -> Result<(), Error> {
    InPlaceRecord::write(
        output,
        header_version::CONTAINER,
        0,
        record_type::DG_CONTAINER,
        |output| {
            append_dg_container_children(
                output,
                drawing_id,
                drawing_id << 10,
                shapes,
                tables,
                charts,
                groups,
                background,
            )
        },
    )
}

/// Creates the drawing container of a blank slide: the patriarch group shape
/// and the background shape, numbered from `spid_base` instead of the
/// builder's `drawing_id << 10` convention.
///
/// An opened presentation allocates a new drawing in a new shape-identifier
/// cluster, whose base need not match the drawing identifier.
pub(crate) fn create_blank_dg_container(drawing_id: u32, spid_base: u32) -> Result<Vec<u8>, Error> {
    let mut output = Vec::new();
    InPlaceRecord::write(
        &mut output,
        header_version::CONTAINER,
        0,
        record_type::DG_CONTAINER,
        |output| {
            append_dg_container_children(output, drawing_id, spid_base, &[], &[], &[], &[], None)
        },
    )?;
    Ok(output)
}

/// Appends the children of the `DgContainer` [`append_dg_container_with_charts`]
/// writes: the `Dg`, the root `SpgrContainer` in place, then the background
/// shape.
#[allow(
    clippy::too_many_arguments,
    reason = "typed drawing children share their parent's identifier allocation"
)]
fn append_dg_container_children(
    output: &mut Vec<u8>,
    drawing_id: u32,
    spid_base: u32,
    shapes: &[UserShapeData],
    tables: &[crate::writer::table::PositionedTable],
    charts: &[crate::writer::chart::ChartFrame],
    groups: &[GroupShape],
    background: Option<&FillStyle>,
) -> Result<(), Error> {
    let table_shape_count: u32 = tables.iter().map(|table| table.table.shape_count()).sum();
    let shape_count = u32::try_from(shapes.len()).unwrap_or(u32::MAX);
    let total_shapes = shape_count
        .saturating_add(table_shape_count)
        .saturating_add(u32::try_from(charts.len()).unwrap_or(u32::MAX))
        .saturating_add(groups.iter().map(group_count).sum())
        .saturating_add(2);

    let mut dg = EscherBuilder::new(header_version::DG, drawing_id as u16, record_type::DG);
    dg.add_data(EscherDgData::with_spid_base(total_shapes, spid_base).as_bytes());
    output.extend_from_slice(&dg.build()?);

    let group_spid = spid_base;
    let bg_spid = group_spid + 1;
    InPlaceRecord::write(
        output,
        header_version::CONTAINER,
        0,
        record_type::SPGR_CONTAINER,
        |output| {
            let mut group_sp_container =
                EscherBuilder::new(header_version::CONTAINER, 0, record_type::SP_CONTAINER);
            let mut spgr = EscherBuilder::new(header_version::SPGR, 0, record_type::SPGR);
            spgr.add_data(EscherSpgrData::ZERO.as_bytes());
            group_sp_container.add_data(&spgr.build()?);

            let mut sp = EscherBuilder::new(
                header_version::SP,
                shape_type::NOT_PRIMITIVE,
                record_type::SP,
            );
            sp.add_data(Sp::group_patriarch(group_spid).as_bytes());
            group_sp_container.add_data(&sp.build()?);
            output.extend_from_slice(&group_sp_container.build()?);

            // Keep allocated shape IDs stable for animation references. A
            // media frame separates the drawings before it from those after
            // it, even though these are stored by family in the writer.
            let first_media = charts.partition_point(|f| !f.media);
            let first_ole = charts[..first_media].partition_point(|f| !f.ole);
            let mut indices = [0usize; 5];
            let mut table_id = bg_spid + 1 + shape_count;
            let chart_id = table_id + table_shape_count;
            let mut group_id = chart_id + charts.len() as u32;
            let end = [
                shapes.len(),
                tables.len(),
                first_ole,
                first_media - first_ole,
                groups.len(),
            ];
            for at in first_media..=charts.len() {
                let frame = charts.get(at);
                let stop = frame.and_then(|f| f.position).map_or(end, |pos| pos.0);
                for family in 0..5 {
                    while indices[family] < stop[family].min(end[family]) {
                        let i = indices[family];
                        indices[family] += 1;
                        match family {
                            0 => append_user_shape_container(
                                output,
                                bg_spid + 1 + i as u32,
                                &shapes[i],
                            )?,
                            1 => {
                                let table = &tables[i];
                                output.extend_from_slice(
                                    &crate::writer::table::build_table_spgr_container(
                                        table, table_id,
                                    )?,
                                );
                                table_id += table.table.shape_count();
                            },
                            2 | 3 => {
                                let index = if family == 2 { i } else { i + first_ole };
                                output.extend_from_slice(
                                    &crate::writer::chart::build_chart_sp_container(
                                        &charts[index],
                                        chart_id + index as u32,
                                    )?,
                                );
                            },
                            _ => {
                                let mut group = groups[i].clone();
                                assign_group_ids(&mut group, &mut group_id);
                                output.extend_from_slice(
                                    &super::super::create_group_member_container(&group)?,
                                );
                                group_id += group_count(&group);
                            },
                        }
                    }
                }
                if let Some(frame) = frame {
                    output.extend_from_slice(&crate::writer::chart::build_chart_sp_container(
                        frame,
                        chart_id + at as u32,
                    )?);
                }
            }
            Ok::<_, Error>(())
        },
    )?;

    append_background(output, bg_spid, background)
}

/// A slide's background is a sibling of the root SpgrContainer.
pub(crate) fn append_background(
    output: &mut Vec<u8>,
    bg_spid: u32,
    background: Option<&FillStyle>,
) -> Result<(), Error> {
    let mut background_container =
        EscherBuilder::new(header_version::CONTAINER, 0, record_type::SP_CONTAINER);
    let mut background_shape =
        EscherBuilder::new(header_version::SP, shape_type::RECTANGLE, record_type::SP);
    background_shape.add_data(Sp::background(bg_spid).as_bytes());
    background_container.add_data(&background_shape.build()?);
    let custom;
    let properties = if let Some(fill) = background {
        // Replace the default fill properties while keeping the shape and line flags.
        let mut entries: Vec<_> = fill
            .build_properties()
            .into_iter()
            .map(|(id, value)| Property::new(id, value))
            .collect();
        entries.extend(
            BG_SHAPE_PROPERTIES
                .iter()
                .copied()
                .filter(|p| !(384..=447).contains(&p.raw_id())),
        );
        entries.sort_unstable_by_key(|p| p.raw_id() & 0x3fff);
        custom = entries;
        custom.as_slice()
    } else {
        &BG_SHAPE_PROPERTIES
    };
    let mut opt = EscherBuilder::new(
        header_version::OPT,
        properties.len() as u16,
        record_type::OPT,
    );
    opt.add_data(properties.as_bytes());
    background_container.add_data(&opt.build()?);
    output.extend_from_slice(&background_container.build()?);
    Ok(())
}

fn group_count(group: &GroupShape) -> u32 {
    1 + group
        .children()
        .iter()
        .map(|child| match child {
            GroupChild::Shape(_) => 1,
            GroupChild::Group(nested) => group_count(nested),
        })
        .sum::<u32>()
}

fn assign_group_ids(group: &mut GroupShape, next: &mut u32) {
    group.id = *next;
    *next = next.saturating_add(1);
    for child in &mut group.children {
        match child {
            GroupChild::Shape(shape) => {
                shape.id = *next;
                *next = next.saturating_add(1);
            },
            GroupChild::Group(nested) => assign_group_ids(nested, next),
        }
    }
}
