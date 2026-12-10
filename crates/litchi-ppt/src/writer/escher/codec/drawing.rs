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
    create_dgg_container_with_master_shape_counts(&[master_shapes], slide_shape_counts)
}

pub(crate) fn create_dgg_container_with_master_shape_counts(
    master_shape_counts: &[u32],
    slide_shape_counts: &[u32],
) -> Result<Vec<u8>, Error> {
    build_dgg_container(master_shape_counts, slide_shape_counts, None)
}

/// Creates the file-level `DggContainer` with an already-encoded BLIP store.
pub(crate) fn create_dgg_container_with_master_shape_counts_and_blips(
    master_shape_counts: &[u32],
    slide_shape_counts: &[u32],
    bstore_blob: &[u8],
) -> Result<Vec<u8>, Error> {
    build_dgg_container(master_shape_counts, slide_shape_counts, Some(bstore_blob))
}

fn build_dgg_container(
    master_shape_counts: &[u32],
    slide_shape_counts: &[u32],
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

    let num_clusters = std::cmp::max(3, drawing_count);
    let cidcl = num_clusters + 1;
    let default_poi_shape_counts = master_count == 1
        && master_shape_counts.first().copied() == Some(ppt_prop_value::POI_MASTER_SHAPE_COUNT);
    let spid_max = if drawing_count == 1 && default_poi_shape_counts {
        ppt_prop_value::POI_SPID_MAX
    } else {
        let master_max = master_shape_counts
            .iter()
            .enumerate()
            .map(|(index, count)| {
                u32::try_from(index + 1)
                    .unwrap_or(u32::MAX)
                    .saturating_mul(1024)
                    .saturating_add(*count)
            })
            .max()
            .unwrap_or(0);
        let slide_max = slide_shape_counts
            .iter()
            .enumerate()
            .map(|(index, count)| {
                u32::try_from(master_shape_counts.len() + index + 1)
                    .unwrap_or(u32::MAX)
                    .saturating_mul(1024)
                    .saturating_add(*count)
            })
            .max()
            .unwrap_or(0);
        master_max.max(slide_max)
    };

    let mut dgg = EscherBuilder::new(header_version::SIMPLE, 0, record_type::DGG);
    let mut dgg_data = Vec::with_capacity(16 + num_clusters as usize * 8);
    dgg_data.extend_from_slice(
        EscherDggHeader {
            spid_max,
            cidcl,
            csp_saved,
            cdg_saved: drawing_count,
        }
        .as_bytes(),
    );
    for dg_id in 1..=drawing_count {
        let cspid_cur = if dg_id <= master_count {
            master_shape_counts
                .get((dg_id - 1) as usize)
                .copied()
                .unwrap_or(0)
                .saturating_add(1)
        } else {
            let slide_idx = (dg_id - master_count - 1) as usize;
            slide_shape_counts.get(slide_idx).copied().unwrap_or(2) + 1
        };
        dgg_data.extend_from_slice(FileIdCluster::new(dg_id, cspid_cur).as_bytes());
    }
    for _ in drawing_count..num_clusters {
        dgg_data.extend_from_slice(FileIdCluster::reserved().as_bytes());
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

            for (shape_spid, shape) in (bg_spid + 1..).zip(shapes) {
                append_user_shape_container(output, shape_spid, shape)?;
            }

            let mut table_group_spid = bg_spid + 1 + shape_count;
            for table in tables {
                let table_container =
                    crate::writer::table::build_table_spgr_container(table, table_group_spid)?;
                output.extend_from_slice(&table_container);
                table_group_spid += table.table.shape_count();
            }

            for (chart_spid, frame) in (table_group_spid..).zip(charts) {
                let chart_container =
                    crate::writer::chart::build_chart_sp_container(frame, chart_spid)?;
                output.extend_from_slice(&chart_container);
            }
            let mut group_spid = table_group_spid + u32::try_from(charts.len()).unwrap_or(0);
            for original in groups {
                let mut group = original.clone();
                assign_group_ids(&mut group, &mut group_spid);
                output.extend_from_slice(&super::super::create_group_member_container(&group)?);
                group_spid += group_count(&group);
            }
            Ok::<_, Error>(())
        },
    )?;

    // PowerPoint keeps the background shape outside the root SpgrContainer.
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
