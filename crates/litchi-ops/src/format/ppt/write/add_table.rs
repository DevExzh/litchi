//! Place a rectangular grid on an open PPT slide.
use super::super::spec::TABLE_FRAME;
use super::{
    Code, Error, FileFormat, Kind, LimitKind, Node, Operation, Placement, Position, Ppt, Result,
    SemanticLimits, WriteCommit, bound, invalid_geometry, master_from_emu, unsupported_target,
};
use crate::value::Scalar;
use litchi_ppt::writer::{DEFAULT_COLUMN_WIDTH_PT, DEFAULT_ROW_HEIGHT_PT, MAX_TABLE_DIMENSION};

#[derive(Default)]
struct Axis<'a> {
    start: i16,
    count: Option<(&'a str, usize)>,
    sizing: Option<(&'a str, Sizing)>,
}

enum Sizing {
    Extent(i32),
    Bands(Vec<i32>),
    Uniform(i32),
}

impl<'a> Axis<'a> {
    fn size(&mut self, key: &'a str, value: Sizing) -> Result<()> {
        if self.sizing.replace((key, value)).is_some() {
            return Err(invalid_geometry("choose one sizing method per table axis"));
        }
        Ok(())
    }

    fn bands(self, data: usize, data_key: &str, default_pt: i32) -> Result<Vec<i32>> {
        let (key, sizing) = self.sizing.unwrap_or((
            self.count.map_or(data_key, |v| v.0),
            Sizing::Uniform(default_pt * 8),
        ));
        let n = self.count.map(|v| v.1).unwrap_or_else(|| match &sizing {
            Sizing::Bands(sizes) => sizes.len(),
            _ if data == 0 => 3,
            _ => data,
        });
        if n < data || n > MAX_TABLE_DIMENSION {
            return Err(
                invalid_geometry("the table dimensions must fit all data cells")
                    .with_property_wire(data_key),
            );
        }
        let sizes = match sizing {
            Sizing::Bands(sizes) => {
                if sizes.len() != n {
                    return Err(
                        invalid_geometry("supply one size per table band").with_property_wire(key)
                    );
                }
                sizes
            },
            Sizing::Extent(total) => {
                let count = n as i32;
                (0..count)
                    .map(|i| total / count + i32::from(i < total % count))
                    .collect()
            },
            Sizing::Uniform(size) => vec![size; n],
        };
        let mut edge = i32::from(self.start);
        for &size in &sizes {
            if size <= 0 || size > i32::from(i16::MAX) - edge {
                return Err(invalid_geometry(
                    "use positive sizes within the compact PPT slide anchor",
                )
                .with_property_wire(key));
            }
            edge += size;
        }
        Ok(sizes)
    }
}

/// The plain cell writer uses single bytes for ASCII and UTF-16 otherwise.
pub(crate) fn fits(text: &str) -> bool {
    if text.is_ascii() {
        text.len() <= 65_534
    } else {
        text.encode_utf16().count() <= 32_767
    }
}

pub(super) fn add(
    file: &Ppt,
    parent: &Node<'_>,
    node: &crate::NewNode<'_>,
    limits: &SemanticLimits,
) -> Result<(WriteCommit, crate::path::Path<'static>)> {
    let slide = parent
        .slide()
        .filter(|_| parent.element() == Kind::Slide)
        .ok_or_else(|| unsupported_target("add a PPT table directly to a slide"))?;
    if !matches!(node.placement(), None | Some(Placement::End)) {
        return Err(unsupported_target(
            "append the PPT table and set its zorder separately",
        ));
    }
    let props = node.props();
    let authored = super::authored_charge(props, 1, limits)?;
    let (mut x, mut y) = (Axis::default(), Axis::default());
    let mut data = None;
    let mut data_key = "data";
    let mut seen = 0_u32;
    for (key, value) in props.iter() {
        let key = key.as_str();
        let named = |e: Error| e.with_format(FileFormat::Ppt).with_property_wire(key);
        let (index, entry) = TABLE_FRAME.resolve(key).map_err(named)?;
        if seen & (1 << index) != 0 {
            return Err(named(Error::new(
                Code::InvalidArgument,
                "a table property was assigned twice",
            )));
        }
        seen |= 1 << index;
        let name = entry.spec.name;
        entry
            .prepare(Operation::Add, value, |_, scalar| {
                match (name, scalar) {
                    ("columns", Some(Scalar::Int(n))) => x.count = Some((key, n as usize)),
                    ("rows", Some(Scalar::Int(n))) => y.count = Some((key, n as usize)),
                    ("data", Some(Scalar::Text(s))) => {
                        data_key = key;
                        data = Some(s.to_owned());
                    },
                    ("colWidths", Some(Scalar::Text(s))) => {
                        x.size(key, Sizing::Bands(super::super::styles::band_sizes(s)?))?
                    },
                    ("rowHeights", Some(Scalar::Text(s))) => {
                        y.size(key, Sizing::Bands(super::super::styles::band_sizes(s)?))?
                    },
                    (_, Some(Scalar::Length(len))) => {
                        let units = master_from_emu(len.emu(), name)?;
                        let invalid =
                            |_| invalid_geometry("table coordinate exceeds the compact PPT anchor");
                        match name {
                            "x" => x.start = i16::try_from(units).map_err(invalid)?,
                            "y" => y.start = i16::try_from(units).map_err(invalid)?,
                            "width" => {
                                x.size(key, Sizing::Extent(i32::try_from(units).map_err(invalid)?))?
                            },
                            "height" => {
                                y.size(key, Sizing::Extent(i32::try_from(units).map_err(invalid)?))?
                            },
                            _ => y.size(
                                key,
                                Sizing::Uniform(i32::try_from(units).map_err(invalid)?),
                            )?,
                        }
                    },
                    _ => return Err(invalid_geometry("invalid table property")),
                }
                Ok(())
            })
            .map_err(named)?;
    }
    let rows = || data.iter().flat_map(|s| s.split(';'));
    let origin = (x.start, y.start);
    let widths = x.bands(
        rows().map(|s| s.split(',').count()).max().unwrap_or(0),
        data_key,
        DEFAULT_COLUMN_WIDTH_PT,
    )?;
    let heights = y.bands(rows().count(), data_key, DEFAULT_ROW_HEIGHT_PT)?;
    let count = widths.len() * heights.len();
    bound(
        LimitKind::ExpandedTargets,
        count,
        limits.max_expanded_targets(),
    )?;
    bound(
        LimitKind::StagedBytes,
        authored.saturating_mul(2).saturating_add(256 * count),
        limits.max_staged_bytes(),
    )?;
    let mut cells = vec![String::new(); count];
    for (row, texts) in cells.chunks_exact_mut(widths.len()).zip(rows()) {
        for (cell, text) in row.iter_mut().zip(texts.split(',')) {
            if text.contains('\0') {
                return Err(invalid_geometry("PPT table data cannot contain NUL")
                    .with_property_wire(data_key));
            }
            let text = text.trim();
            if !fits(text) {
                return Err(Error::new(
                    Code::UnsupportedProperty,
                    "split PPT cell text longer than 65,534 encoded bytes",
                )
                .with_format(FileFormat::Ppt)
                .with_property_wire(data_key));
            }
            *cell = text.replace("\r\n", "\r").replace('\n', "\r");
        }
    }
    let mut at = 0;
    let native = super::stage_structural(file, 1, limits, |edit| {
        at = edit
            .append_table(slide, origin, &widths, &heights, cells)?
            .shape()
            .get();
        Ok(())
    })?;
    let commit = super::finish_commit(file, native, limits)?;
    let page = commit
        .after
        .reader()?
        .slide_at(slide.get())?
        .ok_or_else(|| unsupported_target("missing PPT slide"))?;
    let shapes = page.shapes()?;
    let Some(table) = shapes.get(at).and_then(|shape| shape.as_table()) else {
        return Err(unsupported_target(
            "the new PPT table did not reopen as a table",
        ));
    };
    if table.column_widths() != widths || table.row_heights() != heights {
        return Err(unsupported_target(
            "the new PPT table grid did not reopen intact",
        ));
    }
    let ordinal = shapes[..at]
        .iter()
        .filter(|shape| shape.as_table().is_some())
        .count();
    let path = crate::path::Path::from_steps([
        crate::path::Step::new("slide").with(crate::path::Predicate::Index(slide)),
        crate::path::Step::new("table").with(crate::path::Predicate::Index(Position::new(ordinal))),
    ]);
    Ok((commit, path))
}
