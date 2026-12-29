//! Place a rectangular grid on an open PPT slide.
use super::super::spec::TABLE_FRAME;
use super::{
    Code, Error, FileFormat, Kind, LimitKind, Node, Operation, Placement, Position, Ppt, Result,
    SemanticLimits, WriteCommit, bound, invalid_geometry, master_from_emu, unsupported_target,
};
use crate::value::Scalar;
use litchi_ppt::writer::{DEFAULT_COLUMN_WIDTH_PT, DEFAULT_ROW_HEIGHT_PT, MAX_TABLE_DIMENSION};

#[derive(Default)]
struct Axis {
    start: i16,
    count: Option<usize>,
    extent: Option<i32>,
    sizes: Option<Vec<i32>>,
    uniform: Option<i32>,
}

impl Axis {
    fn bands(self, data: usize, default_pt: i32) -> Result<Vec<i32>> {
        let n = self.count.unwrap_or_else(|| {
            self.sizes
                .as_ref()
                .map_or(if data == 0 { 3 } else { data }, Vec::len)
        });
        if n < data || n > MAX_TABLE_DIMENSION {
            return Err(
                invalid_geometry("the table dimensions must fit all data cells")
                    .with_property_wire("data"),
            );
        }
        if self.extent.is_some() && (self.sizes.is_some() || self.uniform.is_some())
            || self.sizes.is_some() && self.uniform.is_some()
        {
            return Err(invalid_geometry("choose one sizing method per table axis"));
        }
        let sizes = if let Some(sizes) = self.sizes {
            if sizes.len() != n {
                return Err(invalid_geometry("supply one size per table band"));
            }
            sizes
        } else if let Some(total) = self.extent {
            let count = n as i32;
            (0..count)
                .map(|i| total / count + i32::from(i < total % count))
                .collect()
        } else {
            vec![self.uniform.unwrap_or(default_pt * 8); n]
        };
        let mut edge = i32::from(self.start);
        for &size in &sizes {
            if size <= 0 || size > i32::from(i16::MAX) - edge {
                return Err(invalid_geometry(
                    "use positive sizes within the compact PPT slide anchor",
                ));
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
                    ("columns", Some(Scalar::Int(n))) => x.count = Some(n as usize),
                    ("rows", Some(Scalar::Int(n))) => y.count = Some(n as usize),
                    ("data", Some(Scalar::Text(s))) => data = Some(s.to_owned()),
                    ("colWidths", Some(Scalar::Text(s))) => {
                        x.sizes = Some(super::super::styles::band_sizes(s)?)
                    },
                    ("rowHeights", Some(Scalar::Text(s))) => {
                        y.sizes = Some(super::super::styles::band_sizes(s)?)
                    },
                    (_, Some(Scalar::Length(len))) => {
                        let units = master_from_emu(len.emu(), name)?;
                        let invalid =
                            |_| invalid_geometry("table coordinate exceeds the compact PPT anchor");
                        match name {
                            "x" => x.start = i16::try_from(units).map_err(invalid)?,
                            "y" => y.start = i16::try_from(units).map_err(invalid)?,
                            "width" => x.extent = Some(i32::try_from(units).map_err(invalid)?),
                            "height" => y.extent = Some(i32::try_from(units).map_err(invalid)?),
                            _ => y.uniform = Some(i32::try_from(units).map_err(invalid)?),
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
        DEFAULT_COLUMN_WIDTH_PT,
    )?;
    let heights = y.bands(rows().count(), DEFAULT_ROW_HEIGHT_PT)?;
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
                    .with_property_wire("data"));
            }
            let text = text.trim();
            if !fits(text) {
                return Err(super::text::authored_key(
                    Error::new(
                        Code::UnsupportedProperty,
                        "split PPT cell text longer than 65,534 encoded bytes",
                    )
                    .with_format(FileFormat::Ppt)
                    .with_property_wire("data"),
                    props,
                ));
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
