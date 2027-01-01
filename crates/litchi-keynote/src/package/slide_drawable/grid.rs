//! Keep table row heights and column widths in step with a frame resize.
//! The visible grid can differ from the saved drawable bounds. Scale each
//! changed axis by its own measured total, including implicit dimensions.

use super::super::structure::wire::{FIXED64, Fields};
use super::super::structure::{StructureError, workspace::Workspace};
use super::inventory::{Objects, TABLE, references, unique_message};
use super::{Edit, Error, Geometry, Refusal, Unsupported, lift, replace_message_payload};
use litchi_iwa_common::WireLimits;
use litchi_iwa_table::structure::{Working, collect::Census};

const MODEL: u32 = 6001;
const BUCKET: u32 = 6006;
const INVALID: StructureError = StructureError::Unexpected("table dimensions");

#[derive(Clone)]
pub(super) struct Grid {
    model: u64,
    rows: Vec<u64>,
    column: u64,
    width: bool,
    height: bool,
}

impl Edit<'_> {
    pub(super) fn grid(&mut self, info: u64, from: Geometry, to: Geometry) -> Result<Grid, Error> {
        let wire = self
            .source
            .semantic_wire_limits()
            .map_err(|_| Error::InvalidSource)?;
        let read = |id, kind| {
            let object = self.source.object(id).ok_or(INVALID)?;
            Fields::parse(unique_message(object, kind)?.1, wire)
        };
        let parse = || {
            let info = read(info, TABLE)?;
            let [model] = references(&info, 2, wire)?[..] else {
                return Err(INVALID);
            };
            let fields = read(model, MODEL)?;
            let storage = Fields::parse(fields.unique(4)?.ok_or(INVALID)?.message()?, wire)?;
            let directory = Fields::parse(storage.unique(1)?.ok_or(INVALID)?.message()?, wire)?;
            let rows = references(&directory, 2, wire)?;
            let [column] = references(&storage, 2, wire)?[..] else {
                return Err(INVALID);
            };
            Ok(Grid {
                model,
                rows,
                column,
                width: from.width != to.width,
                height: from.height != to.height,
            })
        };
        let grid = parse().map_err(lift)?;
        if self.owners.is_none() {
            self.owners = Some(
                Working::new(self.source)
                    .and_then(|w| Census::new(&w))
                    .map_err(super::table::table_fault)?,
            );
        }
        let owners = self.owners.as_ref().ok_or(Error::InvalidSource)?;
        let mut seen = std::collections::BTreeSet::from([grid.column]);
        if owners.referrers(grid.model) != [info]
            || grid.rows.iter().any(|id| !seen.insert(*id))
            || seen.iter().any(|id| owners.referrers(*id) != [grid.model])
        {
            return Err(Refusal::Unsupported {
                reason: Unsupported::TableStorage,
            }
            .into());
        }
        Ok(grid)
    }
}

impl Grid {
    fn axes(&self, target: Geometry) -> [(u32, bool, f32, &[u64]); 2] {
        [
            (16, self.height, target.height, &self.rows),
            (
                17,
                self.width,
                target.width,
                std::slice::from_ref(&self.column),
            ),
        ]
    }

    pub(super) fn verify(
        &self,
        source: &dyn Objects,
        wire: WireLimits,
        frame: Geometry,
    ) -> Result<(), Error> {
        let model = source.get(self.model).ok_or(Error::Verification)?;
        let fields =
            Fields::parse(unique_message(model, MODEL).map_err(lift)?.1, wire).map_err(lift)?;
        for (tag, changed, expected, buckets) in self.axes(frame) {
            if changed {
                let (total, _, _) = measure(source, wire, &fields, tag, buckets).map_err(lift)?;
                if (total - f64::from(expected)).abs() > f64::from(expected * f32::EPSILON) {
                    return Err(Error::Verification);
                }
            }
        }
        Ok(())
    }

    pub(super) fn resize(
        &self,
        work: &mut Workspace<'_>,
        to: Geometry,
    ) -> Result<(), StructureError> {
        let wire = work.wire;
        let mut model = Fields::parse(work.payload(self.model, MODEL)?, wire)?;
        let mut changed_default = false;
        for (tag, changed, new, buckets) in self.axes(to) {
            if !changed {
                continue;
            }
            let (total, default, explicit) = measure(work, wire, &model, tag, buckets)?;
            let scale = f64::from(new) / total;
            if !scale.is_finite() || scale <= 0.0 {
                return Err(INVALID);
            }
            if let Some(size) = default {
                model.set_double(tag, positive(size * scale)?);
                changed_default = true;
            }
            if explicit != 0 {
                for &id in buckets {
                    let mut bucket = Fields::parse(work.payload(id, BUCKET)?, wire)?;
                    bucket.edit_messages(2, wire, &mut |entry| {
                        if let Some(size) = override_size(entry)? {
                            let scaled = (f64::from(size) * scale) as f32;
                            if !scaled.is_finite() || scaled <= 0.0 {
                                return Err(INVALID);
                            }
                            entry.set_float(2, scaled);
                        }
                        Ok(())
                    })?;
                    replace_message_payload(work, id, BUCKET, bucket.encode())?;
                }
            }
        }
        if changed_default {
            replace_message_payload(work, self.model, MODEL, model.encode())?;
        }
        Ok(())
    }
}

// A zero size in a populated header selects the model default.
fn override_size(entry: &Fields) -> Result<Option<f32>, StructureError> {
    Ok(entry
        .unique(2)?
        .map(|size| size.float())
        .transpose()?
        .filter(|size| size.to_bits() != 0))
}

fn positive(size: f64) -> Result<f64, StructureError> {
    if size.is_finite() && size > 0.0 {
        Ok(size)
    } else {
        Err(INVALID)
    }
}

/// The aggregate size, the default used by implicit entries, and the number of overrides.
fn measure(
    source: &dyn Objects,
    wire: WireLimits,
    model: &Fields,
    tag: u32,
    buckets: &[u64],
) -> Result<(f64, Option<f64>, u64), StructureError> {
    let count = model.unique(tag - 10)?.ok_or(INVALID)?.varint()?;
    let mut total = 0.0;
    let mut indices = std::collections::BTreeSet::new();
    let mut explicit = 0;
    for &id in buckets {
        let bucket = Fields::parse(
            unique_message(source.get(id).ok_or(INVALID)?, BUCKET)?.1,
            wire,
        )?;
        for field in bucket.all(2) {
            let entry = Fields::parse(field.message()?, wire)?;
            let index = entry.unique(1)?.ok_or(INVALID)?.varint()?;
            if index >= count || !indices.insert(index) {
                return Err(INVALID);
            }
            if let Some(size) = override_size(&entry)? {
                total += positive(f64::from(size))?;
                explicit += 1;
            }
        }
    }
    let default = if explicit < count {
        let field = model.unique(tag)?.ok_or(INVALID)?;
        if field.wire_type != FIXED64 {
            return Err(INVALID);
        }
        let size = f64::from_le_bytes(field.payload().try_into().map_err(|_| INVALID)?);
        total += positive(size)? * (count - explicit) as f64;
        Some(size)
    } else {
        None
    };

    Ok((positive(total)?, default, explicit))
}
