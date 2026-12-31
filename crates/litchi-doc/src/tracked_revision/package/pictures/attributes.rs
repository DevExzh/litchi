//! Preserve Word's shape records while changing a picture's display properties.
use super::super::{RevisionEditor, SPRM_C_PIC_LOCATION, corrupted, main_drawing, put_u32, u32_at};
use crate::image::PictureFields;
use crate::package::Result;
use crate::shape::FIB_INDEX_DGG_INFO;
use crate::writer::Picture;
use litchi_odraw::{Container, Record, RecordKind as Kind, builder::PropertyBuilder, prop::Props};

fn invalid() -> crate::package::Error {
    corrupted("cannot edit this DOC picture's OfficeArt records independently")
}

// Merge in wire order, retaining the flags and the complex data of every
// unrelated property. Word also writes secondary and tertiary options.
fn attributes(
    owner: &[u8],
    shape: &Container<'_>,
    alt: Option<&str>,
    crop: Option<[i32; 4]>,
    out: &mut Vec<u8>,
) -> Result<()> {
    let opts = shape.find_all(Kind::Opt).map_err(|_| invalid())?;
    let [opt] = opts.as_slice() else {
        return Err(invalid());
    };
    let props = Props::parse(opt, Default::default()).map_err(|_| invalid())?;
    if !props.duplicate_ids().is_empty() {
        return Err(invalid());
    }
    let mut builder = PropertyBuilder::new();
    let mut old = props.iter().peekable();
    for (id, edge) in [(0x100, 1), (0x101, 3), (0x102, 0), (0x103, 2), (0x381, 0)] {
        if (id == 0x381 && alt.is_none()) || (id != 0x381 && crop.is_none()) {
            continue;
        }
        while let Some(p) = old.next_if(|p| p.raw_id() < id) {
            builder.add_preserved(p);
        }
        old.next_if(|p| p.raw_id() == id);
        if id == 0x381 {
            if let Some(text) = alt.filter(|s| !s.is_empty()) {
                let bytes: Vec<_> = text
                    .encode_utf16()
                    .chain([0])
                    .flat_map(u16::to_le_bytes)
                    .collect();
                builder.add_complex(0xc381u16, bytes);
            }
        } else if let Some(edges) = crop
            && edges[edge] != 0
        {
            builder.add_simple(id, edges[edge]);
        }
    }
    for p in old {
        builder.add_preserved(p);
    }
    let pos = opt.data_offset(owner).ok_or_else(invalid)?;
    let start = shape.record().data_offset(owner).ok_or_else(invalid)?;
    let end = start + shape.record().len() as usize;
    out.extend_from_slice(&owner[..pos - 8]);
    builder
        .write(out, Default::default())
        .map_err(|_| invalid())?;
    out.extend_from_slice(&owner[pos + opt.len() as usize..end]);
    let len = u32::try_from(out.len() - start).map_err(|_| invalid())?;
    put_u32(out, start - 4, len)
}

impl RevisionEditor {
    pub(crate) fn update_inline_picture(
        &mut self,
        cp: u32,
        extent: [Option<u16>; 2],
        alt: Option<&str>,
        crop: Option<[i32; 4]>,
        source: Option<&Picture>,
    ) -> Result<bool> {
        let offset = self.picture_location_at_cp(cp)?;
        let data = self.data().get(offset as usize..).ok_or_else(invalid)?;
        let fields = PictureFields::try_parse(data, 0).ok_or_else(invalid)?;
        let block = data.get(..fields.lcb as usize).ok_or_else(invalid)?;
        let pos = match (fields.cb_header, fields.mm) {
            (68, 0x64) => 68,
            (68, 0x66) => 69 + usize::from(*block.get(68).ok_or_else(invalid)?),
            _ => return Err(invalid()),
        };
        let (record, size) =
            Record::parse(block, pos, Default::default()).map_err(|_| invalid())?;
        if record.kind() != Kind::SpContainer {
            return Err(invalid());
        }
        let shape = Container::try_new(record).map_err(|_| invalid())?;
        let tail = &block[pos + size..];
        let mut next = Vec::new();
        if alt.is_some() || crop.is_some() {
            attributes(block, &shape, alt, crop, &mut next)?;
        } else {
            next.extend_from_slice(&block[..pos + size]);
        }
        for (i, dimension) in extent.into_iter().enumerate() {
            if let Some(n) = dimension {
                let at = 28 + i * 2;
                // Word usually leaves the metafile extents at zero for a
                // picture frame. Keep a writer's mirrored goal in sync.
                let ext = 8 + i * 2;
                if next[ext..ext + 2] != [0, 0] && next[ext..ext + 2] == next[at..at + 2] {
                    next[ext..ext + 2].copy_from_slice(&n.to_le_bytes());
                }
                next[at..at + 2].copy_from_slice(&n.to_le_bytes());
                next[at + 4..at + 6].copy_from_slice(&1000u16.to_le_bytes());
            }
        }
        if let Some(picture) = source {
            // A single embedded image follows the shape. Do not discard
            // additional representations or unknown trailing records.
            let (old, n) = Record::parse(tail, 0, Default::default()).map_err(|_| invalid())?;
            if n != tail.len()
                || !(old.raw_kind() == 0xf007
                    || litchi_odraw::image::Blip::from_record(old, Default::default()).is_ok())
            {
                return Err(invalid());
            }
            crate::writer::images::write_bse_with_embedded_blip(
                &mut next,
                picture,
                Default::default(),
            )
            .map_err(|_| invalid())?;
        } else {
            next.extend_from_slice(tail);
        }
        let len = i32::try_from(next.len()).map_err(|_| invalid())?;
        next[..4].copy_from_slice(&len.to_le_bytes());
        if next == block {
            return Ok(false);
        }
        let mut candidate = self.clone();
        candidate.release_picture_block(offset)?;
        let new = u32::try_from(candidate.data().len()).map_err(|_| invalid())?;
        candidate.data_mut().extend_from_slice(&next);
        if new != offset {
            let mut sprm = SPRM_C_PIC_LOCATION.to_le_bytes().to_vec();
            sprm.extend(new.to_le_bytes());
            candidate.stage_character_sprms(cp, cp + 1, &[SPRM_C_PIC_LOCATION], &sprm, false)?;
        }
        candidate.commit()?;
        *self = candidate;
        Ok(true)
    }

    pub(crate) fn describe_floating_picture(&mut self, id: u32, alt: &str) -> Result<()> {
        let wire = self.table_slice(FIB_INDEX_DGG_INFO)?.ok_or_else(invalid)?;
        let drawing = main_drawing(wire)?;
        let mut matches = drawing.shapes.iter().filter(|s| s.id() == id);
        let shape = matches.next().ok_or_else(invalid)?;
        if matches.next().is_some() {
            return Err(invalid());
        }
        let (dg, _) = Record::parse(drawing.bytes, 0, Default::default()).map_err(|_| invalid())?;
        let group = Container::try_new(dg.clone())
            .and_then(|c| c.find(Kind::SpgrContainer))
            .map_err(|_| invalid())?
            .ok_or_else(invalid)?;
        let mut bytes = Vec::new();
        attributes(wire, shape.container(), Some(alt), None, &mut bytes)?;
        let record = shape.container().record();
        let end = record.data_offset(wire).ok_or_else(invalid)? + record.len() as usize;
        let delta = i32::try_from(bytes.len() as i64 - end as i64).map_err(|_| invalid())?;
        // The DggContainer precedes the story drawings as a sibling.
        // Only this story drawing and its group contain the changed shape.
        for parent in [group, dg] {
            let at = parent.data_offset(wire).ok_or_else(invalid)? - 4;
            let size = u32_at(wire, at)?
                .checked_add_signed(delta)
                .ok_or_else(invalid)?;
            put_u32(&mut bytes, at, size)?;
        }
        bytes.extend_from_slice(&wire[end..]);
        self.publish_table(FIB_INDEX_DGG_INFO, &bytes)
    }
}

impl RevisionEditor {
    /// Only the top-level picture of a unique main-story anchor can be
    /// detached. A member of a group has no marker of its own.
    pub(crate) fn owns_picture(&self, cp: u32, shape: Option<u32>) -> Result<bool> {
        let Some(end) = cp.checked_add(1) else {
            return Ok(false);
        };
        let marker = self.decode_text_range(cp, end)?;
        if let Some(id) = shape {
            if marker != "\x08" || cp >= self.main_ccp {
                return Ok(false);
            }
            let Some(table) = self.cp_tables.iter().find(|t| t.index == 40) else {
                return Ok(false);
            };
            let mut anchors = table
                .cps
                .iter()
                .zip(table.records.chunks_exact(26))
                .filter(|(at, _)| **at == cp);
            let Some((_, record)) = anchors.next() else {
                return Ok(false);
            };
            if anchors.next().is_some() || u32_at(record, 0)? != id {
                return Ok(false);
            }
            let wire = self.table_slice(FIB_INDEX_DGG_INFO)?.ok_or_else(invalid)?;
            let drawing = main_drawing(wire)?;
            return Ok(drawing
                .shapes
                .iter()
                .any(|s| s.id() == id && super::super::picture_pib(s).is_ok()));
        }
        if marker != "\x01" || self.is_object_preview(cp)? || self.is_field_data(cp)? {
            return Ok(false);
        }
        let offset = self.picture_location_at_cp(cp)?;
        Ok(crate::Image::new(offset)
            .data(self.data(), &self.word)
            .is_ok())
    }
}
