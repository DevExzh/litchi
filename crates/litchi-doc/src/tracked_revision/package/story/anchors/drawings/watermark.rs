//! Add WordArt to the header drawing without rebuilding existing shapes.
use super::super::super::super::{optional_drawing, properties::insert_entry};
use super::super::super::{StorySlot::Header, StoryText};
use super::{
    CpTable, FIB_INDEX_DGG_INFO, K, Record, Result, RevisionEditor, Splices, adjust, child,
    invalid, put_u32, u32_at,
};
use crate::parts::spa::{FIB_INDEX_PLC_SPA_HDR, SPA_LEN};
use crate::shape::{WatermarkUpdate, turned};
use crate::writer::images::{
    build_dgg_info, empty_header_drawing, write_opt_record, write_record_header,
};
use litchi_odraw::{Container, builder::PropertyBuilder};

impl RevisionEditor {
    /// Insert backwards so each cut still uses the source story coordinates.
    /// Empty slots after the first section keep inheriting their headers.
    pub(crate) fn insert_watermark(
        &mut self,
        work: &mut Splices,
        slots: &[usize],
        mark: &WatermarkUpdate,
    ) -> Result<()> {
        let (origin, _) = self.story_range(Header as usize)?;
        let mut anchor = StoryText::default();
        let mut special = crate::sprm_operations::SPRM_C_F_SPEC.to_le_bytes().to_vec();
        special.push(1);
        anchor.text("\u{8}", &special);
        let mut empty = anchor.clone();
        for _ in 0..2 {
            empty.paragraph(&[], &[0, 0])?;
        }
        for &slot in slots.iter().rev() {
            let bounds = &work
                .tables
                .iter()
                .find(|t| t.index == super::super::super::PLCFHDD)
                .ok_or_else(invalid)?
                .cps;
            let at = origin.checked_add(bounds[slot]).ok_or_else(invalid)?;
            let content = if bounds[slot] == bounds[slot + 1] {
                &empty
            } else {
                &anchor
            };
            self.splice_story(work, Header, slot, (at, at), content)?;
        }
        let bounds = &work
            .tables
            .iter()
            .find(|t| t.index == super::super::super::PLCFHDD)
            .ok_or_else(invalid)?
            .cps;
        let cps: Vec<_> = slots.iter().map(|&slot| bounds[slot]).collect();
        let index = FIB_INDEX_PLC_SPA_HDR;
        if !work.tables.iter().any(|t| t.index == index) {
            let terminal = self.story_range(Header as usize)?.1 - origin;
            work.tables.push(CpTable {
                index,
                cps: vec![terminal],
                records: Vec::new(),
            });
        }
        let spa = work
            .tables
            .iter_mut()
            .find(|t| t.index == index)
            .ok_or_else(invalid)?;
        let mut bytes = match self.table_slice(FIB_INDEX_DGG_INFO)? {
            Some(data) => data.to_vec(),
            None => build_dgg_info(&[], &[], 0, Default::default()).map_err(|_| invalid())?,
        };
        let first = reserve(&mut bytes, cps.len())?;
        for (i, &cp) in cps.iter().enumerate() {
            let mut row = [0; SPA_LEN];
            put_u32(&mut row, 0, first + i as u32)?;
            let w = mark.width.unwrap_or(8798);
            let h = mark.height.unwrap_or(4399);
            let (x, w, h) = if turned(mark.rotation.unwrap_or(315 << 16)) {
                ((w - h) / 2, h, w)
            } else {
                (0, w, h)
            };
            for (dst, v) in row[4..20].chunks_exact_mut(4).zip([x, -x, x + w, h - x]) {
                dst.copy_from_slice(&v.to_le_bytes());
            }
            // Word's centered, behind-text, non-wrapping header WordArt.
            row[20..22].copy_from_slice(&0x4061u16.to_le_bytes());
            insert_entry(spa, cp, &row)?;
        }
        append(&mut bytes, spa, first, mark)?;
        work.blocks.push((FIB_INDEX_DGG_INFO, bytes));
        Ok(())
    }
}

/// Append whole ID clusters so no ID in an existing drawing is reused.
fn reserve(bytes: &mut Vec<u8>, count: usize) -> Result<u32> {
    let (dgg, _) = Record::parse(bytes, 0, Default::default()).map_err(|_| invalid())?;
    let group = child(&dgg, K::Dgg)?;
    let meta = group.data_offset(bytes).ok_or_else(invalid)?;
    let clusters = group.data().get(16..).ok_or_else(invalid)?;
    let next = u32::try_from(clusters.len() / 8 + 1).map_err(|_| invalid())?;
    let base = next.checked_mul(1024).ok_or_else(invalid)?;
    // Word can reserve the first few IDs of the next cluster even
    // when it has removed the last header shape.
    let reserved = if clusters.is_empty() {
        0
    } else {
        u32_at(bytes, meta)?.saturating_sub(base)
    };
    if !clusters.len().is_multiple_of(8) || u32_at(bytes, meta + 4)? != next || reserved >= 1024 {
        return Err(invalid());
    }
    let header = optional_drawing(bytes, true)?;
    let new = u32::from(header.is_none());
    let drawing = match header {
        Some(wire) => {
            let (dg, _) = Record::parse(wire, 0, Default::default()).map_err(|_| invalid())?;
            child(&dg, K::Dg)?.instance()
        },
        None => {
            if clusters
                .chunks_exact(8)
                .any(|c| c[..4] == 1u32.to_le_bytes())
            {
                2
            } else {
                1
            }
        },
    };
    let at = meta + group.len() as usize;
    let total = u32::try_from(count).map_err(|_| invalid())? + new;
    let span = total + reserved;
    let max = base.checked_add(span).ok_or_else(invalid)?;
    let mut entries = Vec::new();
    for start in (0..span).step_by(1024) {
        entries.extend_from_slice(&u32::from(drawing).to_le_bytes());
        entries.extend_from_slice(&(span - start).min(1024).to_le_bytes());
    }
    adjust(bytes, 4, entries.len() as i32)?;
    adjust(bytes, meta - 4, entries.len() as i32)?;
    put_u32(bytes, meta, max)?;
    adjust(bytes, meta + 4, span.div_ceil(1024) as i32)?;
    adjust(bytes, meta + 8, total as i32)?;
    adjust(bytes, meta + 12, new as i32)?;
    bytes.splice(at..at, entries);
    if new != 0 {
        empty_header_drawing(bytes, drawing, base + reserved);
    }
    Ok(base + reserved + new)
}

fn append(bytes: &mut Vec<u8>, spa: &CpTable, first: u32, mark: &WatermarkUpdate) -> Result<()> {
    let wire = optional_drawing(bytes, true)?.ok_or_else(invalid)?;
    let (dg, _) = Record::parse(wire, 0, Default::default()).map_err(|_| invalid())?;
    let group = child(&dg, K::SpgrContainer)?;
    let header = child(&dg, K::Dg)?;
    if header.len() != 8 {
        return Err(invalid());
    }
    let info = header.data_offset(bytes).ok_or_else(invalid)?;
    let outer = dg.data_offset(bytes).ok_or_else(invalid)?;
    let inner = group.data_offset(bytes).ok_or_else(invalid)?;
    let insert = inner + group.len() as usize;
    let mut new = Vec::new();
    let mut old = std::collections::HashMap::new();
    let mut count = 0;
    for (i, row) in spa.records.chunks_exact(SPA_LEN).enumerate() {
        let id = u32_at(row, 0)?;
        if id < first {
            old.insert(id, i as u32);
        } else {
            if id != first + count {
                return Err(invalid());
            }
            count += 1;
            shape(&mut new, id, i as u32, mark)?;
        }
    }
    let mut patches = Vec::new();
    if !old.is_empty() {
        for item in Container::try_new(group).map_err(|_| invalid())?.children() {
            let record = item.map_err(|_| invalid())?;
            let shape = if record.kind() == K::SpgrContainer {
                child(&record, K::SpContainer)?
            } else if record.kind() == K::SpContainer {
                record
            } else {
                continue;
            };
            let id = u32_at(child(&shape, K::Sp)?.data(), 0)?;
            if let Some(index) = old.remove(&id)
                && let Some(anchor) = Container::try_new(shape)
                    .and_then(|c| c.find(K::ClientAnchor))
                    .map_err(|_| invalid())?
            {
                if anchor.len() != 4 {
                    return Err(invalid());
                }
                patches.push((anchor.data_offset(bytes).ok_or_else(invalid)?, index));
            }
        }
        if !old.is_empty() {
            return Err(invalid());
        }
    }
    for (at, n) in patches {
        put_u32(bytes, at, n)?;
    }
    adjust(bytes, info, count as i32)?;
    put_u32(bytes, info + 4, first + count - 1)?;
    for at in [outer, inner] {
        adjust(bytes, at - 4, new.len() as i32)?;
    }
    bytes.splice(insert..insert, new);
    Ok(())
}

fn shape(out: &mut Vec<u8>, id: u32, index: u32, mark: &WatermarkUpdate) -> Result<()> {
    let start = out.len();
    write_record_header(out, 15, 0, K::SpContainer.raw(), 0);
    write_record_header(out, 2, 136, K::Sp.raw(), 8);
    out.extend_from_slice(&id.to_le_bytes());
    out.extend_from_slice(&0xa00u32.to_le_bytes());
    let (r, g, b) = mark.color.unwrap_or((192, 192, 192));
    let mut p = PropertyBuilder::new();
    let string = |s: &str| {
        s.encode_utf16()
            .chain([0])
            .flat_map(u16::to_le_bytes)
            .collect::<Vec<_>>()
    };
    p.add_simple(4, mark.rotation.unwrap_or(315 << 16));
    p.add_complex(0xc0c0, string(mark.text.as_deref().ok_or_else(invalid)?));
    p.add_simple(0xc3, mark.size.unwrap_or(1 << 16));
    p.add_complex(0xc0c5, string(mark.font.as_deref().unwrap_or("Cambria")));
    p.add_simple(0xff, 0x44004400);
    p.add_simple(0x181, i32::from_le_bytes([r, g, b, 0]));
    p.add_simple(0x182, mark.opacity.unwrap_or(32768));
    p.add_simple(0x1ff, 0x80000);
    p.add_complex(0xc380, string(&format!("PowerPlusWaterMarkObject{id}")));
    p.add_simple(0x3bf, 0x200020);
    p.write(out, Default::default()).map_err(|_| invalid())?;
    // Word's tertiary positioning properties center both axes at the margins.
    let opt = out.len();
    write_opt_record(
        out,
        &[
            (0x38f, 2),
            (0x390, 0),
            (0x391, 2),
            (0x392, 0),
            (0x3bf, 0x80000000),
            (0x53f, 0x10000),
        ],
    );
    out[opt + 2..opt + 4].copy_from_slice(&K::TertiaryOpt.raw().to_le_bytes());
    for (kind, value) in [(K::ClientAnchor, index), (K::ClientData, 1)] {
        write_record_header(out, 0, 0, kind.raw(), 4);
        out.extend_from_slice(&value.to_le_bytes());
    }
    let len = (out.len() - start - 8) as u32;
    put_u32(out, start + 4, len)
}
