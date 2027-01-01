//! The SPA table and OfficeArt client anchors refer to one another by
//! shape ID and ordinal respectively. Preserve drawing order (z-order).
use super::super::super::{picture_pib, story_drawing};
mod watermark;
use super::{CpTable, Entry, Result, RevisionEditor, Splices, corrupted, put_u32, u32_at};
use crate::shape::FIB_INDEX_DGG_INFO;
use litchi_odraw::{Container, Record, RecordKind as K, image, shape::Flags};
use std::collections::HashMap;

fn invalid() -> crate::package::Error {
    corrupted("cannot detach this drawing from its dependent records")
}

fn child<'a>(rec: &Record<'a>, kind: K) -> Result<Record<'a>> {
    Container::try_new(rec.clone())
        .and_then(|c| c.find(kind))
        .map_err(|_| invalid())?
        .ok_or_else(invalid)
}

fn adjust(data: &mut [u8], offset: usize, change: i32) -> Result<()> {
    let old = u32_at(data, offset)?;
    put_u32(
        data,
        offset,
        old.checked_add_signed(change).ok_or_else(invalid)?,
    )
}

impl RevisionEditor {
    /// First detach the drawing records and remap the surviving client
    /// anchors, then splice the corresponding marker characters from the end.
    pub(crate) fn remove_watermarks(
        &mut self,
        work: &mut Splices,
        marks: &[crate::shape::Watermark],
    ) -> Result<()> {
        use super::super::{StorySlot::Header, StoryText};
        use crate::parts::spa::{FIB_INDEX_PLC_SPA_HDR, SPA_LEN};
        let old = super::super::super::parse_cp_table(
            &self.word,
            &self.table,
            FIB_INDEX_PLC_SPA_HDR,
            SPA_LEN,
        )?
        .ok_or_else(invalid)?;
        let mut kept = CpTable {
            index: old.index,
            records: Vec::new(),
            cps: Vec::new(),
        };
        let mut order = Vec::new();
        let mut targets = marks.iter().peekable();
        for (index, record) in old.records.chunks_exact(SPA_LEN).enumerate() {
            let at = old.cps[index];
            if let Some(mark) = targets.next_if(|m| m.anchor.cp == at) {
                if mark.anchor.spa.shape_id != u32_at(record, 0)? {
                    return Err(invalid());
                }
            } else {
                kept.cps.push(at);
                kept.records.extend_from_slice(record);
                order.push(Entry {
                    index,
                    at,
                    duplicate: false,
                });
            }
        }
        if targets.next().is_some() {
            return Err(invalid());
        }
        kept.cps.push(*old.cps.last().ok_or_else(invalid)?);
        self.carry_drawings(work, &old, &order, &mut kept.records)?;
        work.tables.push(kept);
        let (origin, limit) = self.story_range(Header as usize)?;
        let bounds = self.story_bounds(Header)?;
        for mark in marks.iter().rev() {
            let cp = mark.anchor.cp;
            let part = bounds
                .partition_point(|&b| b <= cp)
                .checked_sub(1)
                .ok_or_else(invalid)?;
            let start = origin
                .checked_add(cp)
                .filter(|&at| at < limit)
                .ok_or_else(invalid)?;
            if self.decode_text_range(start, start + 1)? != "\x08"
                || self.is_inside_field(Header, start)?
            {
                return Err(invalid());
            }
            self.splice_checked(
                work,
                Header,
                part,
                (start, start + 1),
                &StoryText::default(),
            )?;
        }
        Ok(())
    }

    pub(super) fn carry_drawings(
        &self,
        work: &mut Splices,
        old: &CpTable,
        order: &[Entry],
        spa: &mut [u8],
    ) -> Result<()> {
        let count = old.cps.len() - 1;
        if count == order.len() && order.iter().enumerate().all(|(i, e)| i == e.index) {
            return Ok(());
        }
        let source = self.table_slice(FIB_INDEX_DGG_INFO)?.ok_or_else(invalid)?;
        let header_story = old.index == crate::parts::spa::FIB_INDEX_PLC_SPA_HDR;
        let view = if header_story {
            super::super::super::watermark::removal_view(source)?
        } else {
            std::borrow::Cow::Borrowed(source)
        };
        let wire = view.as_ref();
        let drawing = story_drawing(wire, header_story)?;
        let mut bytes = source.to_vec();
        let (dgg, size) = Record::parse(wire, 0, Default::default()).map_err(|_| invalid())?;
        let (dg, _) = Record::parse(drawing.bytes, 0, Default::default()).map_err(|_| invalid())?;
        let offset = |r: &Record<'_>| r.data_offset(wire).ok_or_else(invalid);
        let root = child(&dg, K::SpgrContainer)?;
        let group = child(&dgg, K::Dgg)?;
        let header = child(&dg, K::Dg)?;
        let meta = offset(&group)?;
        let info = offset(&header)?;
        if group.len() < 16 || header.len() != 8 {
            return Err(invalid());
        }
        let mut shapes = HashMap::new();
        for shape in &drawing.shapes {
            if shapes.insert(shape.id(), shape).is_some() {
                return Err(invalid());
            }
        }
        let mut edits = Vec::new();
        let mut kept = vec![false; count];
        for (i, e) in order.iter().enumerate() {
            if !e.duplicate {
                kept[e.index] = true;
            }
            let shape = shapes
                .get(&u32_at(&old.records, e.index * 26)?)
                .ok_or_else(invalid)?;
            if header_story && shape.client_anchor().is_none() {
                continue;
            }
            let anchor = shape
                .client_anchor()
                .filter(|r| r.len() == 4)
                .ok_or_else(invalid)?;
            let at = offset(anchor)?;
            if !e.duplicate {
                put_u32(&mut bytes, at, i as u32)?;
            } else {
                edits.push((e.index, Some(i)));
            }
        }
        for (i, survives) in kept.iter().enumerate() {
            if !survives {
                edits.push((i, None));
            }
        }
        let mut changes = Vec::new();
        let mut entries = Vec::new();
        let mut store_end = 0;
        for (index, copy) in edits {
            let shape = shapes
                .get(&u32_at(&old.records, index * 26)?)
                .ok_or_else(invalid)?;
            if shape
                .flags()
                .intersects(Flags::OLE_SHAPE | Flags::CONNECTOR | Flags::GROUP)
                || shape.textbox().is_some()
                || !shape.children().is_empty()
                || child(&dg, K::SolverContainer).is_ok()
            {
                return Err(invalid());
            }
            let rec = shape.container().record();
            let start = offset(rec)? - 8;
            let end = start + 8 + rec.len() as usize;
            if start < offset(&root)? || end > offset(&root)? + root.len() as usize {
                return Err(invalid());
            }
            let mut copied_pib = None;
            let delta = if copy.is_some() { 1 } else { -1 };
            if shape
                .props()
                .prop(litchi_odraw::prop::Id::BlipToDisplay)
                .is_some()
            {
                let id = image::Id::new(picture_pib(shape)?).map_err(|_| invalid())?;
                let store = image::store(&wire[..size], Default::default())
                    .map_err(|_| invalid())?
                    .ok_or_else(invalid)?;
                let Some(image::Block::Entry(entry)) = store.get(id).map_err(|_| invalid())? else {
                    return Err(invalid());
                };
                let data = offset(entry.record())?;
                if copy.is_some() {
                    // Clone the FBSE, including its delay offset. Replacing
                    // either image appends a BLIP and redirects only its FBSE.
                    let store_at = offset(store.record())?;
                    let count = super::super::super::u16_at(&bytes, store_at - 8)? >> 4;
                    if count >= 0xfff {
                        return Err(invalid());
                    }
                    let from = entries.len();
                    entries
                        .extend_from_slice(&wire[data - 8..data + entry.record().len() as usize]);
                    put_u32(&mut entries, from + 8 + 24, 1)?;
                    store_end = store_at + store.record().len() as usize;
                    let added = i32::try_from(entries.len() - from).map_err(|_| invalid())?;
                    adjust(&mut bytes, 4, added)?;
                    adjust(&mut bytes, store_at - 4, added)?;
                    // The store's recInstance holds the count above recVer.
                    adjust(&mut bytes, store_at - 8, 16)?;
                    let opt = child(rec, K::Opt)?;
                    let slot = opt
                        .data()
                        .chunks_exact(6)
                        .take(usize::from(opt.instance()))
                        .position(|p| p[..2] == [4, 0x41])
                        .ok_or_else(invalid)?;
                    copied_pib = Some((offset(&opt)? - start + slot * 6 + 2, u32::from(count) + 1));
                } else {
                    adjust(&mut bytes, data + 24, -1)?;
                }
            }
            adjust(&mut bytes, meta + 8, delta)?;
            adjust(&mut bytes, info, delta)?;
            for r in [&root, &dg] {
                adjust(&mut bytes, offset(r)? - 4, delta * (end - start) as i32)?;
            }
            if let Some(i) = copy {
                let mut block = wire[start..end].to_vec();
                if let Some((at, pib)) = copied_pib {
                    put_u32(&mut block, at, pib)?;
                }
                let fsp = child(rec, K::Sp)?;
                if fsp.len() != 8 {
                    return Err(invalid());
                }
                // Allocate from the drawing's next free cluster slot.
                let mut id = None;
                for (n, c) in group.data()[16..].chunks_exact(8).enumerate() {
                    let slot = meta + 20 + 8 * n;
                    let used = u32_at(&bytes, slot)?;
                    if u32_at(c, 0)? == u32::from(header.instance()) && used < 1024 {
                        let fresh = ((n + 1) as u32) * 1024 + used;
                        if shapes.contains_key(&fresh) {
                            return Err(invalid());
                        }
                        adjust(&mut bytes, slot, 1)?;
                        id = Some(fresh);
                        break;
                    }
                }
                let id = id.ok_or_else(invalid)?;
                let highest = u32_at(&bytes, meta)?.max(id + 1);
                put_u32(&mut bytes, meta, highest)?;
                put_u32(&mut bytes, info + 4, id)?;
                put_u32(&mut block, offset(&fsp)? - start, id)?;
                put_u32(
                    &mut block,
                    offset(shape.client_anchor().ok_or_else(invalid)?)? - start,
                    i as u32,
                )?;
                put_u32(spa, i * 26, id)?;
                changes.push((end, end, block));
            } else {
                changes.push((start, end, Vec::new()));
            }
        }
        changes.sort_unstable_by_key(|e| e.0);
        for (a, b, replacement) in changes.into_iter().rev() {
            bytes.splice(a..b, replacement);
        }
        if !entries.is_empty() {
            bytes.splice(store_end..store_end, entries);
        }
        work.blocks.push((FIB_INDEX_DGG_INFO, bytes));
        Ok(())
    }
}
