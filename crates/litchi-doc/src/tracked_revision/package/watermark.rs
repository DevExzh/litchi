//! Join the header drawing to the SPA by shape ID. Drawing order is z-order.
use super::{Result, RevisionEditor, corrupted, drawing_bytes, put_u32, u32_at};
use crate::parts::spa::ShapeAnchor;
use crate::shape::{FIB_INDEX_DGG_INFO, Watermark, WatermarkUpdate};
use litchi_odraw::{
    Container, Record, RecordKind as K,
    builder::PropertyBuilder,
    prop::{Id, Props},
};
use std::{borrow::Cow, collections::HashMap};

// Some producers supply only a SPA, omitting the redundant ClientAnchor
// ordinal even when fHaveAnchor is set. Use the SPA's shape ID in both forms.
fn header_group(wire: &[u8]) -> Result<(Record<'_>, Container<'_>)> {
    let bytes = drawing_bytes(wire, true)?;
    let (dg, _) = Record::parse(bytes, 0, Default::default()).map_err(|_| invalid())?;
    let group = Container::try_new(dg.clone())
        .and_then(|c| c.find(K::SpgrContainer))
        .map_err(|_| invalid())?
        .ok_or_else(invalid)?;
    Ok((dg, Container::try_new(group).map_err(|_| invalid())?))
}

pub(crate) fn header_watermarks(
    wire: &[u8],
    anchors: &[ShapeAnchor],
    header: &dyn Fn(u32) -> bool,
) -> Result<Vec<Watermark>> {
    let drawing = drawing_bytes(wire, true)?;
    let mut shapes = HashMap::new();
    let limits = litchi_odraw::Limits::default();
    for record in litchi_odraw::Parser::new(drawing, limits)
        .shapes(limits)
        .map_err(|_| invalid())?
    {
        let (id, atom) = crate::image::shape_identity(&record).map_err(corrupted)?;
        if shapes.insert(id, (record, atom.instance())).is_some() {
            return Err(corrupted("duplicate header shape ID"));
        }
    }
    let mut marks = Vec::new();
    for a in anchors {
        let (record, native) = shapes
            .remove(&a.spa.shape_id)
            .ok_or_else(|| corrupted("missing or repeated shape ID in the header anchor table"))?;
        if !header(a.cp) {
            continue;
        }
        let shape = Container::try_new(record).map_err(|_| invalid())?;
        let props = Props::from_container(&shape, Default::default()).map_err(|_| invalid())?;
        if let Some(mark) = Watermark::read(&props, native, *a) {
            marks.push(mark);
        }
    }
    Ok(marks)
}

/// The generic shape reader expects fHaveAnchor to describe a record
/// inside the shape. In some DOC producers it describes only the SPA.
/// Adjust the parser's view, keeping the original flags in the output.
pub(super) fn removal_view(wire: &[u8]) -> Result<Cow<'_, [u8]>> {
    use litchi_odraw::shape::Flags;
    let (_, group) = header_group(wire)?;
    let mut view = Cow::Borrowed(wire);
    for record in group.children() {
        let record = record.map_err(|_| invalid())?;
        if record.kind() != K::SpContainer {
            continue;
        }
        let shape = Container::try_new(record).map_err(|_| invalid())?;
        if shape
            .find(K::ClientAnchor)
            .map_err(|_| invalid())?
            .is_none()
        {
            let (_, atom) = crate::image::shape_identity(shape.record()).map_err(corrupted)?;
            let flags = u32_at(atom.data(), 4)?;
            if flags & Flags::HAVE_ANCHOR.bits() != 0 {
                let pos = atom.data_offset(wire).ok_or_else(invalid)? + 4;
                put_u32(view.to_mut(), pos, flags & !Flags::HAVE_ANCHOR.bits())?;
            }
        }
    }
    Ok(view)
}

fn invalid() -> crate::package::Error {
    corrupted("cannot edit the properties of this header drawing independently")
}

impl RevisionEditor {
    pub(crate) fn update_watermarks(
        &mut self,
        marks: &[Watermark],
        update: &WatermarkUpdate,
    ) -> Result<bool> {
        let wire = self.table_slice(FIB_INDEX_DGG_INFO)?.ok_or_else(invalid)?;
        let (dg, group) = header_group(wire)?;
        let mut selected: HashMap<_, _> =
            marks.iter().map(|m| (m.anchor.spa.shape_id, m)).collect();
        let mut bytes = Vec::new();
        let mut cursor = 0;
        let offset = |rec: &Record<'_>| rec.data_offset(wire).ok_or_else(invalid);
        for record in group.children() {
            let record = record.map_err(|_| invalid())?;
            if record.kind() != K::SpContainer {
                continue;
            }
            let (id, _) = crate::image::shape_identity(&record).map_err(corrupted)?;
            let Some(mark) = selected.remove(&id) else {
                continue;
            };
            let shape = Container::try_new(record).map_err(|_| invalid())?;
            let opts = shape.find_all(K::Opt).map_err(|_| invalid())?;
            let [opt] = opts.as_slice() else {
                return Err(invalid());
            };
            let props = Props::parse(opt, Default::default()).map_err(|_| invalid())?;
            let Some(builder) = merge(&props, opt, mark, update)? else {
                continue;
            };
            let at = offset(opt)? - 8;
            let start = offset(shape.record())?;
            bytes.extend_from_slice(wire.get(cursor..at).ok_or_else(invalid)?);
            let len_at = bytes.len() - (at - start) - 4;
            let before = bytes.len();
            builder
                .write(&mut bytes, Default::default())
                .map_err(|_| invalid())?;
            let length = shape
                .record()
                .len()
                .checked_sub(opt.len() + 8)
                .and_then(|n| n.checked_add(u32::try_from(bytes.len() - before).ok()?))
                .ok_or_else(invalid)?;
            put_u32(&mut bytes, len_at, length)?;
            cursor = offset(opt)? + opt.len() as usize;
        }
        if !selected.is_empty() {
            return Err(invalid());
        }
        let changed = |m: &&Watermark| {
            update
                .rotation
                .is_some_and(|r| crate::shape::turned(m.rotation) != crate::shape::turned(r))
                || update
                    .width
                    .is_some_and(|w| m.extent().map(|e| e.0) != Some(w))
                || update
                    .height
                    .is_some_and(|h| m.extent().map(|e| e.1) != Some(h))
        };
        let mut changed = marks.iter().filter(changed).peekable();
        if cursor == 0 && changed.peek().is_none() {
            return Ok(false);
        }
        let mut candidate = self.clone();
        if changed.peek().is_some() {
            update_anchors(&mut candidate, changed, update)?;
        }
        if cursor == 0 {
            candidate.commit()?;
            *self = candidate;
            return Ok(true);
        }
        bytes.extend_from_slice(&wire[cursor..]);
        let delta = i32::try_from(bytes.len() as i64 - wire.len() as i64).map_err(|_| invalid())?;
        for parent in [group.record(), &dg] {
            let slot = offset(parent)? - 4;
            put_u32(
                &mut bytes,
                slot,
                u32_at(wire, slot)?
                    .checked_add_signed(delta)
                    .ok_or_else(invalid)?,
            )?;
        }
        super::append_table_block(
            &mut candidate.word,
            &mut candidate.table,
            FIB_INDEX_DGG_INFO,
            &bytes,
        )?;
        candidate.commit()?;
        *self = candidate;
        Ok(true)
    }
}

pub(super) enum Replacement<'a> {
    Number(i32),
    Text(&'a str),
}

impl Replacement<'_> {
    #[inline(never)]
    pub(super) fn write(&self, builder: &mut PropertyBuilder<'_>, id: u16) {
        match self {
            Self::Number(n) => {
                builder.add_simple(id, *n);
            },
            Self::Text(text) => {
                let bytes: Vec<_> = text
                    .encode_utf16()
                    .chain([0])
                    .flat_map(u16::to_le_bytes)
                    .collect();
                builder.add_complex(id | 0xc000, bytes);
            },
        }
    }
}

fn merge<'a>(
    props: &Props<'a>,
    opt: &Record<'a>,
    old: &Watermark,
    new: &WatermarkUpdate,
) -> Result<Option<PropertyBuilder<'a>>> {
    use Replacement::{Number, Text};
    let mut changes = [
        (
            Id::Rotation,
            new.rotation.filter(|&a| a != old.rotation).map(Number),
        ),
        (
            Id::GeoTextUnicode,
            new.text
                .as_deref()
                .filter(|_| new.text != old.text)
                .map(Text),
        ),
        (
            Id::GeoTextDefaultPointSize,
            new.size.filter(|_| new.size != old.size).map(Number),
        ),
        (
            Id::GeoTextFontFamilyName,
            new.font
                .as_deref()
                .filter(|_| new.font != old.font)
                .map(Text),
        ),
        (
            Id::FillColor,
            new.color
                .filter(|&c| Some(c) != old.color)
                .map(|(r, g, b)| Number(i32::from_le_bytes([r, g, b, 0]))),
        ),
        (
            Id::FillOpacity,
            new.opacity
                .filter(|_| new.opacity != old.opacity)
                .map(Number),
        ),
    ];
    if changes.iter().all(|(_, v)| v.is_none()) {
        return Ok(None);
    }
    let mut builder = PropertyBuilder::new();
    // The typed table coalesces identical simple descriptors. Walk their
    // original order to retain those duplicates and update every copy.
    for entry in opt.data().chunks_exact(6).take(usize::from(opt.instance())) {
        let id = Id::from(u16::from_le_bytes([entry[0], entry[1]]) & 0x3fff);
        let mut replaced = false;
        for (key, value) in &mut changes {
            if key.raw() < id.raw()
                && !props.has(*key)
                && let Some(v) = value.take()
            {
                v.write(&mut builder, key.raw());
            }
            if *key == id
                && let Some(v) = value
            {
                v.write(&mut builder, id.raw());
                replaced = true;
            }
        }
        if !replaced {
            builder.add_preserved(props.prop(id).ok_or_else(invalid)?);
        }
    }
    for (id, value) in changes {
        if !props.has(id)
            && let Some(value) = value
        {
            value.write(&mut builder, id.raw());
        }
    }
    Ok(Some(builder))
}

fn update_anchors<'a>(
    editor: &mut RevisionEditor,
    changed: impl Iterator<Item = &'a Watermark>,
    update: &WatermarkUpdate,
) -> Result<()> {
    use crate::parts::spa::{FIB_INDEX_PLC_SPA_HDR, SPA_LEN};
    use crate::shape::turned;
    let mut table =
        super::parse_cp_table(&editor.word, &editor.table, FIB_INDEX_PLC_SPA_HDR, SPA_LEN)?
            .ok_or_else(invalid)?;
    for m in changed {
        let n = table
            .cps
            .binary_search(&m.anchor.cp)
            .map_err(|_| invalid())?;
        let row = table
            .records
            .chunks_exact_mut(SPA_LEN)
            .nth(n)
            .ok_or_else(invalid)?;
        let s = m.anchor.spa;
        if u32_at(row, 0)? != s.shape_id {
            return Err(invalid());
        }
        // Word exchanges axes around the frame's centre. Recover the
        // unrotated origin before applying both dimensions and the angle.
        let (w, h) = m.extent().ok_or_else(invalid)?;
        let offset = |w: i32, h: i32, angle| {
            if turned(angle) {
                (i64::from(w) - i64::from(h)) / 2
            } else {
                0
            }
        };
        let old = offset(w, h, m.rotation);
        let (w, h) = (update.width.unwrap_or(w), update.height.unwrap_or(h));
        let angle = update.rotation.unwrap_or(m.rotation);
        let shift = i32::try_from(offset(w, h, angle) - old).map_err(|_| invalid())?;
        let (w, h) = if turned(angle) { (h, w) } else { (w, h) };
        let x = s.left.checked_add(shift).ok_or_else(invalid)?;
        let y = s.top.checked_sub(shift).ok_or_else(invalid)?;
        for (bytes, n) in row[4..20].chunks_exact_mut(4).zip([
            x,
            y,
            x.checked_add(w).ok_or_else(invalid)?,
            y.checked_add(h).ok_or_else(invalid)?,
        ]) {
            bytes.copy_from_slice(&n.to_le_bytes());
        }
    }
    let mut data = Vec::new();
    for cp in table.cps {
        data.extend_from_slice(&cp.to_le_bytes());
    }
    data.extend_from_slice(&table.records);
    super::append_table_block(
        &mut editor.word,
        &mut editor.table,
        FIB_INDEX_PLC_SPA_HDR,
        &data,
    )?;
    Ok(())
}
