//! Picture-frame property edits. The image store and the BIFF Obj stay intact.

use super::{
    DrawingChange, Edit, Error, Object, Property, PropertyBuilder, RefusalKind, Result,
    complex_text, encode, fixed_rotation, io, read, refused,
};
use crate::sheet_features::{Area, PictureFormat, pictures::SIDES};
use litchi_odraw::{
    Record,
    prop::{Id, Props},
};

const ONE: i32 = 65536;
// [MS-ODRAW] 2.3.4.15 associates wzTooltip with the shape's hyperlink.
const TOOLTIP: u16 = 0x038d;
const BUTTON: u16 = 0x03bf;
type Changes = Vec<(u16, Option<Property>)>;

fn unsupported() -> Error {
    refused(
        RefusalKind::UnsupportedTarget,
        "expected an unambiguous picture frame property table",
    )
}

impl PictureFormat {
    /// Check the rectangle left by applying all specified edges together.
    ///
    /// # Errors
    /// Refuses a changed rectangle with no visible width or height.
    pub fn validate_crop(&self, current: &Self) -> Result<()> {
        let before = current.crop.map(Option::unwrap_or_default);
        let mut after = before;
        for (edge, value) in after.iter_mut().zip(self.crop) {
            *edge = value.unwrap_or(*edge);
        }
        let [l, t, r, b] = after.map(i64::from);
        if before != after && (l + r >= i64::from(ONE) || t + b >= i64::from(ONE)) {
            return Err(refused(
                RefusalKind::InvalidValue,
                "opposite crop edges must leave some of the picture visible",
            ));
        }
        Ok(())
    }
}

impl Edit {
    // Inspect the staged drawing streams before replacing or dropping a
    // slot. cRef can be one even when another sheet uses the same image.
    pub(super) fn blip_uses(
        &self,
        globals: &super::Globals,
        group: &super::Group,
        pib: u32,
    ) -> Option<u32> {
        use crate::sheet_features::stream;
        let index = usize::from(litchi_odraw::image::Id::new(pib).ok()?.get());
        let mut counts = vec![0; index + 1];
        litchi_odraw::image::count_references(&group.bytes, &mut counts).ok()?;
        let mut bytes = Vec::new();
        for sheet in &globals.bounds {
            let mut drawing = false;
            bytes.clear();
            stream::visit_substream(&self.stream, sheet.position, |record| {
                drawing = record.kind == stream::MSO_DRAWING
                    || (drawing && record.kind == stream::CONTINUE);
                if drawing {
                    bytes.extend_from_slice(record.payload(&self.stream));
                }
            })
            .ok()?;
            litchi_odraw::image::count_references(&bytes, &mut counts).ok()?;
        }
        Some(counts[index])
    }

    /// Add a frame sharing an embedded PNG or JPEG already in the workbook.
    ///
    /// # Errors
    /// Refuses an unknown or ambiguous image, nonempty source data or invalid geometry.
    pub fn add_shared_picture(
        &mut self,
        sheet: usize,
        spec: &super::PictureSpec,
        uid: [u8; 16],
    ) -> Result<usize> {
        if !spec.data.is_empty() {
            return Err(refused(
                RefusalKind::InvalidValue,
                "a shared picture takes no new image data",
            ));
        }
        self.add_picture_frame(sheet, spec, Some(uid))
    }

    pub(super) fn share_blip(&mut self, uid: [u8; 16]) -> Result<u32> {
        let missing = || {
            refused(
                RefusalKind::InvalidValue,
                "no single embedded picture has this content ID; first add the picture that holds the image, or give the image itself",
            )
        };
        let globals = super::Globals::parse(&self.stream)?;
        let mut group = Self::group(&self.stream, &globals)?.ok_or_else(missing)?;
        let (_, entries) = group.store()?.ok_or_else(missing)?;
        let mut matches = entries
            .iter()
            .enumerate()
            .filter(|(_, entry)| entry.fbse && entry.uid == uid);
        let (index, entry) = matches.next().ok_or_else(missing)?;
        if matches.next().is_some() || !matches!(entry.win, 5 | 6 | 0x12) {
            return Err(missing());
        }
        let at = entry.at + 8 + 24;
        let count = super::u32_at(&group.bytes, at)
            .checked_add(1)
            .ok_or_else(super::group_overflow)?;
        group.bytes[at..at + 4].copy_from_slice(&count.to_le_bytes());
        let range = (
            globals.records[group.first].start,
            globals.records[group.end - 1].end,
        );
        self.put_group(group.bytes, Some(range), group.continuation)?;
        u32::try_from(index + 1).map_err(|_| super::group_overflow())
    }

    /// Apply a picture format and any accompanying drawing changes together.
    ///
    /// # Errors
    /// Refuses a missing or ambiguous picture, invalid crop or link.
    pub fn set_picture_format(
        &mut self,
        sheet: usize,
        index: usize,
        change: &DrawingChange,
        format: &PictureFormat,
    ) -> Result<()> {
        self.ensure_ready()?;
        let (globals, layout) = self.sheet(sheet)?;
        let block =
            super::Block::parse_layout(&self.stream, &layout, true)?.ok_or_else(unsupported)?;
        let group = Self::group(&self.stream, &globals)?;
        let (position, object) = block
            .objects
            .iter()
            .enumerate()
            .filter(|(_, o)| {
                o.obj.is_some_and(|(kind, _)| kind == 8) && read::drawing_of(o, &[]).is_some()
            })
            .nth(index)
            .ok_or_else(unsupported)?;
        let defaults = group.map(|g| g.picture_defaults()).unwrap_or_default();
        let current = PictureFormat::read(object, &defaults, &self.base.raw_record_limits()?);
        let edits = changes(object, &current, &defaults, change, format)?;
        if !edits.is_empty() {
            if block
                .anchor_offset(object.obj.ok_or_else(unsupported)?.1, Some(object.shape_id))
                .is_none()
            {
                // An absent link or crop can be cleared even on a preview.
                // Delegate the remaining properties to the ordinary drawing editor.
                if edits.iter().all(|(id, _)| matches!(id, 4 | 0x380 | 0x381)) {
                    return self.set_drawing(sheet, true, index, change);
                }
                return Err(unsupported());
            }
            let (start, end, bytes) = rewrite(&block.ds, object, &edits)?;
            if bytes != block.ds[start..end] {
                self.step()?;
                self.splice_object(&layout, &block, position, start, end, &bytes)?;
            }
        }
        if change.anchor.is_some() || change.flip.is_some() {
            self.set_drawing(
                sheet,
                true,
                index,
                &DrawingChange {
                    anchor: change.anchor,
                    flip: change.flip,
                    ..Default::default()
                },
            )?;
        }
        Ok(())
    }
}

fn changes(
    object: &Object,
    current: &PictureFormat,
    inherited: &PictureFormat,
    change: &DrawingChange,
    format: &PictureFormat,
) -> Result<Changes> {
    let mut edits = Vec::new();
    format.validate_crop(current)?;
    for (i, id) in SIDES.into_iter().enumerate() {
        if let Some(value) = format.crop[i]
            && (value != current.crop[i].unwrap_or(0)
                || object
                    .props
                    .iter()
                    .any(|p| p.id == id.raw() && p.value as i32 != value))
        {
            edits.push((
                id.raw(),
                (value != 0 || inherited.crop[i].unwrap_or(0) != 0)
                    .then_some(Property::Simple(value as u32)),
            ));
        }
    }
    if let Some(link) = &format.hyperlink {
        let id = Id::Hyperlink.raw();
        let clear = link.is_empty();
        if clear {
            for field in [id, TOOLTIP] {
                if object.prop(field).is_some() {
                    edits.push((field, None));
                }
            }
        } else if current.hyperlink.as_ref() != Some(link)
            || object
                .props
                .iter()
                .filter(|p| p.id == id)
                .any(|p| p.complex.as_deref() != object.prop(id).and_then(|v| v.complex.as_deref()))
        {
            PictureFormat::validate_hyperlink(link)?;
            let bytes = encode::hyperlink(&encode::HyperlinkSpec {
                area: Area::cell(0, 0),
                url: Some(link.clone()),
                location: None,
                display: None,
                tooltip: None,
            })
            .map_err(|_| refused(RefusalKind::InvalidValue, "invalid picture link"))?;
            // Discard only the BIFF header and Ref8U, leaving [MS-ODRAW] IHlink.
            edits.push((id, Some(Property::Complex(bytes[12..].to_vec()))));
        }
        // fUsefIsButton and fIsButton in Group Shape Boolean Properties.
        let button = if clear { 0x80000 } else { 0x80008 };
        if (!clear || object.prop(id).is_some())
            && (object.prop(BUTTON).is_none()
                || object
                    .props
                    .iter()
                    .any(|p| p.id == BUTTON && p.value & 0x80008 != button))
        {
            edits.push((BUTTON, Some(Property::Simple(button))));
        }
    }
    for (id, text) in [(0x380, &change.name), (0x381, &change.description)] {
        if let Some(text) = text
            && object.complex_text(id).as_ref() != text.as_ref()
        {
            edits.push((
                id,
                text.as_deref().map(|s| Property::Complex(complex_text(s))),
            ));
        }
    }
    if let Some(rotation) = change.rotation {
        let n = fixed_rotation(rotation)?;
        edits.push((4, (n != 0).then_some(Property::Simple(n as u32))));
    }
    edits.sort_unstable_by_key(|e| e.0);
    Ok(edits)
}

fn rewrite<'a>(
    ds: &'a [u8],
    object: &Object,
    edits: &'a Changes,
) -> Result<(usize, usize, Vec<u8>)> {
    let ds = ds.get(..object.span.1).ok_or_else(unsupported)?;
    let mut at = object.span.0 + 8;
    let mut tables = Vec::new();
    while at < object.span.1 {
        let (record, len) = Record::parse(ds, at, Default::default()).map_err(|_| unsupported())?;
        if matches!(record.raw_kind(), 0xf00b | 0xf121 | 0xf122) {
            let props = Props::parse(&record, Default::default()).map_err(|_| unsupported())?;
            if !props.duplicate_ids().is_empty() || tables.len() == 3 {
                return Err(unsupported());
            }
            tables.push((at, at + len, record.raw_kind(), props));
        }
        at += len;
    }
    if tables.iter().filter(|t| t.2 == 0xf00b).count() != 1 {
        return Err(unsupported());
    }
    let start = tables[0].0;
    let mut cursor = start;
    let mut out = Vec::new();
    for (at, end, kind, props) in &tables {
        out.extend_from_slice(&ds[cursor..*at]);
        cursor = *end;
        let mut builder = PropertyBuilder::new();
        let put = |builder: &mut PropertyBuilder<'a>, id, value: &'a Option<Property>| match value {
            Some(Property::Simple(value)) => {
                let mut n = *value;
                if id == BUTTON {
                    n |= props.get_int(Id::from(BUTTON)).unwrap_or_default() as u32 & !0x80008;
                }
                builder.add_simple(id, n as i32);
            },
            Some(Property::Complex(data)) => {
                // Keep producer flags on replacement. Excel sets fBid on a
                // new pihlShape even though [MS-ODRAW] 2.3.4.5 ignores it.
                let opid = props.prop(Id::from(id)).map_or_else(
                    || {
                        if id == Id::Hyperlink.raw() {
                            id | 0x4000
                        } else {
                            id
                        }
                    },
                    |p| p.raw_opid(),
                );
                builder.add_complex(opid, data.as_slice());
            },
            _ => {},
        };
        let mut pending = edits
            .iter()
            .filter(|(id, _)| {
                let id = Id::from(*id);
                props.has(id) || (*kind == 0xf00b && !tables.iter().any(|t| t.3.has(id)))
            })
            .peekable();
        for prop in props.iter() {
            while let Some((id, value)) = pending.next_if(|e| e.0 <= prop.raw_id()) {
                put(&mut builder, *id, value);
            }
            if !edits.iter().any(|e| e.0 == prop.raw_id()) {
                builder.add_preserved(prop);
            }
        }
        for (id, value) in pending {
            put(&mut builder, *id, value);
        }
        let offset = out.len();
        builder.write(&mut out, Default::default()).map_err(io)?;
        out[offset + 2..offset + 4].copy_from_slice(&kind.to_le_bytes());
    }
    Ok((start, cursor, out))
}
