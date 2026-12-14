//! SlideAtom controls master background and color scheme inheritance
//! independently. The local background shape can be dormant.
use super::{
    DrawingChange, Id, Limits, PackageError, Position, Props, Record, RecordKind, Replacement,
    Result, Transaction, rewrite, unsupported, wire,
};
use crate::slide_order::{
    Error, Snapshot,
    blank::{find_nested, replace_nested},
    effective::Defaults,
    layout::master_record,
    read_payload_u32,
};
use crate::{PlaceholderContext, RecordType, odraw::prop::ColorRef};

// Ordinary shapes are under the patriarch SpgrContainer. Only its sibling
// SpContainer owns the background.
const PATH: &[u16] = &[RecordType::PPDrawing as u16, 0xf002, 0xf004];
const ATOM: &[u16] = &[RecordType::SlideAtom as u16];
const FOLLOW_SCHEME: u8 = 2;
const FOLLOW_BACKGROUND: u8 = 4;

fn missing() -> Error {
    unsupported("the slide needs an unambiguous background shape and slide atom")
}

fn background(page: &[u8], limits: crate::SourceLimits) -> Result<&[u8]> {
    let shape = find_nested(page, PATH)?.ok_or_else(missing)?;
    let sp = find_nested(shape, &[RecordKind::Sp.raw()])?.ok_or_else(missing)?;
    if sp.len() != 16 || wire::record_version(sp)? != 2 || read_payload_u32(sp, 8)? == 0 {
        return Err(missing());
    }
    let flags = read_payload_u32(sp, 12)?;
    if flags & 0x400 == 0 || flags & (1 | 2 | 4 | 8 | 0x20) != 0 {
        return Err(missing());
    }
    let dg = find_nested(page, &PATH[..2])?.ok_or_else(missing)?;
    let id = read_payload_u32(sp, 8)?;
    let mut seen = false;
    crate::slide_order::records::inspect_shape_atoms(dg, limits, |record| {
        if std::ptr::eq(record, sp) {
            seen = true;
        } else if record.len() != 16
            || read_payload_u32(record, 8)? == id
            || read_payload_u32(record, 12)? & 0x400 != 0
        {
            return Err(missing());
        }
        Ok(())
    })?;
    if !seen {
        return Err(missing());
    }
    Ok(shape)
}

/// Return a solid, opaque color only when its property ownership is clear.
fn solid(shape: &[u8], limits: Limits) -> Result<Option<ColorRef>> {
    let mut color = None;
    let mut primary = false;
    for child in wire::children(shape)? {
        let child = child?;
        let kind = wire::record_type(child)?;
        if ![
            RecordKind::Opt,
            RecordKind::SecondaryOpt,
            RecordKind::TertiaryOpt,
        ]
        .iter()
        .any(|t| kind == t.raw())
        {
            continue;
        }
        let (record, _) = Record::parse(child, 0, limits).map_err(PackageError::from)?;
        let props = Props::parse(&record, limits).map_err(PackageError::from)?;
        if kind != RecordKind::Opt.raw() {
            if props.iter().any(|p| (384..=447).contains(&p.raw_id())) {
                return Err(unsupported("the slide has additional fill properties"));
            }
            continue;
        }
        if primary
            || !props.duplicate_ids().is_empty()
            || props
                .iter()
                .any(|p| matches!(p.raw_id(), 384..=386 | 447) && p.raw_opid() & 0xc000 != 0)
        {
            return Err(missing());
        }
        primary = true;
        if props.get_int(Id::FillType).unwrap_or(0) == 0
            && props.get_int(Id::FillOpacity).unwrap_or(65536) == 65536
            && props.get_bool(Id::Filled) != Some(false)
        {
            // OfficeArt fillColor defaults to white. An omitted color is
            // independent of changes to the slide's scheme.
            color = Some(
                props
                    .get_color(Id::FillColor)
                    .unwrap_or(ColorRef::from_raw(0x00ff_ffff)),
            );
        }
    }
    if !primary {
        // With no primary property set the same default fillColor applies.
        return Ok(Some(ColorRef::from_raw(0x00ff_ffff)));
    }
    Ok(color)
}

fn scheme_rgb(page: &[u8], slot: u8) -> Result<[u8; 3]> {
    let mut color = None;
    for child in wire::children(page)? {
        let child = child?;
        // SlideSchemeColorSchemeAtom. A main master may also contain
        // SchemeListElementColorSchemeAtoms (instance 6).
        if wire::record_type(child)? == 0x07f0 && wire::record_instance(child)? == 1 {
            if color.is_some()
                || wire::record_version(child)? != 0
                || child.len() != 40
                || slot >= 8
            {
                return Err(missing());
            }
            let at = 8 + usize::from(slot) * 4;
            color = Some([child[at], child[at + 1], child[at + 2]]);
        }
    }
    color.ok_or_else(missing)
}

fn effective(
    snapshot: &Snapshot,
    source: &[u8],
    atom: &[u8],
    local: ColorRef,
    limits: Limits,
) -> Result<Option<[u8; 3]>> {
    let mut fill_source = source;
    let mut scheme_source = source;
    let flags = atom[28];
    let master;
    let main;
    if flags & FOLLOW_BACKGROUND != 0 || (flags & FOLLOW_SCHEME != 0 && local.flags() == 8) {
        let (parent, context) = master_record(
            snapshot,
            read_payload_u32(atom, 20)?,
            read_payload_u32(atom, 8)? == 0,
        )?;
        master = parent;
        if flags & FOLLOW_BACKGROUND != 0 {
            fill_source = &master;
        }
        if flags & FOLLOW_SCHEME != 0 {
            scheme_source = &master;
        }
        if context == PlaceholderContext::TitleMaster {
            let parent_atom = find_nested(&master, ATOM)?.ok_or_else(missing)?;
            let inherited = flags & parent_atom[28];
            if inherited & (FOLLOW_SCHEME | FOLLOW_BACKGROUND) != 0 {
                main = master_record(snapshot, read_payload_u32(parent_atom, 20)?, false)?.0;
                // An explicit title-master background still paints over the
                // main master when both levels follow their parent. Only a
                // missing background passes the main master's fill through.
                // The scheme can come from a different level than the fill.
                if inherited & FOLLOW_BACKGROUND != 0 && find_nested(&master, PATH)?.is_none() {
                    find_nested(&master, &PATH[..2])?.ok_or_else(missing)?;
                    fill_source = &main;
                }
                if inherited & FOLLOW_SCHEME != 0 {
                    scheme_source = &main;
                }
            }
        }
    }
    let color = if flags & FOLLOW_BACKGROUND != 0 {
        let Some(inherited) = solid(background(fill_source, snapshot.limits)?, limits)? else {
            return Ok(None);
        };
        inherited
    } else {
        local
    };
    if let Some((r, g, b)) = color.rgb() {
        Ok(Some([r, g, b]))
    } else if color.flags() == 8 {
        scheme_rgb(scheme_source, color.raw() as u8).map(Some)
    } else {
        Err(unsupported(
            "the background uses an unresolved indirect color",
        ))
    }
}

impl Transaction {
    pub(crate) fn set_slide_background(&mut self, position: Position, rgb: [u8; 3]) -> Result<()> {
        let limits = crate::odraw::limits_for_source(self.source.limits());
        self.stage_records(Some(position), false, |view| {
            let source = view.slide.ok_or_else(missing)?.bytes;
            let atom = find_nested(source, ATOM)?.ok_or_else(missing)?;
            if atom.len() != 32 || atom[..2] != [2, 0] {
                return Err(missing());
            }
            let shape = background(source, view.snapshot.limits)?;
            let local = solid(shape, limits)?
                .ok_or_else(|| unsupported("the slide needs an opaque solid background"))?;
            if effective(view.snapshot, source, atom, local, limits)? == Some(rgb) {
                return Ok(Replacement::default());
            }
            let result = rewrite(
                shape,
                &[DrawingChange::Fill(Some(rgb))],
                limits,
                &Defaults::default(),
                false,
            )?;
            // Clearing fMasterBackground is itself an edit, even if the
            // dormant shape already has exactly the requested RGB bytes.
            let updated = replace_nested(source, PATH, wire::payload(&result)?)?;
            let mut layout = wire::payload(atom)?.to_vec();
            layout[20] &= !FOLLOW_BACKGROUND;
            let slide = replace_nested(&updated, ATOM, &layout)?;
            let actual = solid(&result, limits)?.and_then(ColorRef::rgb);
            if actual != Some((rgb[0], rgb[1], rgb[2])) {
                return Err(missing());
            }
            Ok(Replacement {
                slide: Some(slide),
                document: None,
            })
        })
        .map(drop)
    }
}
