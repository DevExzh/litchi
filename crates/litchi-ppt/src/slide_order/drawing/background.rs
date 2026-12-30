//! SlideAtom controls master background and color scheme inheritance
//! independently. The local background shape can be dormant.
use super::bitmap::{Placement, TOP_LEFT, placement};
use super::{
    DrawingChange, DrawingDefaults, Id, Limits, PackageError, Position, Props, Record, RecordKind,
    Result, Transaction, unsupported, wire,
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
    // The background flag alone does not make a picture frame or an
    // untyped shape a background. Importers require msosptRectangle.
    if sp.len() != 16
        || wire::record_version(sp)? != 2
        || wire::record_instance(sp)? != 1
        || read_payload_u32(sp, 8)? == 0
    {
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

#[derive(Clone, Copy, PartialEq, Eq)]
enum FillColor {
    Rgb([u8; 3]),
    Scheme(u8),
}

impl FillColor {
    fn parse(value: ColorRef) -> Result<Self> {
        if let Some((r, g, b)) = value.rgb() {
            return Ok(Self::Rgb([r, g, b]));
        }
        // A PPT scheme reference has eight possible values. In particular
        // bits 8..23 cannot be discarded to manufacture a valid index.
        match value.raw() {
            raw @ 0x0800_0000..=0x0800_0007 => Ok(Self::Scheme(raw.to_le_bytes()[0])),
            _ => Err(unsupported(
                "the background uses an unresolved color reference",
            )),
        }
    }
}

fn properties(shape: &[u8], limits: Limits) -> Result<Props<'_>> {
    let mut primary = None;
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
            // PowerPoint writes fUseShapeAnchor and fRecolorFillAsPicture
            // in a tertiary FOPT. Neither owns the primary fill or fFilled.
            if props.iter().any(|p| match p.raw_id() {
                447 => p.is_complex() || p.raw_value() & !0x0060_0060 != 0,
                384..=446 => true,
                _ => false,
            }) {
                return Err(unsupported("the slide has additional fill properties"));
            }
            continue;
        }
        if primary.is_some()
            || !props.duplicate_ids().is_empty()
            || props
                .iter()
                .any(|p| matches!(p.raw_id(), 384..=386 | 447) && p.raw_opid() & 0xc000 != 0)
        {
            return Err(missing());
        }
        primary = Some(props);
    }
    primary.ok_or_else(missing)
}

fn solid(props: &Props<'_>) -> Result<FillColor> {
    props
        .get_color(Id::FillColor)
        .map(FillColor::parse)
        .transpose()
        .map(|c| c.unwrap_or(FillColor::Rgb([255; 3])))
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

/// An ordinary slide or a main or title master in the live presentation.
#[derive(Debug, Clone, Copy)]
pub enum BackgroundTarget {
    /// Slide position in presentation order.
    Slide(Position),
    /// Master identifier from the document's master list.
    Master(u32),
}

/// A background fill and its optional uniform opacity and picture placement.
#[derive(Debug, Default, Clone)]
pub struct BackgroundEdit {
    /// A solid, gradient, pattern or image. `Fill(None)` clears a master
    /// or restores background inheritance on a slide.
    pub paint: Option<DrawingChange>,
    /// OfficeArt opacity from zero to 65536.
    pub opacity: Option<i32>,
    /// Tile a picture instead of stretching it.
    pub tiled: Option<bool>,
}

fn read(props: &Props<'_>, page: &[u8], reader: &crate::Presentation) -> Result<BackgroundEdit> {
    let mut defaults = DrawingDefaults::default();
    let paint = if !defaults.filled(props) {
        Some(DrawingChange::Fill(None))
    } else if props.get_int(Id::FillType).unwrap_or(0) == 0 {
        Some(DrawingChange::Fill(Some(match solid(props)? {
            FillColor::Rgb(rgb) => rgb,
            FillColor::Scheme(slot) => scheme_rgb(page, slot)?,
        })))
    } else {
        for child in wire::children(page)? {
            let child = child?;
            if wire::record_type(child)? == 0x07f0 && wire::record_instance(child)? == 1 {
                let (record, _) = crate::Record::parse(child, 0, &reader.source_limits())?;
                defaults.scheme = Some(crate::ColorSchemeAtom::parse(&record)?.scheme);
                break;
            }
        }
        DrawingChange::read_gradient(props, &defaults)
            .or_else(|| reflected_shade(props, &defaults))
            .or_else(|| {
                DrawingChange::read_bitmap(
                    props,
                    &defaults,
                    &mut crate::presentation::FillPictures::new(reader),
                )
            })
    };
    Ok(BackgroundEdit {
        paint,
        opacity: defaults.uniform_opacity(props),
        tiled: None,
    })
}

// PowerPoint also writes a single scheme color with a darkened
// background endpoint ([MS-ODRAW] 2.2.2) and symmetric shaded fills.
fn reflected_shade(props: &Props<'_>, defaults: &DrawingDefaults) -> Option<DrawingChange> {
    use crate::odraw::prop::gradient::{Position as Offset, Stop};
    if props.get_int(Id::FillType) != Some(7)
        || defaults.has_shade_stops(props)
        || defaults.uniform_opacity(props).is_none()
    {
        return None;
    }
    let angle = props.get_int(Id::FillAngle).unwrap_or(0);
    if angle % 65536 != 0 {
        return None;
    }
    let front = defaults.rgb(props.get_int(Id::FillColor)?)?;
    let raw = props.get_int(Id::FillBackColor)?;
    let back = if raw & !0x00ff_0000 == 0x1000_01f0 {
        front.map(|channel| (u16::from(channel) * u16::from(raw.to_le_bytes()[2]) / 255) as u8)
    } else {
        defaults.rgb(raw)?
    };
    let degrees = (90 - angle / 65536).rem_euclid(360) as u16;
    let focus = props.get_int(Id::FillFocus).unwrap_or(0);
    if matches!(focus, 0 | 100) {
        let (_, swap) = super::LinearGradient::direction(props, defaults)?;
        return Some(DrawingChange::Gradient(super::LinearGradient {
            colors: if swap { [back, front] } else { [front, back] },
            angle: degrees,
        }));
    }
    let [edge, middle] = match focus {
        50 => [front, back],
        -50 => [back, front],
        _ => return None,
    };
    let stop = |[r, g, b]: [u8; 3], pos| {
        Stop::new(ColorRef::from_raw(u32::from_le_bytes([r, g, b, 0])), pos)
    };
    Some(DrawingChange::GradientStops {
        stops: [
            stop(edge, Offset::START),
            stop(middle, Offset::new(32768)?),
            stop(edge, Offset::END),
        ]
        .into(),
        angle: degrees,
    })
}

impl crate::Presentation {
    /// Local fill of a slide or master. A slide following its master exposes
    /// only the legacy solid color or disabled fill, without placement or opacity.
    #[must_use]
    pub fn local_background(&self, persist: u32) -> Option<BackgroundEdit> {
        let page = self.persisted_record_bytes(persist).ok()?;
        let shape = find_nested(page, PATH).ok()??;
        let sp = find_nested(shape, &[RecordKind::Sp.raw()]).ok()??;
        if read_payload_u32(sp, 12).ok()? & 0x400 == 0 {
            return None;
        }
        let limits = crate::odraw::limits_for_source(self.source_limits());
        let atom = find_nested(page, ATOM).ok()??;
        if wire::record_type(page).ok()? == RecordType::Slide.as_u16()
            && read_payload_u32(atom, 8).ok()? != 2
            && *atom.get(28)? & FOLLOW_BACKGROUND != 0
        {
            // Preserve the original solid-color projection. An identical
            // repeated scalar (e.g. fillRectRight) is readable, even though
            // the writer must refuse an ambiguous property table.
            let opt = find_nested(shape, &[RecordKind::Opt.raw()]).ok()??;
            let (record, _) = Record::parse(opt, 0, limits).ok()?;
            let props = Props::parse(&record, limits).ok()?;
            if props.get_bool(Id::Filled) != Some(false)
                && (props.get_int(Id::FillType).unwrap_or(0) != 0
                    || props.get_color(Id::FillColor).is_none())
            {
                return None;
            }
            let mut fill = read(&props, page, self).ok()?;
            fill.opacity = None;
            return Some(fill);
        }
        let props = properties(shape, limits).ok()?;
        if let Some(mode @ 2..=3) = props.get_int(Id::FillType)
            && props.get_bool(Id::Filled) != Some(false)
        {
            return Some(BackgroundEdit {
                paint: Some(DrawingChange::KeepImage),
                tiled: Some(mode == 2),
                opacity: Some(props.get_int(Id::FillOpacity).unwrap_or(65536)),
            });
        }
        read(&props, page, self).ok()
    }
}

/// The visible fill and the placement of its bitmap.
fn effective(
    snapshot: &Snapshot,
    source: &[u8],
    atom: &[u8],
    local: &Props<'_>,
    reader: &crate::Presentation,
) -> Result<(BackgroundEdit, Placement)> {
    let limits = crate::odraw::limits_for_source(snapshot.limits);
    let needs_scheme = local.get_int(Id::FillType).unwrap_or(0) != 0
        || matches!(solid(local)?, FillColor::Scheme(_));
    let mut fill_source = source;
    let mut scheme_source = source;
    let flags = if wire::record_type(source)? == RecordType::MainMaster.as_u16() {
        0
    } else if read_payload_u32(atom, 8)? == 2 {
        // A title-master rectangle overrides the main master even with no fill.
        atom[28] & !FOLLOW_BACKGROUND
    } else {
        atom[28]
    };
    let master;
    let main;
    if flags & FOLLOW_BACKGROUND != 0 || (flags & FOLLOW_SCHEME != 0 && needs_scheme) {
        let (parent, context) = master_record(
            snapshot,
            read_payload_u32(atom, 20)?,
            read_payload_u32(atom, 8)? == 0,
        )?;
        master = parent;
        crate::slide_order::order::background(&master)?;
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
                crate::slide_order::order::background(&main)?;
                // Only a missing title-master rectangle passes the main
                // background through. A disabled rectangle renders as no fill.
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
    if flags & FOLLOW_BACKGROUND != 0 {
        let props = properties(background(fill_source, snapshot.limits)?, limits)?;
        Ok((read(&props, scheme_source, reader)?, placement(&props)))
    } else {
        Ok((read(local, scheme_source, reader)?, placement(local)))
    }
}

fn master_color(page: &[u8], limits: crate::SourceLimits) -> Result<[u8; 3]> {
    let title = wire::record_type(page)? == RecordType::Slide.as_u16();
    let atom = find_nested(page, ATOM)?.ok_or_else(missing)?;
    if atom.len() != 32 || title && atom[28] & FOLLOW_BACKGROUND != 0 {
        return Err(missing());
    }
    let props = properties(
        background(page, limits)?,
        crate::odraw::limits_for_source(limits),
    )?;
    if props.get_int(Id::FillType).unwrap_or(0) != 0
        || props.get_int(Id::FillOpacity).unwrap_or(65536) != 65536
        || props.get_bool(Id::Filled) == Some(false)
    {
        return Err(missing());
    }
    match solid(&props)? {
        FillColor::Rgb(rgb) => Ok(rgb),
        FillColor::Scheme(slot) if !title || atom[28] & FOLLOW_SCHEME == 0 => {
            scheme_rgb(page, slot)
        },
        _ => Err(missing()),
    }
}

impl crate::Presentation {
    /// Return the local opaque background of a main or title master,
    /// if the color can be resolved without following another master.
    #[must_use]
    pub fn master_background(&self, master: crate::master::Master<'_>) -> Option<[u8; 3]> {
        let bytes = self
            .persisted_record_bytes(master.identity().persist().id())
            .ok()?;
        master_color(bytes, self.source_limits()).ok()
    }
}

use crate::slide_order::records::{Owner, Rewrite};

impl Transaction {
    fn page(&self, target: BackgroundTarget) -> Result<(Owner, Vec<u8>)> {
        match target {
            BackgroundTarget::Master(id) => {
                let page = master_record(&self.working, id, true)?.0;
                let owner = self
                    .working
                    .document
                    .masters()
                    .iter()
                    .find(|m| m.master_id() == id)
                    .ok_or_else(missing)?;
                Ok((Owner::Persist(owner.persist_id()), page))
            },
            BackgroundTarget::Slide(position) => {
                self.require_position(position)?;
                let persist = self.document.slides()?[position.get()].persist_id();
                let index = self
                    .working
                    .document
                    .slides()
                    .iter()
                    .position(|s| s.persist_id() == persist)
                    .ok_or(Error::Refused(
                        crate::slide_order::Refusal::UncommittedSlideDependency,
                    ))?;
                let owner = Owner::Slide(Position::new(index));
                Ok((
                    owner,
                    crate::slide_order::records::owner_record(&self.working, owner)?,
                ))
            },
        }
    }

    pub(crate) fn set_master_name(&mut self, id: u32, name: &str) -> Result<()> {
        let (owner, page) = self.page(BackgroundTarget::Master(id))?;
        let after = crate::slide_order::layout::named_slide(&page, name)?;
        if after == page {
            return Ok(());
        }
        self.publish_pages(vec![Rewrite {
            owner,
            before: page.into(),
            after: after.into(),
        }])
    }

    pub(crate) fn set_master_background(&mut self, id: u32, rgb: [u8; 3]) -> Result<()> {
        self.set_background(BackgroundTarget::Master(id), &BackgroundEdit::opaque(rgb))
    }
    pub(crate) fn set_slide_background(&mut self, position: Position, rgb: [u8; 3]) -> Result<()> {
        self.set_background(
            BackgroundTarget::Slide(position),
            &BackgroundEdit::opaque(rgb),
        )
    }

    pub(crate) fn set_background(
        &mut self,
        target: BackgroundTarget,
        change: &BackgroundEdit,
    ) -> Result<()> {
        use crate::slide_order::{add_shape, blank};
        let (owner, original) = self.page(target)?;
        crate::slide_order::order::background(&original)?;
        // A slide following the master may have no local rectangle at all.
        // Keep the new shape private until we know the visible fill changes.
        let mut resized = None;
        let extended;
        let page = if let Owner::Slide(index) = owner
            && find_nested(&original, PATH)?.is_none()
        {
            let persist = self.working.document.slides()[index.get()].persist_id();
            let host = add_shape::Host::read(&original, self.working.limits)?;
            blank::validate_shape(&self.working, persist, host.drawing)?;
            let (document, id) = add_shape::next_id(self.working.document.bytes(), host.drawing)?;
            extended = host.append_background(id)?;
            resized = Some(document);
            &extended
        } else {
            &original
        };
        let atom = find_nested(page, ATOM)?.ok_or_else(missing)?;
        if atom.len() != 32 || atom[..2] != [2, 0] {
            return Err(missing());
        }
        let shape = background(page, self.working.limits)?;
        let limits = crate::odraw::limits_for_source(self.working.limits);
        let local = properties(shape, limits)?;
        let reader = self.working_presentation()?;
        let clear = matches!(target, BackgroundTarget::Slide(_))
            && matches!(change.paint, Some(DrawingChange::Fill(None)));
        let main = wire::record_type(page)? == RecordType::MainMaster.as_u16();
        let inherited = !main && atom[28] & FOLLOW_BACKGROUND != 0;
        let (current, visible) = effective(&self.working, page, atom, &local, &reader)?;
        let edits = change.edits(&current, inherited, &local)?;
        if edits.is_empty() || (clear && inherited && resized.is_some()) {
            return Ok(());
        }
        let mut placement = None;
        let store = if let Some(bitmap) = edits.iter().find(|c| c.is_bitmap()) {
            // Copying the visible bitmap to the page must not move it. Only
            // a tile that this edit introduces starts in the corner.
            if current.paint.as_ref() == Some(bitmap) {
                placement = Some(visible);
            } else if matches!(bitmap, DrawingChange::Image { tiled: true, .. }) {
                placement = Some(TOP_LEFT);
            }
            super::pictures::FillStore::register(&reader, &[bitmap])?
        } else {
            super::pictures::FillStore::default()
        };
        let result = super::rewrite_fill(
            shape,
            &edits,
            limits,
            &Defaults::default(),
            false,
            store.slot(0),
            placement,
        )?;
        let mut after = replace_nested(page, PATH, wire::payload(&result)?)?;
        // SlideAtom is the first direct child. Only fMasterBackground changes.
        if !main {
            if clear {
                after[36] |= FOLLOW_BACKGROUND;
            } else {
                after[36] &= !FOLLOW_BACKGROUND;
            }
        }
        if after == original {
            return Ok(());
        }
        store.publish_with_document(
            self,
            &reader,
            Rewrite {
                owner,
                before: original.into(),
                after: after.into(),
            },
            resized.as_deref(),
        )
    }
}

impl BackgroundEdit {
    /// New slides follow the master until given a local background.
    pub(in crate::slide_order) fn on_new_slide(
        &self,
        page: &[u8],
        limits: crate::SourceLimits,
    ) -> Result<Vec<u8>> {
        if matches!(self.paint, Some(DrawingChange::Fill(None))) {
            return Ok(page.to_vec());
        }
        let shape = background(page, limits)?;
        let limits = crate::odraw::limits_for_source(limits);
        let edits = self.edits(&Self::default(), true, &properties(shape, limits)?)?;
        if edits.iter().any(DrawingChange::is_bitmap) {
            return Err(unsupported(
                "set picture backgrounds after inserting the slide",
            ));
        }
        let result = super::rewrite_fill(
            shape,
            &edits,
            limits,
            &Defaults::default(),
            false,
            (0, false),
            None,
        )?;
        let mut after = replace_nested(page, PATH, wire::payload(&result)?)?;
        after[36] &= !FOLLOW_BACKGROUND;
        Ok(after)
    }

    fn opaque(rgb: [u8; 3]) -> Self {
        Self {
            paint: Some(DrawingChange::Fill(Some(rgb))),
            opacity: Some(65536),
            tiled: None,
        }
    }

    fn edits(
        &self,
        current: &Self,
        inherited: bool,
        local: &Props<'_>,
    ) -> Result<Vec<DrawingChange>> {
        use DrawingChange::{Fill, Image, Scalar};
        let mut paint = match self.paint.as_ref() {
            Some(DrawingChange::KeepImage) if !matches!(current.paint, Some(Image { .. })) => {
                return Err(unsupported("the page has no background image"));
            },
            None | Some(DrawingChange::KeepImage) => current.paint.clone().ok_or_else(missing)?,
            Some(change) => change.clone(),
        };
        let clear = matches!(paint, Fill(None));
        if clear {
            if self.opacity.is_some() || self.tiled.is_some() || self.paint.is_none() {
                return Err(unsupported(
                    "clearing the background cannot set opacity or placement",
                ));
            }
            if local.get_bool(Id::Filled) == Some(false)
                && (inherited || current.paint == Some(Fill(None)))
            {
                return Ok(Vec::new());
            }
            return Ok(vec![paint]);
        }
        if !matches!(paint, Fill(Some(_))) && !paint.is_shape_fill() {
            return Err(super::invalid("expected a background fill"));
        }
        if let Some(mode) = self.tiled {
            let Image { tiled, .. } = &mut paint else {
                return Err(unsupported("background mode requires a picture"));
            };
            *tiled = mode;
        }
        let same = current.paint.as_ref() == Some(&paint)
            && !DrawingDefaults::default().stale_shade_colors(local);
        let opacity = self.opacity.or({
            if same || matches!(self.paint, None | Some(DrawingChange::KeepImage)) {
                current.opacity
            } else {
                Some(65536)
            }
        });
        let equal = opacity == current.opacity
            || current.opacity.is_some_and(|raw| {
                let percent = (i64::from(raw) * 100 + 32768) / 65536;
                opacity == Some(((percent * 65536 + 50) / 100) as i32)
            });
        if same && equal {
            return Ok(Vec::new());
        }
        let mut edits = Vec::with_capacity(2);
        if !same || inherited {
            edits.push(paint);
        }
        if let Some(n) = opacity {
            edits.push(Scalar(Id::FillOpacity, n));
        }
        Ok(edits)
    }
}
