//! Resolve PPT master levels, placeholder exceptions and direct formatting
//! before lowering independent bullet properties to one DrawingML bullet.

use super::{Bullet, ParaProps, Paragraph, ParagraphRunFormatting, Reader, RunProps};
use litchi_ppt::TextPropCollection;

#[derive(Clone, Copy, Default)]
pub(super) struct BulletStyle {
    mask: u16,
    flags: u16,
    character: Option<u16>,
    font: Option<u16>,
    size: Option<i16>,
    color: Option<u32>,
}

impl BulletStyle {
    pub(super) fn master(p: &TextPropCollection) -> Self {
        Self {
            mask: (p.property_mask & 15) as u16,
            flags: p.get_value("paragraph.flags").unwrap_or(0) as u16,
            character: p.get_value("bullet.char").map(|v| v as u16),
            font: p.get_value("bullet.font").map(|v| v as u16),
            size: p.get_value("bullet.size").map(|v| v as i16),
            color: p.get_value("bullet.color").map(i32::cast_unsigned),
        }
    }

    fn direct(p: &ParagraphRunFormatting) -> Self {
        Self {
            mask: (p.property_mask & 15) as u16,
            flags: p.bullet_flags_raw.unwrap_or_default(),
            character: p.bullet_character,
            font: p.bullet_font_index,
            size: p.bullet_size,
            color: p.bullet_color_raw,
        }
        .valid_payloads()
    }

    // A slide exception needs its own validity bits. A sparse master
    // level can supply a value while inheriting the corresponding bit.
    // Only filter master values after resolving their parent levels.
    fn valid_payloads(mut self) -> Self {
        self.flags &= self.mask;
        self.font = self.font.filter(|_| self.flags & 2 != 0);
        self.color = self.color.filter(|_| self.flags & 4 != 0);
        self.size = self.size.filter(|_| self.flags & 8 != 0);
        self
    }

    fn over(self, parent: Self) -> Self {
        let mask = self.mask | parent.mask;
        let flags = (self.flags & self.mask) | (parent.flags & parent.mask & !self.mask);
        // Explicit cancellation also clears a previously inherited value.
        // A placeholder style may still be waiting for its base style.
        let cancelled = mask & !flags;
        Self {
            mask,
            flags,
            character: self.character.or(parent.character),
            font: self.font.or(parent.font).filter(|_| cancelled & 2 == 0),
            size: self.size.or(parent.size).filter(|_| cancelled & 8 == 0),
            color: self.color.or(parent.color).filter(|_| cancelled & 4 == 0),
        }
    }

    fn specified(self) -> bool {
        self.mask != 0
            || self.character.is_some()
            || self.font.is_some()
            || self.size.is_some()
            || self.color.is_some()
    }

    pub(super) fn bullet(self, reader: &Reader<'_, '_, '_>) -> Bullet {
        if self.mask & 1 == 0 {
            return Bullet::Inherit;
        }
        if self.flags & 1 == 0 {
            return Bullet::None;
        }
        let character = self
            .character
            .filter(|&c| c != 0)
            .and_then(|ch| char::from_u32(u32::from(ch)))
            .unwrap_or('\u{2022}');
        let font = self.font.and_then(|i| reader.font_name(i.into()));
        let color = self
            .color
            .and_then(|raw| reader.text_color(raw.cast_signed()));
        Bullet::Char {
            character,
            font,
            size: self
                .size
                .filter(|&n| n > 0)
                .map(|n| u32::from(n.unsigned_abs()) * 1000),
            color,
        }
    }

    // [MS-PPT] 2.2.3 stores absolute sizes as negative whole points.
    // The authoring model accepts only percentages.
    pub(super) fn absolute_size(self) -> bool {
        self.flags & 1 != 0 && matches!(self.size, Some(-4000..=-1))
    }

    pub(super) fn losses(self, reader: &Reader<'_, '_, '_>) -> [(bool, &'static str); 4] {
        let enabled = self.flags & 1 != 0;
        [
            (
                enabled
                    && self
                        .character
                        .is_some_and(|c| c == 0 || char::from_u32(u32::from(c)).is_none()),
                "TxMasterStyleAtom.bullet.char",
            ),
            (
                enabled
                    && self
                        .size
                        .is_some_and(|n| !matches!(n, -4000..=-1 | 25..=400)),
                "TxMasterStyleAtom.bullet.size",
            ),
            (
                enabled
                    && self
                        .color
                        .is_some_and(|c| !matches!(c >> 24, 0..=7 | 254 | 255)),
                "TxMasterStyleAtom.bullet.color",
            ),
            (
                enabled
                    && self.font.is_some_and(|i| {
                        reader
                            .fonts
                            .get(usize::from(i))
                            .is_none_or(String::is_empty)
                    }),
                "TxMasterStyleAtom.bullet.font",
            ),
        ]
    }
}

#[derive(Default, Clone)]
pub(super) struct Level {
    pub para: ParaProps,
    pub run: RunProps,
    pub bullet: BulletStyle,
    pub offset: Option<i64>,
    pub baseline_reset: bool,
}

fn inherit_run(child: &mut RunProps, parent: &RunProps) {
    child.bold = child.bold.or(parent.bold);
    child.italic = child.italic.or(parent.italic);
    child.underline = child.underline.or(parent.underline);
    child.strike = child.strike.or(parent.strike);
    child.baseline = child.baseline.or(parent.baseline);
    child.size = child.size.or(parent.size);
    child.color = child.color.or(parent.color);
    if child.latin.is_none() {
        child.latin.clone_from(&parent.latin);
    }
    if child.east_asian.is_none() {
        child.east_asian.clone_from(&parent.east_asian);
    }
    if child.symbol.is_none() {
        child.symbol.clone_from(&parent.symbol);
    }
}

fn inherit_para(child: &mut ParaProps, parent: &ParaProps) {
    child.align = child.align.or(parent.align);
    child.margin_left = child.margin_left.or(parent.margin_left);
    child.line_spacing = child.line_spacing.or(parent.line_spacing);
    child.space_before = child.space_before.or(parent.space_before);
    child.space_after = child.space_after.or(parent.space_after);
    child.right_to_left = child.right_to_left.or(parent.right_to_left);
}

#[derive(Default)]
pub(super) struct MasterText {
    pub kinds: [Vec<Level>; 9],
}

impl MasterText {
    pub(super) fn resolve(&mut self, reader: &Reader<'_, '_, '_>) {
        for (kind, levels) in self.kinds.iter_mut().enumerate() {
            let mut previous: Option<&Level> = None;
            for level in levels {
                if let Some(parent) = previous {
                    level.bullet = level.bullet.over(parent.bullet);
                    level.offset = level.offset.or(parent.offset);
                    inherit_para(&mut level.para, &parent.para);
                    inherit_run(&mut level.run, &parent.run);
                }
                if kind < 5 {
                    level.bullet = level.bullet.valid_payloads();
                    level.para.bullet = level.bullet.bullet(reader);
                }
                if let Some(offset) = level.offset {
                    level.para.indent = Some(offset - level.para.margin_left.unwrap_or(0));
                }
                previous = Some(level);
            }
        }
    }

    // LibreOffice imports a nonzero master baseline as a reduced font size
    // even for explicit zero on a slide. Retain the effective baseline on
    // every inheriting run so a conflicting level can be neutralised later.
    fn resolve_baseline(&mut self, kind: usize, depth: usize, paragraph: &mut Paragraph) {
        let Some(levels) = self.kinds.get_mut(kind) else {
            return;
        };
        let index = depth.min(levels.len().saturating_sub(1));
        let Some(level) = levels.get_mut(index) else {
            return;
        };
        let Some(baseline) = level.run.baseline.filter(|&v| v != 0) else {
            return;
        };
        for run in paragraph
            .runs
            .iter_mut()
            .map(|r| &mut r.props)
            .chain(&mut paragraph.end_props)
        {
            level.baseline_reset |= *run.baseline.get_or_insert(baseline) == 0;
        }
    }

    pub(super) fn apply_resets(&self, master: &mut super::Master) -> bool {
        let mut changed = false;
        for (kind, style) in [
            (0, &mut master.title_style),
            (1, &mut master.body_style),
            (4, &mut master.other_style),
        ] {
            for (level, (_, run)) in self.kinds[kind].iter().zip(&mut style.levels) {
                if level.baseline_reset {
                    run.baseline = Some(0);
                    changed = true;
                }
            }
        }
        changed
    }

    fn level(&self, kind: usize, depth: usize) -> Option<&Level> {
        let levels = self.kinds.get(kind)?;
        levels.get(depth).or_else(|| levels.last())
    }
}

// The source wordWrap bit means "break only between words". In Office
// this corresponds to latinLnBrk=false. eaLnBrk and hangingPunct default
// to true. Unspecified bits inherit, regardless of their stored values.
pub(super) fn nondefault_wrap(mask: u32, flags: u16) -> bool {
    flags & ((mask >> 17) as u16 & 7) != ((mask >> 17) as u16 & 7)
}

#[derive(Default)]
pub(super) struct BulletLosses {
    pub absolute_size: bool,
    pub approximated: bool,
}

impl Reader<'_, '_, '_> {
    pub(super) fn resolve_paragraph(
        &mut self,
        kind: usize,
        direct: Option<&ParagraphRunFormatting>,
        paragraph: &mut Paragraph,
        losses: &mut BulletLosses,
    ) {
        let master = self
            .active_master
            .and_then(|idx| self.master_text.get_mut(idx));
        let depth = usize::from(paragraph.props.level);
        let base_kind = match kind {
            6 => 0,
            5 | 7 | 8 => 1,
            _ => kind,
        };
        let special = master
            .as_ref()
            .filter(|_| kind != base_kind)
            .and_then(|m| m.level(kind, depth));
        let mut bullet = direct.map(BulletStyle::direct).unwrap_or_default();
        let mut offset = direct
            .and_then(|d| d.indent)
            .map(|i| super::master_to_emu(i.into()));
        if let Some(level) = special {
            inherit_para(&mut paragraph.props, &level.para);
            offset = offset.or(level.offset);
            bullet = bullet.over(level.bullet);
            for run in &mut paragraph.runs {
                inherit_run(&mut run.props, &level.run);
            }
            if let Some(mark) = &mut paragraph.end_props {
                inherit_run(mark, &level.run);
            }
        }
        if let Some(master) = master {
            master.resolve_baseline(base_kind, depth, paragraph);
        }
        let base = self
            .active_master
            .and_then(|idx| self.master_text.get(idx))
            .and_then(|m| m.level(base_kind, depth));
        if offset.is_some() || paragraph.props.margin_left.is_some() {
            let margin = paragraph
                .props
                .margin_left
                .or_else(|| base?.para.margin_left)
                .unwrap_or(0);
            if let Some(position) = offset.or_else(|| base?.offset) {
                paragraph.props.indent = Some(position - margin);
            }
        }
        if !bullet.specified() {
            return;
        }
        let inherited = base.map(|l| l.bullet).unwrap_or_default();
        let effective = bullet.over(inherited).valid_payloads();
        paragraph.props.bullet = effective.bullet(self);
        let Bullet::Char {
            color, font, size, ..
        } = &mut paragraph.props.bullet
        else {
            return;
        };
        // Base master losses are reported once on the master.
        losses.absolute_size |=
            effective.absolute_size() && (bullet.size.is_some() || !inherited.absolute_size());
        // Cancelled overrides follow the first run. The colour and face
        // can be fixed to the visible values, but lose the live link.
        let first = paragraph
            .runs
            .first()
            .map(|r| &r.props)
            .or(paragraph.end_props.as_ref());
        let cancelled = inherited.flags & !effective.flags & bullet.mask;
        if cancelled & 4 != 0 {
            *color = first.and_then(|r| r.color).or_else(|| base?.run.color);
        }
        if cancelled & 2 != 0 {
            *font = first
                .and_then(|r| r.latin.clone())
                .or_else(|| base?.run.latin.clone());
        }
        if cancelled & 8 != 0 {
            *size = Some(100_000);
        }
        losses.approximated |=
            cancelled & 6 != 0 || effective.losses(self).iter().any(|(lost, _)| *lost);
    }
}
