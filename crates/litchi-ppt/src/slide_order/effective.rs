//! Resolve effective values on demand for style queries and edits.
use crate::{ColorScheme, ColorSchemeAtom, ColorSchemeAtomKind, Presentation, Record, Slide};

#[derive(Default)]
pub(crate) struct Defaults<'a> {
    pub(crate) group: Option<&'a [u8]>,
    environment: Option<&'a Record>,
    pub(crate) scheme: Option<ColorScheme>,
    pub(crate) masters: Vec<&'a Record>,
}

impl<'a> Defaults<'a> {
    /// The defaults of the shapes on a slide, or of the slide of another
    /// presentation that will take them.
    pub(super) fn for_shape(
        model: &'a Option<(super::OpenedProjection, super::Position)>,
        presentation: &'a Presentation,
        slide: &Slide<'_>,
    ) -> Self {
        if let Some((super::OpenedProjection(model), position)) = model
            && let Ok(Some(slide)) = model.slide_at(position.get())
        {
            return Self::for_slide(model, &slide);
        }
        Self::for_slide(presentation, slide)
    }

    pub(crate) fn for_slide(presentation: &'a Presentation, slide: &Slide<'_>) -> Self {
        let mut masters = Vec::new();
        if let Some(info) = slide.record().extract_slide_info()
            && info.master_id != 0
            && let Ok(inventory) = presentation.masters()
        {
            let mut id = info.master_id;
            if let Some(title) = inventory
                .title()
                .iter()
                .find(|m| m.identity().master_id() == id)
            {
                masters.push(title.record());
                id = title.based_on().master_id();
            }
            if let Some(main) = inventory
                .main()
                .iter()
                .find(|m| m.identity().master_id() == id)
            {
                masters.push(main.record());
            }
        }
        let scheme = std::iter::once(slide.record())
            .chain(masters.iter().copied())
            .find_map(|record| {
                ColorSchemeAtom::collect(record)
                    .ok()?
                    .into_iter()
                    .find(|atom| atom.kind == ColorSchemeAtomKind::SlideScheme)
                    .map(|atom| atom.scheme)
            });
        let document = presentation.live_document_ref().ok();
        Self {
            scheme,
            masters,
            group: document
                .and_then(|d| d.find_child(RecordType::PPDrawingGroup))
                .map(|r| r.data.as_ref()),
            environment: document.and_then(|d| d.find_child(RecordType::Environment)),
        }
    }
}

use crate::slide_show_settings::{ColorIndex, ColorIndexKind};
use crate::text_edit::{ParagraphFormat, TextStyle};
use crate::text_format_exception::{TextCFException, TextPFException};
use crate::text_run::{ParagraphAlignment, ParagraphTextDirection};
use crate::{RecordType, TextMasterStyle, TextMasterStyleLevel};

/// More specific styles precede the corresponding title/body defaults.
pub(crate) struct TextDefaults {
    sources: Vec<TextMasterStyle>,
    scheme: Option<ColorScheme>,
}

impl Defaults<'_> {
    pub(crate) fn text(&self, kind: u16) -> TextDefaults {
        let base = match kind {
            6 => 0,
            5 | 7 | 8 => 1,
            n => n,
        };
        let mut sources = Vec::new();
        for record in self.masters.iter().copied().chain(self.environment) {
            for instance in std::iter::once(kind).chain((base != kind).then_some(base)) {
                if let Some(atom) = record.children.iter().find(|r| {
                    r.record_type == RecordType::TxMasterStyleAtom && r.instance == instance
                }) && let Ok(style) = TextMasterStyle::parse(&atom.data, instance)
                {
                    sources.push(style);
                }
            }
        }
        TextDefaults {
            sources,
            scheme: self.scheme,
        }
    }
}

impl TextDefaults {
    fn lookup<T>(&self, level: u16, get: impl Fn(&TextMasterStyleLevel) -> Option<T>) -> Option<T> {
        self.sources.iter().find_map(|style| {
            // Higher indent levels inherit omitted fields from their predecessors.
            (0..=level.min(4)).rev().find_map(|index| {
                style
                    .levels
                    .iter()
                    .enumerate()
                    .find(|(i, l)| l.explicit_level.unwrap_or(*i as u16) == index)
                    .and_then(|(_, l)| get(l))
            })
        })
    }

    fn rgb(&self, color: ColorIndex) -> Option<[u8; 3]> {
        match color.kind {
            ColorIndexKind::Srgb => Some([color.red, color.green, color.blue]),
            kind => self.scheme?.rgb(kind as u8),
        }
    }

    fn source_color(&self, level: u16, cf: &TextCFException) -> Option<ColorIndex> {
        cf.color().or_else(|| {
            let raw = self.lookup(level, |l| l.character.get_value("font.color"))?;
            ColorIndex::parse_bytes(&raw.to_le_bytes()).ok()
        })
    }

    pub(crate) fn scheme_color(
        &self,
        level: u16,
        cf: &TextCFException,
        rgb: [u8; 3],
    ) -> Option<ColorIndex> {
        let original = self.source_color(level, cf)?;
        let scheme = self.scheme?;
        scheme.rgb(original.kind as u8)?;
        let slot = scheme.unique_slot(rgb)?;
        ColorIndex::parse_bytes(&[0, 0, 0, slot]).ok()
    }

    pub(crate) fn character(
        &self,
        level: u16,
        cf: &TextCFException,
        mut change: TextStyle,
    ) -> TextStyle {
        let current = self.character_style(level, cf);
        omit(&mut change.font, current.font);
        omit(&mut change.east_asian_font, current.east_asian_font);
        omit(&mut change.baseline, current.baseline);
        omit(&mut change.character.bold, current.character.bold);
        omit(&mut change.character.italic, current.character.italic);
        omit(&mut change.character.underline, current.character.underline);
        omit(&mut change.character.color, current.character.color);
        omit(&mut change.character.size, current.character.size);
        change
    }

    pub(crate) fn character_style(&self, level: u16, cf: &TextCFException) -> TextStyle {
        let master = |key| self.lookup(level, |l| l.character.get_value(key));
        let flags = cf.font_style().unwrap_or_default();
        let flag = |mask: u32, value| {
            Some(if cf.masks() & mask != 0 {
                value
            } else {
                self.lookup(level, |l| {
                    let c = &l.character;
                    if c.property_mask & mask == 0 {
                        return None;
                    }
                    Some(c.get_value("char.flags")? as u32 & mask != 0)
                })
                .unwrap_or(false)
            })
        };
        let font = |key| {
            master(key)
                .and_then(|v| u16::try_from(v).ok())
                .filter(|&f| f != u16::MAX)
        };
        let color = self.source_color(level, cf);
        TextStyle {
            character: crate::text_edit::RunFormat {
                bold: flag(1, flags.bold()),
                italic: flag(2, flags.italic()),
                underline: flag(4, flags.underline()),
                size: cf
                    .font_size()
                    .and_then(|s| u16::try_from(s).ok())
                    .or_else(|| font("font.size")),
                color: color.and_then(|c| self.rgb(c)),
            },
            baseline: Some(
                cf.position()
                    .unwrap_or_else(|| master("superscript").unwrap_or(0) as i16),
            ),
            font: cf.font_ref().or_else(|| font("font.index")),
            east_asian_font: cf
                .old_east_asian_font_ref()
                .or_else(|| font("asian.font.index")),
            paragraph: ParagraphFormat::default(),
        }
    }

    pub(crate) fn offsets(&self, level: u16) -> (i16, i16) {
        let value = |key| {
            self.lookup(level, |l| l.paragraph.get_value(key))
                .unwrap_or_default() as i16
        };
        (value("text.offset"), value("bullet.offset"))
    }

    pub(crate) fn paragraph(
        &self,
        level: u16,
        pf: &TextPFException,
        mut change: ParagraphFormat,
    ) -> ParagraphFormat {
        let current = self.paragraph_style(change.level.unwrap_or(level), pf);
        omit(&mut change.level, Some(level));
        omit(&mut change.alignment, current.alignment);
        omit(&mut change.direction, current.direction);
        omit(&mut change.line, current.line);
        omit(&mut change.before, current.before);
        omit(&mut change.after, current.after);
        omit(&mut change.bullet, current.bullet);
        change
    }

    pub(crate) fn paragraph_style(&self, level: u16, pf: &TextPFException) -> ParagraphFormat {
        let master = |key| self.lookup(level, |l| l.paragraph.get_value(key));
        let inherited = |key| master(key).map(|v| v as u16);
        let alignment = pf
            .text_alignment()
            .or_else(|| {
                crate::text_format_exception::codec::parse_alignment(inherited("alignment")?).ok()
            })
            .unwrap_or(ParagraphAlignment::Left);
        let direction = pf
            .text_direction()
            .or_else(|| {
                crate::text_format_exception::codec::parse_text_direction(inherited(
                    "textDirection",
                )?)
                .ok()
            })
            .unwrap_or(ParagraphTextDirection::LeftToRight);
        let enabled = pf
            .bullet_flags()
            .filter(|_| pf.masks() & 1 != 0)
            .map(|b| b.has_bullet())
            .or_else(|| {
                self.lookup(level, |l| {
                    if l.paragraph.property_mask & 1 == 0 {
                        return None;
                    }
                    Some(l.paragraph.get_value("paragraph.flags")? & 1 != 0)
                })
            });
        let bullet = pf
            .bullet_char()
            .or_else(|| inherited("bullet.char"))
            .and_then(|c| char::from_u32(u32::from(c)));
        let spacing = |explicit: Option<i16>, key, default| {
            Some(explicit.unwrap_or_else(|| master(key).unwrap_or(default) as i16))
        };
        ParagraphFormat {
            alignment: Some(alignment),
            direction: Some(direction),
            level: Some(level),
            line: spacing(pf.line_spacing(), "linespacing", 100),
            before: spacing(pf.space_before(), "spacebefore", 0),
            after: spacing(pf.space_after(), "spaceafter", 0),
            bullet: enabled.and_then(|on| if on { bullet.map(Some) } else { Some(None) }),
        }
    }
}

fn omit<T: PartialEq>(requested: &mut Option<T>, current: Option<T>) {
    if *requested == current {
        *requested = None;
    }
}
