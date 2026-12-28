//! Reads a PPT presentation into the neutral model.
//!
//! Shapes come from the OfficeArt drawing of each slide and master
//! ([MS-ODRAW]): geometry, fill and outline from the property tables, text
//! from the `ClientTextbox` records or the slide-list text body they
//! reference ([MS-PPT] 2.9.78), placeholders from the client data.

mod inheritance;
mod sounds;
use inheritance::{BulletLosses, BulletStyle, Level, MasterText, nondefault_wrap};

use std::collections::HashMap;

use litchi_core::{FileFormat, RGBColor};
use litchi_ppt::odraw::prop::{ColorRef, Id, Props};
use litchi_ppt::odraw::{self, Kind, ShapeExt as _};
use litchi_ppt::text_run::{
    ParagraphAlignment, ParagraphRunFormatting, TextRunExtractor, TextRunFormatting,
};
use litchi_ppt::{Presentation, Record, RecordType};
use litchi_pptx::animations::{
    Direction as PptxDirection, Effect as PptxEffect, EffectInstance, Sequence, Trigger,
};

use super::model::{
    Align, Arrow, ArrowHead, ArrowSize, BodyProps, Bullet, Cell, ClickSite, Color, ColorScheme,
    Comment, Crop, CustomShow, Dash, Deck, Direction, Fill, Geometry, Image, ImageRef, Layout,
    LayoutRole, Line, Link, ListStyle, Master, MediaKind, Opaque, OpaquePayload, ParaProps,
    Paragraph, Placeholder, PlaceholderKind, Run, RunProps, SchemeSlot, Shape, ShapeKind, Slide,
    Spacing, Speed, Table, TextBody, Theme, Transition, TransitionEffect, Xfrm,
};
use super::model::{PictureFormat, Preset};
use super::presets;
use crate::error::{Error, Result};
use crate::report::{Category, Location, Reason, Recorder, ShapeContainer};

/// EMUs per PPT master unit, times two (one master unit is 1587.5 EMUs).
const EMU_PER_MASTER_X2: i64 = 3175;

/// Master units to EMUs, rounding half away from zero.
pub(super) fn master_to_emu(value: i64) -> i64 {
    let doubled = value.saturating_mul(EMU_PER_MASTER_X2);
    if doubled >= 0 {
        (doubled + 1) / 2
    } else {
        (doubled - 1) / 2
    }
}

fn read_error(error: litchi_ppt::Error) -> Error {
    Error::read(FileFormat::Ppt, error)
}

fn legacy_animation_effect(
    effect: litchi_ppt::animation::LegacyAnimationEffect,
) -> Option<PptxEffect> {
    use litchi_ppt::animation::LegacyAnimationEffect as Legacy;
    Some(match effect {
        Legacy::Fade => PptxEffect::Fade,
        Legacy::Wipe => PptxEffect::Wipe,
        Legacy::Cut => PptxEffect::Appear,
        Legacy::Dissolve => PptxEffect::Fade,
        Legacy::Blinds => PptxEffect::Split,
        Legacy::Checker => PptxEffect::Split,
        Legacy::Cover => PptxEffect::FlyIn,
        Legacy::Pull => PptxEffect::FlyIn,
        Legacy::RandomBars => PptxEffect::Wipe,
        Legacy::Strips => PptxEffect::Wipe,
        Legacy::Zoom => PptxEffect::Zoom,
        Legacy::Fly => PptxEffect::FlyIn,
        Legacy::Split => PptxEffect::Split,
        Legacy::Diamond => PptxEffect::Split,
        Legacy::Plus => PptxEffect::Split,
        Legacy::Wedge => PptxEffect::Wipe,
        Legacy::Wheel => PptxEffect::Wipe,
        Legacy::Circle => PptxEffect::Wipe,
        Legacy::Random | Legacy::Flash => return None,
    })
}

fn legacy_animation_direction(
    effect: litchi_ppt::animation::LegacyAnimationEffect,
    value: u8,
) -> Option<PptxDirection> {
    use litchi_ppt::animation::LegacyAnimationEffect as Legacy;
    match effect {
        Legacy::Fade | Legacy::Cut | Legacy::Dissolve => None,
        Legacy::Wipe | Legacy::RandomBars | Legacy::Strips => match value {
            0 => Some(PptxDirection::Right),
            1 => Some(PptxDirection::Down),
            2 => Some(PptxDirection::Left),
            3 => Some(PptxDirection::Up),
            _ => None,
        },
        Legacy::Fly | Legacy::Cover | Legacy::Pull => match value {
            0 => Some(PptxDirection::Left),
            1 => Some(PptxDirection::Up),
            2 => Some(PptxDirection::Right),
            3 => Some(PptxDirection::Down),
            4 => Some(PptxDirection::UpLeft),
            5 => Some(PptxDirection::UpRight),
            6 => Some(PptxDirection::DownLeft),
            7 => Some(PptxDirection::DownRight),
            _ => None,
        },
        Legacy::Zoom => match value {
            0 => Some(PptxDirection::Out),
            1 => Some(PptxDirection::In),
            _ => None,
        },
        Legacy::Split => match value {
            0 => Some(PptxDirection::HorizontalIn),
            1 => Some(PptxDirection::HorizontalOut),
            2 => Some(PptxDirection::VerticalIn),
            3 => Some(PptxDirection::VerticalOut),
            _ => None,
        },
        Legacy::Blinds | Legacy::Checker => match value {
            0 => Some(PptxDirection::HorizontalIn),
            1 => Some(PptxDirection::VerticalIn),
            _ => None,
        },
        Legacy::Diamond | Legacy::Plus | Legacy::Wedge | Legacy::Wheel | Legacy::Circle => None,
        Legacy::Random | Legacy::Flash => None,
    }
}

fn slide_animations(
    shapes: &[Shape],
    slide: &litchi_ppt::Slide<'_>,
    index: usize,
    recorder: &mut Recorder<'_>,
) -> Result<Option<Sequence>> {
    let mut sequence = Sequence::new();
    // The animations are read only for the conversion. A slide whose
    // animation records do not decode keeps every other content, and its
    // animations are a finding, as an unreadable shape is.
    let animations = match slide.animations() {
        Ok(animations) => animations,
        Err(
            error @ (litchi_ppt::Error::Limit { .. }
            | litchi_ppt::Error::ResourceLimit(_)
            | litchi_ppt::Error::AllocationFailed(_)
            | litchi_ppt::Error::Io(_)
            | litchi_ppt::Error::Ole(_)),
        ) => return Err(read_error(error)),
        Err(_) => {
            recorder.dropped(
                Category::Animations,
                Location::Slide { slide: index },
                Reason::UnreadableSource,
            )?;
            return Ok(None);
        },
    };
    let location = Location::Slide { slide: index };
    match slide.animation_extension() {
        Ok(Some(extension)) => {
            let builds = extension
                .build_list
                .as_ref()
                .is_some_and(|b| !b.builds.is_empty());
            if builds {
                recorder.dropped(Category::Animations, location, Reason::NotYetSupported)?;
            }
            if let Some(tree) = &extension.time_node
                && (!tree.children.is_empty()
                    || tree.behavior.is_some()
                    || tree.visual_target.is_some()
                    || !tree.sub_effects.is_empty())
            {
                if !builds
                    && let Some(converted) = super::animation::read_clicks(tree, shapes, animations)
                    && extension.animation_hash_atom().is_none_or(|stored| {
                        litchi_ppt::animation::Hash10::from_animations(animations)
                            .is_ok_and(|hash| hash == stored)
                    })
                {
                    // The legacy fallback and extended tree describe the
                    // same effects. Never emit both for the same target.
                    recorder.degraded(Category::Animations, location, Reason::Approximated)?;
                    recorder.converted(Category::Animations, converted.len() as u64);
                    return Ok(Some(converted));
                }
                recorder.dropped(Category::Animations, location, Reason::NotYetSupported)?;
            }
        },
        Ok(None) => {},
        Err(
            error @ (litchi_ppt::Error::Limit { .. }
            | litchi_ppt::Error::ResourceLimit(_)
            | litchi_ppt::Error::AllocationFailed(_)
            | litchi_ppt::Error::Io(_)
            | litchi_ppt::Error::Ole(_)),
        ) => return Err(read_error(error)),
        Err(_) => recorder.dropped(Category::Animations, location, Reason::UnreadableSource)?,
    }
    for animation in animations {
        let Some(atom) = animation.animation.legacy_atom.as_ref() else {
            recorder.dropped(
                Category::Animations,
                Location::Slide { slide: index },
                Reason::NotYetSupported,
            )?;
            continue;
        };
        let Some(effect) = legacy_animation_effect(atom.effect) else {
            recorder.dropped(
                Category::Animations,
                Location::Slide { slide: index },
                Reason::NotYetSupported,
            )?;
            continue;
        };
        let mut converted = EffectInstance::new(animation.shape_id, effect)
            .with_trigger(if atom.automatic {
                Trigger::AfterPrevious
            } else {
                Trigger::OnClick
            })
            .with_delay(u32::try_from(atom.delay_time_ms.max(0)).unwrap_or(u32::MAX));
        converted.direction = legacy_animation_direction(atom.effect, atom.effect_direction);
        sequence.add(converted);
        recorder.converted(Category::Animations, 1);
    }
    if sequence.is_empty() {
        Ok(None)
    } else {
        // Legacy shape records alone cannot establish the complete PowerPoint
        // timing tree. In particular, several distinct effects share one
        // PresentationML fallback preset.
        recorder.degraded(Category::Animations, location, Reason::Approximated)?;
        Ok(Some(sequence))
    }
}

fn attach_equation(shapes: &mut [Shape], shape_id: u32, omml: String) -> bool {
    for shape in shapes {
        if shape.id == shape_id {
            shape.equation = Some(omml);
            return true;
        }
        if let ShapeKind::Group { children, .. } = &mut shape.kind
            && attach_equation(children, shape_id, omml.clone())
        {
            return true;
        }
    }
    false
}

/// Where the shapes being read live, for findings.
#[derive(Debug, Clone, Copy)]
enum Host {
    Slide(usize),
    Master(usize),
    Layout(usize),
    NotesMaster,
    HandoutMaster,
}

impl Host {
    fn site(self, shape: u32) -> Option<ClickSite> {
        match self {
            Self::Slide(slide) => Some(ClickSite::shape(slide, shape)),
            _ => None,
        }
    }

    const fn container(self) -> ShapeContainer {
        match self {
            Self::Slide(index) => ShapeContainer::Slide(index),
            Self::Master(index) => ShapeContainer::Master(index),
            Self::Layout(index) => ShapeContainer::Layout(index),
            Self::NotesMaster => ShapeContainer::NotesMaster,
            Self::HandoutMaster => ShapeContainer::HandoutMaster,
        }
    }

    const fn location(self) -> Location {
        match self {
            Self::Slide(slide) => Location::Slide { slide },
            Self::Master(index) => Location::Master { index },
            Self::Layout(index) => Location::Layout { index },
            Self::NotesMaster => Location::NotesMaster,
            Self::HandoutMaster => Location::HandoutMaster,
        }
    }
}

/// State shared while reading one presentation.
struct Reader<'p, 'r, 'o> {
    presentation: &'p Presentation,
    recorder: &'r mut Recorder<'o>,
    fonts: Vec<String>,
    master_text: Vec<MasterText>,
    active_master: Option<usize>,
    /// BLIP store index (1-based) to model image.
    images: HashMap<u32, Option<ImageRef>>,
    deck_images: Vec<Image>,
    slide_ids: Vec<u32>,
    show_indices: HashMap<String, usize>,
    objects: HashMap<u32, litchi_ppt::embedded::object::Definition>,
    media: super::model::MediaAssets,
    objects_by_id: Option<litchi_ppt::external_media::Collection>,
    sounds: Option<litchi_ppt::sound_collection::Collection<'p>>,
    retained_media_bytes: usize,
    compact_paths: bool,
    drawing_fields: super::headers::Fields,
    saved: Option<litchi_core::metadata::Timestamp>,
    hyperlinks: Option<litchi_ppt::Hyperlinks>,
    /// The color scheme in effect for the drawing being read.
    scheme: [RGBColor; 8],
}

/// Reads `package` into a [`Deck`].
pub(crate) fn read(
    package: &litchi_ppt::Package,
    recorder: &mut Recorder<'_>,
) -> Result<super::model::SourceDeck> {
    let presentation = package.presentation().map_err(read_error)?;
    let fonts = presentation
        .fonts()
        .ok()
        .and_then(|collections| {
            collections
                .collection(litchi_ppt::FontScope::Base)
                .map(|collection| {
                    collection
                        .fonts
                        .iter()
                        .map(|font| font.name.clone())
                        .collect()
                })
        })
        .unwrap_or_default();
    let slide_ids = presentation
        .slide_directory()
        .entries()
        .iter()
        .map(litchi_ppt::SlideDirectoryEntry::slide_id)
        .collect();
    let hyperlinks = presentation.hyperlinks().ok();
    // An unreadable property-set stream costs only the properties it
    // supplies: the other stream's are carried.
    if let Some(stream) = package.unreadable_property_set() {
        recorder.unreadable_property_set(stream, true)?;
    }
    let (metadata, document_summary, thumbnail) = super::metadata::read(package, recorder)?;
    let mut reader = Reader {
        presentation: &presentation,
        recorder,
        fonts,
        master_text: Vec::new(),
        active_master: None,
        images: HashMap::new(),
        deck_images: Vec::new(),
        slide_ids,
        show_indices: HashMap::new(),
        objects: HashMap::new(),
        media: Default::default(),
        objects_by_id: None,
        sounds: None,
        retained_media_bytes: 0,
        compact_paths: false,
        drawing_fields: Default::default(),
        saved: metadata.modified.or(metadata.created),
        hyperlinks,
        scheme: default_scheme(),
    };
    let mut deck = reader.deck()?;
    deck.images = std::mem::take(&mut reader.deck_images);
    deck.metadata = Some(metadata);
    Ok(super::model::SourceDeck {
        deck,
        media: reader.media,
        actions: Default::default(),
        document_summary,
        thumbnail,
    })
}

fn default_scheme() -> [RGBColor; 8] {
    [
        RGBColor::new(0xFF, 0xFF, 0xFF),
        RGBColor::new(0, 0, 0),
        RGBColor::new(0x80, 0x80, 0x80),
        RGBColor::new(0, 0, 0),
        RGBColor::new(0xBB, 0xE0, 0xE3),
        RGBColor::new(0x33, 0x33, 0x99),
        RGBColor::new(0, 0x99, 0x99),
        RGBColor::new(0x99, 0xCC, 0x00),
    ]
}

/// The theme slot a PPT color-scheme index maps to.
pub(super) const fn scheme_slot(index: u8) -> SchemeSlot {
    match index {
        0 => SchemeSlot::Light1,
        1 => SchemeSlot::Dark1,
        2 => SchemeSlot::Light2,
        3 => SchemeSlot::Dark2,
        4 => SchemeSlot::Accent(0),
        5 => SchemeSlot::Accent(1),
        6 => SchemeSlot::Hyperlink,
        _ => SchemeSlot::FollowedHyperlink,
    }
}

/// The eight PPT scheme colors as a twelve-color theme scheme.
pub(super) fn theme_colors(scheme: &[RGBColor; 8]) -> ColorScheme {
    let [
        dark1,
        light1,
        dark2,
        light2,
        accent @ ..,
        hyperlink,
        followed_hyperlink,
    ] = litchi_ppt::theme::SLIDE_SCHEME_SLOTS.map(|slot| scheme[slot as usize]);
    ColorScheme {
        dark1,
        light1,
        dark2,
        light2,
        accent,
        hyperlink,
        followed_hyperlink,
    }
}

fn scheme_from_record(record: &Record) -> Option<[RGBColor; 8]> {
    let atoms = litchi_ppt::ColorSchemeAtom::collect(record).ok()?;
    let atom = atoms
        .iter()
        .find(|atom| atom.kind == litchi_ppt::ColorSchemeAtomKind::SlideScheme)
        .or_else(|| atoms.first())?;
    let rgb = |color: litchi_ppt::SchemeColor| RGBColor::new(color.red, color.green, color.blue);
    let scheme = &atom.scheme;
    Some([
        rgb(scheme.background),
        rgb(scheme.text_and_lines),
        rgb(scheme.shadows),
        rgb(scheme.title_text),
        rgb(scheme.fills),
        rgb(scheme.accent),
        rgb(scheme.accent_and_hyperlink),
        rgb(scheme.accent_and_followed_hyperlink),
    ])
}

/// The decoded `SlideAtom` of a slide or master.
#[derive(Debug, Clone, Copy, Default)]
struct SlideAtom {
    geometry: u32,
    master_id: u32,
    follow_master_objects: bool,
    follow_master_scheme: bool,
    follow_master_background: bool,
}

fn slide_atom(record: &Record) -> SlideAtom {
    let Some(atom) = record.find_child(RecordType::SlideAtom) else {
        return SlideAtom {
            follow_master_objects: true,
            follow_master_scheme: true,
            follow_master_background: true,
            ..SlideAtom::default()
        };
    };
    let data = atom.data.as_slice();
    let u32_at = |offset: usize| {
        data.get(offset..offset + 4)
            .and_then(|bytes| bytes.try_into().ok())
            .map_or(0, u32::from_le_bytes)
    };
    let flags = data
        .get(20..22)
        .and_then(|bytes| bytes.try_into().ok())
        .map_or(0x07, u16::from_le_bytes);
    SlideAtom {
        geometry: u32_at(0),
        master_id: u32_at(12),
        follow_master_objects: flags & 0x01 != 0,
        follow_master_scheme: flags & 0x02 != 0,
        follow_master_background: flags & 0x04 != 0,
    }
}

/// The layout role a PPT slide layout geometry corresponds to.
fn layout_role(geometry: u32) -> LayoutRole {
    match geometry {
        0x00 => LayoutRole::Title,
        0x01 => LayoutRole::TitleAndContent,
        0x07 => LayoutRole::TitleOnly,
        0x08..=0x0C => LayoutRole::TwoContent,
        0x0D => LayoutRole::Blank,
        0x0E => LayoutRole::Comparison,
        0x0F => LayoutRole::TitleAndContent,
        0x10 | 0x11 => LayoutRole::VerticalTitleAndText,
        _ => LayoutRole::Custom,
    }
}

impl Reader<'_, '_, '_> {
    fn deck(&mut self) -> Result<Deck> {
        let presentation = self.presentation;
        let atom = presentation.document_atom().ok().flatten();
        let (width, height, notes_size, first) = match &atom {
            Some(atom) => (
                master_to_emu(i64::from(atom.slide_size.width)),
                master_to_emu(i64::from(atom.slide_size.height)),
                Some((
                    master_to_emu(i64::from(atom.notes_size.width)),
                    master_to_emu(i64::from(atom.notes_size.height)),
                )),
                u32::from(atom.first_slide_number).max(1),
            ),
            None => (9_144_000, 6_858_000, None, 1),
        };
        if width > 0 && height > 0 {
            self.recorder.converted(Category::SlideSize, 1);
        }

        let mut deck = Deck {
            width: if width > 0 { width } else { 9_144_000 },
            height: if height > 0 { height } else { 6_858_000 },
            notes_size,
            first_slide_number: first,
            ..Deck::default()
        };

        // Masters: every main master, with layouts synthesized per slide
        // layout geometry; a title master becomes the title layout of the
        // main master it is based on.
        let inventory = presentation.masters().map_err(read_error)?;
        let document = presentation.live_document_ref().map_err(read_error)?;
        self.objects = super::objects::definitions(document, presentation);
        let slide_defaults = super::headers::read(
            document,
            litchi_ppt::HeaderFooterScope::PresentationSlides,
            self.recorder,
            Location::Document,
        )?;
        let print_defaults = super::headers::read(
            document,
            litchi_ppt::HeaderFooterScope::NotesAndHandouts,
            self.recorder,
            Location::Document,
        )?;
        let omit_title = atom.as_ref().is_some_and(|a| a.omit_title_place);
        let modern_master = |record: &Record| {
            record
                .find_child(RecordType::RoundTripOriginalMainMasterId12Atom)
                .is_some()
                || record
                    .find_child(RecordType::RoundTripContentMasterInfo12Atom)
                    .is_some()
        };
        let modern_print = inventory
            .main()
            .iter()
            .any(|main| modern_master(main.record()));
        let source_limits = presentation.source_limits();
        let mut master_headers = Vec::new();
        let mut master_text_losses = Vec::new();
        let mut master_ids: Vec<u32> = Vec::new();
        for (index, main) in inventory.main().iter().enumerate() {
            let record = main.record();
            let scheme = scheme_from_record(record).unwrap_or_else(default_scheme);
            self.scheme = scheme;
            let defaults = super::headers::local(
                record,
                litchi_ppt::HeaderFooterParent::MainMaster,
                index,
                slide_defaults.as_ref(),
                self.recorder,
                Location::Master { index },
            )?;
            let (mut shapes, fields) = self.drawing(
                record,
                Host::Master(index),
                &[],
                super::headers::Context {
                    saved: self.saved,
                    source: defaults.as_ref(),
                    number: None,
                },
            )?;
            let (title_style, body_style, other_style) =
                self.master_styles(record, index, &mut master_text_losses)?;
            let theme = Theme {
                name: None,
                colors: theme_colors(&scheme),
                major_latin: title_style
                    .levels
                    .first()
                    .and_then(|(_, run)| run.latin.clone()),
                minor_latin: body_style
                    .levels
                    .first()
                    .and_then(|(_, run)| run.latin.clone()),
                major_east_asian: None,
                minor_east_asian: None,
            };
            let background = self.background(record, Host::Master(index))?;
            if !modern_master(record)
                && let Some(hf) = &defaults
            {
                super::headers::apply(&mut shapes, hf, super::headers::Page::SlideMaster, false);
            }
            deck.masters.push(Master {
                header_footer: super::headers::master_flags(
                    record,
                    modern_master(record),
                    defaults.as_ref(),
                    &source_limits,
                    Location::Master { index },
                    self.recorder,
                )?,
                theme,
                shapes,
                background,
                title_style,
                body_style,
                other_style,
                layouts: Vec::new(),
            });
            master_headers.push((defaults, fields));
            master_ids.push(main.identity().master_id());
            self.recorder.converted(Category::MastersLayouts, 1);
        }
        if deck.masters.is_empty() {
            deck.masters.push(Master::default());
            master_ids.push(0);
            master_headers.push((slide_defaults, Default::default()));
        }
        deck.theme = deck.masters[0].theme.clone();
        self.recorder.converted(Category::Themes, 1);

        // Each title master can provide a distinct title layout on the same main master.
        let mut title_masters = HashMap::new();
        let mut layout_for_role = HashMap::new();
        for (index, title) in inventory.title().iter().enumerate() {
            let based_on = title.based_on().master_id();
            let master = master_ids
                .iter()
                .position(|id| *id == based_on)
                .unwrap_or(0);
            let record = title.record();
            self.scheme = scheme_from_record(record).unwrap_or_else(default_scheme);
            let layout = deck.masters[master].layouts.len();
            let defaults = super::headers::local(
                record,
                litchi_ppt::HeaderFooterParent::Slide,
                layout,
                master_headers[master].0.as_ref(),
                self.recorder,
                Location::Layout { index },
            )?;
            let (shapes, fields) = self.drawing(
                record,
                Host::Layout(index),
                &[],
                super::headers::Context {
                    saved: self.saved,
                    source: defaults.as_ref(),
                    number: None,
                },
            )?;
            let background = self.background(record, Host::Layout(index))?;
            deck.masters[master].layouts.push(Layout {
                name: Some(role_name(LayoutRole::Title).to_owned()),
                role: LayoutRole::Title,
                shapes,
                background,
                hide_master_shapes: !slide_atom(record).follow_master_objects,
            });
            title_masters.insert(
                title.identity().master_id(),
                (master, layout, defaults, fields),
            );
            self.recorder.converted(Category::MastersLayouts, 1);
        }

        for (record, dest, host) in [
            (
                inventory.notes().map(litchi_ppt::master::Notes::record),
                &mut deck.notes_master,
                Host::NotesMaster,
            ),
            (
                inventory.handout().map(litchi_ppt::master::Handout::record),
                &mut deck.handout_master,
                Host::HandoutMaster,
            ),
        ] {
            if let Some(record) = record {
                self.scheme = scheme_from_record(record).unwrap_or_else(default_scheme);
                let (mut shapes, _) = self.drawing(
                    record,
                    host,
                    &[],
                    super::headers::Context {
                        saved: self.saved,
                        source: print_defaults.as_ref(),
                        number: None,
                    },
                )?;
                if !modern_print && let Some(hf) = &print_defaults {
                    super::headers::apply(
                        &mut shapes,
                        hf,
                        super::headers::Page::PrintMaster,
                        false,
                    );
                }
                *dest = Some(super::model::PrintMaster {
                    shapes,
                    background: self.background(record, host)?,
                    theme: Theme {
                        colors: theme_colors(&self.scheme),
                        ..deck.theme.clone()
                    },
                    header_footer: super::headers::master_flags(
                        record,
                        modern_print,
                        print_defaults.as_ref(),
                        &source_limits,
                        host.location(),
                        self.recorder,
                    )?,
                });
            }
        }
        if deck.handout_master.is_some() {
            self.recorder.converted(Category::Handouts, 1);
        }
        let custom_shows = presentation.custom_shows().unwrap_or_default();

        for (i, show) in custom_shows.iter().enumerate() {
            self.show_indices.insert(show.name.clone(), i);
        }
        let slides = presentation.slides().map_err(read_error)?;
        // An equation shape must reference an embedded equation definition in
        // the document object list. Most presentations have none.
        let has_equations = self.objects.values().any(|definition| {
            definition.object.subtype == litchi_ppt::embedded::object::ObjectSubtype::Equation
                || definition
                    .program_id
                    .as_deref()
                    .is_some_and(|id| id.starts_with("Equation."))
        });
        let equations = if has_equations {
            presentation.equations().unwrap_or_default()
        } else {
            Vec::new()
        };
        debug_assert!(equations.is_sorted_by_key(litchi_ppt::equation::Equation::slide));
        let mut equations = equations.into_iter().peekable();
        for (index, slide) in slides.iter().enumerate() {
            let atom = slide_atom(slide.record());
            let title = title_masters.get(&atom.master_id);
            let master = title.map_or_else(
                || {
                    master_ids
                        .iter()
                        .position(|id| *id == atom.master_id)
                        .unwrap_or(0)
                },
                |t| t.0,
            );
            let defaults = title
                .and_then(|t| t.2.as_ref())
                .or(master_headers[master].0.as_ref());
            self.scheme = if atom.follow_master_scheme {
                scheme_from_record(
                    inventory
                        .main()
                        .get(master)
                        .map(litchi_ppt::master::Main::record)
                        .unwrap_or(slide.record()),
                )
                .unwrap_or_else(default_scheme)
            } else {
                scheme_from_record(slide.record()).unwrap_or_else(default_scheme)
            };
            let hf = super::headers::local(
                slide.record(),
                litchi_ppt::HeaderFooterParent::Slide,
                index,
                defaults,
                self.recorder,
                Location::Slide { slide: index },
            )?;
            self.active_master = Some(master);
            let number = deck.first_slide_number.saturating_add(index as u32);
            let (mut shapes, _) = self.drawing(
                slide.record(),
                Host::Slide(index),
                slide.outline_text_bodies(),
                super::headers::Context {
                    saved: self.saved,
                    source: hf.as_ref(),
                    number: Some(number),
                },
            )?;
            // [MS-PPT] 2.13.25 assigns 0x10 to a blank layout. Only
            // use it for the all-empty hint list without a newer binding.
            let native = slide.layout().filter(|_| {
                slide
                    .record()
                    .find_child(RecordType::RoundTripContentMasterId12Atom)
                    .is_none()
            });
            let role = if title.is_some() {
                LayoutRole::Title
            } else if native.is_some_and(|l| {
                l.geometry == litchi_ppt::writer::spec::SlideLayoutType::Blank
                    && l.placeholders == [0; 8]
            }) {
                LayoutRole::Blank
            } else {
                layout_role(atom.geometry)
            };
            // The legacy mapping for SL_TwoColumnsRow cannot express
            // its three content slots in the generated blank layout.
            if role == LayoutRole::Blank && atom.geometry == 0x0D {
                self.recorder.degraded(
                    Category::MastersLayouts,
                    Location::Slide { slide: index },
                    Reason::Approximated,
                )?;
            }
            let title_pair = if title.is_none()
                && native.is_some_and(|l| {
                    l.geometry == litchi_ppt::writer::spec::SlideLayoutType::TitleSlide
                        && l.placeholders == [15, 16, 0, 0, 0, 0, 0, 0]
                }) {
                title_bounds(&shapes, &deck.masters[master].shapes)
            } else {
                None
            };
            let key = (master, role, title_pair.is_some());
            let layout = if let Some(title) = title {
                title.1
            } else if let Some(&layout) = layout_for_role.get(&key) {
                layout
            } else {
                let source = &deck.masters[master].shapes;
                let shapes = if let Some(bounds) = title_pair {
                    self.recorder.degraded(
                        Category::MastersLayouts,
                        Location::Slide { slide: index },
                        Reason::Approximated,
                    )?;
                    title_placeholders(source, bounds)
                } else {
                    layout_placeholders(source, role)
                };
                let layouts = &mut deck.masters[master].layouts;
                layouts.push(Layout {
                    name: Some(role_name(role).to_owned()),
                    role,
                    shapes,
                    background: None,
                    hide_master_shapes: false,
                });
                self.recorder.converted(Category::MastersLayouts, 1);
                let index = layouts.len() - 1;
                layout_for_role.insert(key, index);
                index
            };

            while let Some(equation) = equations.next_if(|equation| equation.slide() == index) {
                let native = match equation.equation_native() {
                    Ok(native) => native,
                    Err(_) => {
                        self.recorder.dropped(
                            Category::Equations,
                            Location::Slide { slide: index },
                            Reason::EquationConversionFailed,
                        )?;
                        continue;
                    },
                };
                if let Some(omml) = crate::shared::equation::mtef_to_omml(
                    native.as_ref(),
                    litchi_equation::OmmlHost::DrawingMl,
                    Location::Slide { slide: index },
                    self.recorder,
                )? {
                    if !attach_equation(&mut shapes, equation.shape_id(), omml) {
                        self.recorder.dropped(
                            Category::Equations,
                            Location::Slide { slide: index },
                            Reason::NotRepresentable,
                        )?;
                    }
                }
            }
            let background = if atom.follow_master_background {
                None
            } else {
                self.background(slide.record(), Host::Slide(index))?
            };
            let modern_fields = slide
                .record()
                .find_child(RecordType::RoundTripContentMasterId12Atom)
                .is_some();
            if let Some(hf) = hf
                && !modern_fields
            {
                super::headers::apply(
                    &mut shapes,
                    &hf,
                    super::headers::Page::Slide {
                        number,
                        saved: self.saved,
                        fields: title.map_or(&master_headers[master].1, |t| &t.3),
                        local: slide
                            .record()
                            .find_child(RecordType::HeadersFooters)
                            .is_some(),
                        layout: &deck.masters[master].layouts[layout].shapes,
                    },
                    omit_title && role == LayoutRole::Title,
                );
            }
            let notes = slide
                .speaker_notes()
                .ok()
                .flatten()
                .and_then(|notes| notes.text().ok().map(str::to_owned))
                .filter(|text| !text.trim().is_empty())
                .map(|text| plain_body(&text));
            if notes.is_some() {
                self.recorder.converted(Category::SpeakerNotes, 1);
            }
            self.slide_sounds(slide, index)?;
            let timing = slide.timing();
            let transition = slide
                .transition()
                .ok()
                .flatten()
                .and_then(|info| self.transition(&info, timing.as_ref(), index).transpose())
                .transpose()?;
            let comments = slide
                .comments()
                .unwrap_or_default()
                .into_iter()
                .map(|comment| Comment {
                    author: comment.author,
                    initials: comment.initials,
                    text: comment.text,
                    x: master_to_emu(i64::from(comment.x)),
                    y: master_to_emu(i64::from(comment.y)),
                    date: (comment.year > 0).then_some((
                        comment.year,
                        comment.month,
                        comment.day,
                        comment.hour,
                        comment.minute,
                        comment.second,
                    )),
                })
                .collect::<Vec<_>>();
            self.recorder
                .converted(Category::Comments, comments.len() as u64);
            let animations = slide_animations(&shapes, slide, index, self.recorder)?;
            let hidden = timing.as_ref().is_some_and(|timing| timing.hidden);
            deck.slides.push(Slide {
                hide_master_shapes: !atom.follow_master_objects,
                hidden,
                master,
                layout: Some(layout),
                shapes,
                background,
                notes,
                transition,
                timing: animations,
                comments,
            });
        }
        if presentation.has_vba_project() {
            // A .pptx cannot hold a VBA project.
            self.recorder.dropped(
                Category::Macros,
                Location::Document,
                Reason::NotRepresentable,
            )?;
        }
        if presentation
            .fonts()
            .is_ok_and(|fonts| fonts.has_embedded_fonts())
        {
            self.recorder
                .dropped(Category::Fonts, Location::Document, Reason::NotYetSupported)?;
        }
        for show in custom_shows {
            deck.custom_shows.push(CustomShow {
                name: show.name,
                slides: show.slide_indices,
            });
            self.recorder.converted(Category::SlideShows, 1);
        }
        for (index, (styles, master)) in self.master_text.iter().zip(&mut deck.masters).enumerate()
        {
            if styles.apply_resets(master) {
                self.recorder.degraded(
                    Category::CharacterFormatting,
                    Location::Master { index },
                    Reason::UnmappedSourceItem {
                        name: "TxMasterStyleAtom.baselineInheritance".into(),
                    },
                )?;
            }
        }
        // Keep slide-specific losses first. Shared master settings may
        // affect many levels and slides, so report each field once per master.
        for (index, category, name) in master_text_losses {
            self.recorder
                .unmapped(category, Location::Master { index }, name)?;
        }
        Ok(deck)
    }

    /// The title, body and other text styles of a main master.
    fn master_styles(
        &mut self,
        record: &Record,
        index: usize,
        losses: &mut Vec<(usize, Category, &'static str)>,
    ) -> Result<(ListStyle, ListStyle, ListStyle)> {
        let mut text = MasterText::default();
        let first = losses.len();
        let location = Location::Master { index };
        for atom in record.find_children(RecordType::TxMasterStyleAtom) {
            let Ok(style) = litchi_ppt::TextMasterStyle::parse(atom.data.as_slice(), atom.instance)
            else {
                self.recorder.dropped(
                    Category::MastersLayouts,
                    location,
                    Reason::UnreadableSource,
                )?;
                continue;
            };
            if !matches!(style.text_type, 0 | 1 | 4..=8) {
                continue;
            }
            let levels = &mut text.kinds[usize::from(style.text_type)];
            levels.resize_with(style.levels.len(), Level::default);
            for (ordinal, level) in style.levels.iter().enumerate() {
                let paragraph = &level.paragraph;
                let character = &level.character;
                let value = |collection: &litchi_ppt::TextPropCollection, name: &str| {
                    collection.get_value(name)
                };
                let mut para = ParaProps {
                    align: value(paragraph, "alignment").and_then(alignment_from_raw),
                    right_to_left: value(paragraph, "textDirection").and_then(|v| match v {
                        0 => Some(false),
                        1 => Some(true),
                        _ => None,
                    }),
                    ..ParaProps::default()
                };
                let margin = value(paragraph, "text.offset");
                let bullet_offset = value(paragraph, "bullet.offset");
                para.margin_left = margin.map(|value| master_to_emu(i64::from(value)));
                para.line_spacing = value(paragraph, "linespacing").and_then(spacing);
                para.space_before = value(paragraph, "spacebefore").and_then(spacing);
                para.space_after = value(paragraph, "spaceafter").and_then(spacing);
                let bullet = BulletStyle::master(paragraph);
                let mut run = RunProps::default();
                let flag = |mask: u32| {
                    let flags = value(character, "char.flags")?.cast_unsigned();
                    (character.property_mask & mask != 0).then_some(flags & mask != 0)
                };
                run.bold = flag(0x01);
                run.italic = flag(0x02);
                run.underline = flag(0x04);
                run.strike = flag(0x100);
                run.baseline = value(character, "superscript")
                    .filter(|v| (-100..=100).contains(v))
                    .map(|v| v * 1000);
                run.size = value(character, "font.size")
                    .filter(|size| *size > 0)
                    .map(|size| size.unsigned_abs() * 100);
                let font = |name| value(character, name).and_then(|index| self.font_name(index));
                let ansi = font("ansi.font.index");
                run.latin = font("font.index").or_else(|| ansi.clone());
                run.east_asian = font("asian.font.index");
                run.symbol = font("symbol.font.index");
                for (present, category, field) in [
                    (
                        value(character, "superscript").is_some_and(|v| !(-100..=100).contains(&v)),
                        Category::CharacterFormatting,
                        "TxMasterStyleAtom.baseline",
                    ),
                    (
                        value(paragraph, "textDirection").is_some_and(|v| !matches!(v, 0 | 1)),
                        Category::ParagraphFormatting,
                        "TxMasterStyleAtom.textDirection",
                    ),
                    (
                        value(character, "asian.font.index")
                            .is_some_and(|v| v != 65535 && run.east_asian.is_none()),
                        Category::Fonts,
                        "TxMasterStyleAtom.asian.font.index",
                    ),
                    (
                        ansi.is_some() && ansi != run.latin,
                        Category::Fonts,
                        "TxMasterStyleAtom.ansi.font.index",
                    ),
                    (
                        flag(0x10) == Some(true),
                        Category::CharacterFormatting,
                        "TxMasterStyleAtom.shadow",
                    ),
                    (
                        flag(0x200) == Some(true),
                        Category::CharacterFormatting,
                        "TxMasterStyleAtom.emboss",
                    ),
                    (
                        value(paragraph, "wrapFlags")
                            .is_some_and(|v| nondefault_wrap(paragraph.property_mask, v as u16)),
                        Category::ParagraphFormatting,
                        "TxMasterStyleAtom.wrapFlags",
                    ),
                    (
                        !paragraph.tab_stops.is_empty(),
                        Category::ParagraphFormatting,
                        "TxMasterStyleAtom.tabStops",
                    ),
                    // The implicit DrawingML tab interval is one inch (576 master units).
                    (
                        value(paragraph, "defaultTabSize").is_some_and(|size| size != 576),
                        Category::ParagraphFormatting,
                        "TxMasterStyleAtom.defaultTabSize",
                    ),
                ] {
                    if present && !losses[first..].iter().any(|&(_, _, name)| name == field) {
                        losses.push((index, category, field));
                    }
                }
                run.color = value(character, "font.color").and_then(|raw| self.text_color(raw));
                let index = level.explicit_level.map_or(ordinal, usize::from);
                levels[index] = Level {
                    baseline_reset: false,
                    para,
                    run,
                    bullet,
                    offset: bullet_offset.map(|v| master_to_emu(i64::from(v))),
                };
            }
        }
        text.resolve(self);
        // Only the base styles are written directly. Placeholder exceptions
        // are checked with their body/title defaults at the point of use.
        for kind in [0, 1, 4] {
            for level in &text.kinds[kind] {
                for (lost, field) in level.bullet.losses(self).into_iter().chain([(
                    level.bullet.absolute_size(),
                    "TxMasterStyleAtom.bullet.size.points",
                )]) {
                    if lost && !losses[first..].iter().any(|&(_, _, n)| n == field) {
                        losses.push((index, Category::ParagraphFormatting, field));
                    }
                }
            }
        }
        let style = |kind: usize| ListStyle {
            levels: text.kinds[kind]
                .iter()
                .map(|l| (l.para.clone(), l.run.clone()))
                .collect(),
        };
        let styles = (style(0), style(1), style(4));
        self.master_text.push(text);
        Ok(styles)
    }

    fn font_name(&self, index: i32) -> Option<String> {
        let index = usize::try_from(index).ok()?;
        self.fonts
            .get(index)
            .filter(|name| !name.is_empty())
            .cloned()
    }

    /// A text `ColorIndexStruct`: the high byte selects a scheme entry, or
    /// 0xFE marks direct RGB.
    fn text_color(&self, raw: i32) -> Option<Color> {
        let raw = raw.cast_unsigned();
        let index = (raw >> 24) as u8;
        let rgb = RGBColor::new(raw as u8, (raw >> 8) as u8, (raw >> 16) as u8);
        match index {
            0xFE => Some(Color::Rgb(rgb)),
            0..=7 => Some(Color::Scheme(
                scheme_slot(index),
                self.scheme[usize::from(index)],
            )),
            _ => None,
        }
    }

    /// An OfficeArt color reference resolved against the current scheme.
    fn office_color(&self, color: ColorRef) -> Option<Color> {
        let raw = color.raw();
        let flags = color.flags();
        if flags & 0x08 != 0 {
            let index = (raw & 0xFF) as u8;
            return (index < 8)
                .then(|| Color::Scheme(scheme_slot(index), self.scheme[usize::from(index)]));
        }
        if flags & 0x10 != 0 {
            // A system color index or a reference to another property.
            return None;
        }
        let (red, green, blue) = (raw as u8, (raw >> 8) as u8, (raw >> 16) as u8);
        Some(Color::Rgb(RGBColor::new(red, green, blue)))
    }

    /// The shapes of a slide or master drawing.
    fn drawing(
        &mut self,
        record: &Record,
        host: Host,
        outline: &[litchi_ppt::OutlineTextBody],
        context: super::headers::Context<'_>,
    ) -> Result<(Vec<Shape>, super::headers::Fields)> {
        let Some(drawing) = record.find_child(RecordType::PPDrawing) else {
            return Ok(Default::default());
        };
        let parsed = match odraw::parse(drawing.data.as_slice(), &odraw::Limits::default()) {
            Ok(parsed) => parsed,
            Err(_) => {
                self.recorder.dropped(
                    Category::Shapes,
                    host.location(),
                    Reason::UnreadableSource,
                )?;
                return Ok(Default::default());
            },
        };
        self.compact_paths = super::geometry::dense(&parsed);
        let mut shapes = Vec::with_capacity(parsed.len());
        // Number the source drawing in preorder. Group and table children
        // share the containing slide or master's index space.
        let mut next = 0;
        for shape in &parsed {
            if let Some(converted) = self.shape(shape, host, &mut next, outline, 0, context)? {
                shapes.push(converted);
            }
        }
        Ok((shapes, std::mem::take(&mut self.drawing_fields)))
    }

    /// The background fill of a slide or master drawing.
    fn background(&mut self, record: &Record, host: Host) -> Result<Option<Fill>> {
        let Some(drawing) = record.find_child(RecordType::PPDrawing) else {
            return Ok(None);
        };
        let bytes = drawing.data.as_slice();
        let Ok(parsed) = odraw::parse_drawing(bytes, &odraw::Limits::default()) else {
            return Ok(None);
        };
        for root in parsed.records() {
            let Ok(container) = odraw::Container::try_new(root.clone()) else {
                continue;
            };
            let Ok(children) = container.find_all(odraw::RecordKind::SpContainer) else {
                continue;
            };
            for child in children {
                let Some(start) = child
                    .data_offset(bytes)
                    .and_then(|offset| offset.checked_sub(8))
                else {
                    continue;
                };
                let end = start
                    .saturating_add(8)
                    .saturating_add(usize::try_from(child.len()).unwrap_or(usize::MAX));
                let Some(slice) = bytes.get(start..end) else {
                    continue;
                };
                let Ok(shapes) = odraw::parse(slice, &odraw::Limits::default()) else {
                    continue;
                };
                for shape in &shapes {
                    if shape.flags().contains(odraw::Flags::BACKGROUND) {
                        let fill = self.fill(shape, host.location())?;
                        if !matches!(fill, Fill::Inherit) {
                            self.recorder.converted(Category::Backgrounds, 1);
                            return Ok(Some(fill));
                        }
                    }
                }
            }
        }
        Ok(None)
    }

    #[allow(
        clippy::too_many_lines,
        reason = "one dispatch over the OfficeArt shape families"
    )]
    fn shape(
        &mut self,
        shape: &odraw::Shape<'_>,
        host: Host,
        next: &mut usize,
        outline: &[litchi_ppt::OutlineTextBody],
        depth: usize,
        context: super::headers::Context<'_>,
    ) -> Result<Option<Shape>> {
        let location = Location::Shape {
            container: host.container(),
            index: *next,
        };
        *next += 1;
        if depth > 32 {
            self.recorder
                .dropped(Category::Shapes, location, Reason::UnreadableSource)?;
            return Ok(None);
        }
        let flags = shape.flags();
        if flags.contains(odraw::Flags::DELETED) || flags.contains(odraw::Flags::BACKGROUND) {
            return Ok(None);
        }
        let props = shape.props();
        let spt = shape.native_kind().raw();
        let anchor = odraw::anchor(shape).ok().flatten();
        let rotation_degrees = props
            .get_int(Id::Rotation)
            .map_or(0.0, |fixed| f64::from(fixed) / 65536.0);
        let xfrm = anchor.map(|anchor| {
            let (mut x, mut y) = (i64::from(anchor.left()), i64::from(anchor.top()));
            let (mut cx, mut cy) = (i64::from(anchor.width()), i64::from(anchor.height()));
            let normalized = rotation_degrees.rem_euclid(360.0);
            // OfficeArt stores the bounds of a shape turned by 45 to 135 or
            // 225 to 315 degrees with width and height exchanged.
            if (45.0..135.0).contains(&normalized) || (225.0..315.0).contains(&normalized) {
                let (center_x, center_y) = (x * 2 + cx, y * 2 + cy);
                std::mem::swap(&mut cx, &mut cy);
                x = (center_x - cx) / 2;
                y = (center_y - cy) / 2;
            }
            let scale = depth == 0;
            // Top-level anchors are in master units; group children use their
            // group's own coordinate space, kept as it is.
            let convert = |value: i64| if scale { master_to_emu(value) } else { value };
            Xfrm {
                x: convert(x),
                y: convert(y),
                cx: convert(cx),
                cy: convert(cy),
                rotation: (normalized * 60000.0).round() as i32,
                flip_h: flags.contains(odraw::Flags::FLIP_H),
                flip_v: flags.contains(odraw::Flags::FLIP_V),
            }
        });
        let name = odraw_name(shape);
        let description = property_text(props, Id::GroupDescription);
        let hidden = props
            .get_int(Id::from(0x03bfu16))
            .filter(|flags| flags & 0x20000 != 0)
            .map_or_else(
                || props.get_bool(Id::from(0x03BEu16)).unwrap_or(false),
                |flags| flags & 2 != 0,
            );
        let placeholder = shape
            .placeholder()
            .ok()
            .flatten()
            .and_then(|placeholder| placeholder_kind(placeholder.kind))
            .or_else(|| {
                use litchi_ppt::HeaderFooterPlaceholder as H;
                let metadata = shape.powerpoint12_shape_metadata().ok()??;
                Some(match metadata.header_footer? {
                    H::Date => PlaceholderKind::Date,
                    H::Footer => PlaceholderKind::Footer,
                    H::Header => PlaceholderKind::Header,
                    H::SlideNumber => PlaceholderKind::SlideNumber,
                })
            })
            .map(|kind| Placeholder { kind, index: 0 });
        let actions = shape.interactions().unwrap_or_default();
        self.shape_sounds(&actions, host, shape.id(), location)?;
        let site = host.site(shape.id());
        let click = self.click(&actions).map(|(link, tip)| {
            if let (Some(site), Some(tip)) = (site, tip) {
                self.media.screen_tips.insert(site, tip);
            }
            link
        });

        if actions.iter().any(|a| lost_link(a, click.is_some())) {
            self.recorder.unmapped(
                Category::Hyperlinks,
                location,
                "unresolved shape hyperlink or hover action",
            )?;
        }

        // On save PowerPoint can replace a picture without a poster by a
        // rectangle, retaining its play action and external-object reference.
        let kind = if actions
            .iter()
            .any(|a| a.action == litchi_ppt::InteractionAction::Media)
            && shape.external_object_id().ok().flatten().is_some()
        {
            Kind::Picture
        } else {
            shape.kind()
        };
        let mut converted = match kind {
            Kind::Group | Kind::Table => {
                let bounds = shape.group_bounds().copied();
                if kind == Kind::Table {
                    if let Some(table) = self.table(shape, host, *next, outline, context)? {
                        *next += shape.children().len();
                        let mut table_shape = Shape::new(shape.id(), ShapeKind::Table(table));
                        table_shape.xfrm = xfrm;
                        table_shape.name = name;
                        table_shape.description = description;
                        table_shape.hidden = hidden;
                        table_shape.click = click;
                        self.recorder.converted(Category::Shapes, 1);
                        return Ok(Some(table_shape));
                    }
                }
                let mut children = Vec::new();
                for child in shape.children() {
                    if let Some(converted) =
                        self.shape(child, host, next, outline, depth + 1, context)?
                    {
                        children.push(converted);
                    }
                }
                let child = bounds.map_or((0, 0, 0, 0), |bounds| {
                    (
                        i64::from(bounds.left),
                        i64::from(bounds.top),
                        i64::from(bounds.width().unwrap_or(0)),
                        i64::from(bounds.height().unwrap_or(0)),
                    )
                });
                Shape::new(shape.id(), ShapeKind::Group { children, child })
            },
            Kind::Picture => {
                let frame = shape.frame_kind().unwrap_or_default();
                let blip = props
                    .get_int(Id::BlipToDisplay)
                    .and_then(|value| u32::try_from(value).ok());
                let image = match blip {
                    Some(blip) => self.image(blip, location)?,
                    None => None,
                };
                match (frame, image) {
                    (odraw::FrameKind::Picture, Some(image)) => {
                        let crop = Crop {
                            left: crop_fraction(props.get_int(Id::BlipCropFromLeft)),
                            top: crop_fraction(props.get_int(Id::BlipCropFromTop)),
                            right: crop_fraction(props.get_int(Id::BlipCropFromRight)),
                            bottom: crop_fraction(props.get_int(Id::BlipCropFromBottom)),
                        };
                        Shape::new(shape.id(), ShapeKind::Picture { image, crop })
                    },
                    (odraw::FrameKind::Picture, None) => {
                        // The picture was dropped; keep the frame.
                        Shape::new(shape.id(), ShapeKind::Shape { text_box: false })
                    },
                    (odraw::FrameKind::Object, image) => self.object(shape, image, location)?,
                    (odraw::FrameKind::Media, image) => {
                        let id = shape.external_object_id().ok().flatten();
                        let payload = self.media_payload(id, location)?;
                        if payload.is_none() {
                            let sound = id
                                .and_then(|id| self.objects_by_id.as_ref()?.get(id))
                                .and_then(|o| match o {
                                    litchi_ppt::external_media::Object::EmbeddedWav(wave) => {
                                        wave.sound_id
                                    },
                                    _ => None,
                                });
                            if let Some(id) = sound {
                                self.unsupported_sound(id, location)?;
                            } else {
                                self.recorder.unmapped(
                                    Category::Media,
                                    location,
                                    name.as_deref().unwrap_or("media"),
                                )?;
                            }
                        }
                        Shape::new(
                            shape.id(),
                            ShapeKind::Opaque {
                                what: Opaque::Media,
                                fallback: image,
                                payload,
                            },
                        )
                    },
                }
            },
            Kind::Line | Kind::Connector => Shape::new(shape.id(), ShapeKind::Connector),
            _ => Shape::new(
                shape.id(),
                ShapeKind::Shape {
                    text_box: spt == presets::TEXT_BOX,
                },
            ),
        };
        converted.xfrm = xfrm;
        converted.name = name;
        converted.description = description;
        converted.hidden = hidden;
        converted.placeholder = placeholder;
        converted.click = click;

        if !matches!(converted.kind, ShapeKind::Group { .. }) {
            let warp = super::geometry::text_warp(spt);
            if warp.is_none() {
                converted.geometry = self.geometry(shape, spt, xfrm, location)?;
            }
            converted.fill = if matches!(converted.kind, ShapeKind::Picture { .. }) {
                Fill::None
            } else {
                self.fill(shape, location)?
            };
            converted.line = self.line(shape, spt);
            converted.text = self.text(shape, outline, location, context, site)?;
            if let Some(text) = &mut converted.text {
                text.props = body_props(props);
            }
            if let Some(warp) = warp {
                self.word_art(&mut converted, props, warp, spt, location)?;
            }
        }
        if let ShapeKind::Opaque { .. } = converted.kind {
        } else {
            self.recorder.converted(Category::Shapes, 1);
        }
        if converted.placeholder.is_some() {
            self.recorder.converted(Category::Placeholders, 1);
        }
        Ok(Some(converted))
    }

    fn object(
        &mut self,
        shape: &odraw::Shape<'_>,
        image: Option<ImageRef>,
        location: Location,
    ) -> Result<Shape> {
        let definition = shape
            .external_object_id()
            .ok()
            .flatten()
            .and_then(|id| self.objects.get(&id));
        let is_graph = definition.is_some_and(super::objects::is_graph);
        if is_graph && let Some(definition) = definition {
            if let Some(chart) =
                litchi_ppt::chart::graph_plot(self.presentation, definition.object.persist_id)
                    .ok()
                    .as_ref()
                    .and_then(super::objects::chart)
            {
                // The datasheet and plot are editable. Graph's drawing and axis styling are not all expressible by this chart writer.
                self.recorder
                    .degraded(Category::Charts, location, Reason::Approximated)?;
                self.recorder.converted(Category::Charts, 1);
                return Ok(Shape::new(shape.id(), ShapeKind::Chart(Box::new(chart))));
            }
        }
        // A Graph chart without an exact DrawingML mapping can still be
        // opened by its OLE server from the original embedding.
        let remaining = self
            .presentation
            .source_limits()
            .max_aggregate_bytes()
            .saturating_sub(self.retained_media_bytes);
        let payload = definition.and_then(|definition| {
            super::objects::embedding(self.presentation, definition, remaining)
        });
        let what = if is_graph && payload.is_none() {
            Opaque::Chart
        } else {
            Opaque::OleObject
        };
        let mut image = image;
        if image.is_none() {
            let maximum = self
                .presentation
                .source_limits()
                .max_aggregate_bytes()
                .saturating_sub(self.retained_media_bytes)
                .saturating_sub(payload.as_ref().map_or(0, |p| p.bytes.len()));
            let preview = definition
                .and_then(|d| d.metafile.as_deref())
                .and_then(|bytes| super::objects::preview_image(bytes, false, maximum))
                .or_else(|| {
                    payload
                        .as_ref()
                        .and_then(|p| super::objects::stored_preview(&p.bytes, maximum))
                });
            if let Some(preview) = preview {
                image = Some(ImageRef(self.deck_images.len()));
                self.retained_media_bytes += preview.bytes.len();
                self.deck_images.push(preview);
            }
        }
        let category = if is_graph {
            Category::Charts
        } else {
            Category::EmbeddedObjects
        };
        if let Some(payload) = &payload {
            self.retained_media_bytes += payload.bytes.len();
            self.recorder.converted(category, 1);
        } else if image.is_some() {
            self.recorder
                .degraded(category, location, Reason::ReplacedByPicture)?;
        } else {
            self.recorder
                .dropped(category, location, Reason::UnreadableSource)?;
        }
        let mut converted = Shape::new(
            shape.id(),
            ShapeKind::Opaque {
                what,
                fallback: image,
                payload,
            },
        );
        if let Some(definition) = definition {
            converted.ole_program.clone_from(&definition.program_id);
            converted.ole_icon =
                definition.object.draw_aspect == litchi_ppt::embedded::object::DrawAspect::Icon;
        }
        Ok(converted)
    }

    fn word_art(
        &mut self,
        shape: &mut Shape,
        props: &Props<'_>,
        warp: super::model::TextPreset,
        spt: u16,
        location: Location,
    ) -> Result<()> {
        let Some(text) = property_text(props, Id::GeoTextUnicode) else {
            self.recorder
                .degraded(Category::Shapes, location, Reason::Approximated)?;
            return Ok(());
        };
        let mut body = plain_body(&text);
        body.props = body_props(props);
        let guides = super::geometry::warp_adjustments(spt, props);
        body.props.warp = Some(super::model::TextWarp {
            preset: warp,
            adjustments: guides,
        });
        let color = match &shape.fill {
            Fill::Solid {
                color,
                alpha: 100_000,
            } => Some(*color),
            Fill::Inherit | Fill::None => None,
            _ => {
                self.recorder.degraded(
                    Category::CharacterFormatting,
                    location,
                    Reason::Approximated,
                )?;
                None
            },
        };
        let style = RunProps {
            color,
            latin: property_text(props, Id::GeoTextFontFamilyName),
            size: props
                .get_int(Id::GeoTextDefaultPointSize)
                .and_then(|v| u32::try_from(i64::from(v) * 100 / 65536).ok())
                .filter(|v| *v > 0),
            bold: props.get_bool(Id::GeoTextBoldFont),
            italic: props.get_bool(Id::GeoTextItalicFont),
            underline: props.get_bool(Id::GeoTextUnderlineFont),
            strike: props.get_bool(Id::GeoTextStrikethroughFont),
            ..RunProps::default()
        };
        if matches!(shape.line, Line::Solid { .. })
            || props.get_bool(Id::GeoTextShadowFont) == Some(true)
            || props.has(Id::GeoTextRtf)
        {
            self.recorder.degraded(
                Category::CharacterFormatting,
                location,
                Reason::Approximated,
            )?;
        }
        for p in &mut body.paragraphs {
            for r in &mut p.runs {
                r.props.clone_from(&style);
            }
        }
        shape.kind = ShapeKind::Shape { text_box: true };
        shape.fill = Fill::None;
        shape.line = Line::None;
        shape.text = Some(body);
        self.recorder.converted(Category::Text, 1);
        Ok(())
    }

    fn wave_part(&mut self, id: u32, location: Location) -> Result<Option<String>> {
        let target = format!("/ppt/media/sound{id}.wav");
        if !self.media.parts.contains_key(&target) {
            if self.sounds.is_none() {
                self.sounds = self.presentation.sound_inventory().ok().flatten();
            }
            let Some(sound) = self.sounds.as_ref().and_then(|sounds| sounds.get(id)) else {
                return Ok(None);
            };
            let Some(wave) = super::wave::inspect(sound.data) else {
                return Ok(None);
            };
            wave.report(&sound.name, location, self.recorder)?;
            self.media
                .parts
                .insert(target.clone(), sound.data.to_vec().into());
        }
        Ok(Some(target))
    }

    fn media_payload(
        &mut self,
        id: Option<u32>,
        location: Location,
    ) -> Result<Option<OpaquePayload>> {
        let Some(id) = id else { return Ok(None) };
        if self.objects_by_id.is_none() {
            self.objects_by_id = self.presentation.external_media().ok().flatten();
        }
        let Some(object) = self
            .objects_by_id
            .as_ref()
            .and_then(|objects| objects.get(id))
        else {
            return Ok(None);
        };
        Ok(match object {
            litchi_ppt::external_media::Object::LinkedAudio(value) => Some(OpaquePayload {
                content_type: match value.kind {
                    litchi_ppt::external_media::LinkedAudioKind::Midi => "audio/midi",
                    litchi_ppt::external_media::LinkedAudioKind::Wav => "audio/wav",
                }
                .into(),
                bytes: Vec::new(),
                media_kind: Some(MediaKind::Audio),
                target: value.path.clone(),
            }),
            litchi_ppt::external_media::Object::Movie(value) => Some(OpaquePayload {
                content_type: match value.kind {
                    litchi_ppt::external_media::MovieKind::Avi => "video/avi",
                    litchi_ppt::external_media::MovieKind::Mci => "video/mci",
                }
                .into(),
                bytes: Vec::new(),
                media_kind: Some(MediaKind::Video),
                target: value.video.path.clone(),
            }),
            litchi_ppt::external_media::Object::EmbeddedWav(value) => {
                let Some(sound_id) = value.sound_id else {
                    return Ok(None);
                };
                let flags = &value.media;
                if flags.loop_playback || flags.rewind_after_playing || flags.narration {
                    let settings = format!(
                        "loop={}, rewind={}, narration={}",
                        flags.loop_playback, flags.rewind_after_playing, flags.narration
                    );
                    let name = self.sound_name(sound_id);
                    self.recorder.unmapped(
                        Category::Media,
                        location,
                        &format!("{name} ({settings})"),
                    )?;
                }
                let Some(target) = self.wave_part(sound_id, location)? else {
                    return Ok(None);
                };
                Some(OpaquePayload {
                    content_type: "audio/wav".into(),
                    bytes: Vec::new(),
                    media_kind: Some(MediaKind::Audio),
                    target: Some(target),
                })
            },
            litchi_ppt::external_media::Object::CdAudio(_) => None,
        })
    }

    fn click(
        &mut self,
        interactions: &[litchi_ppt::Interaction],
    ) -> Option<(Link, Option<String>)> {
        let interaction = interactions
            .iter()
            .find(|interaction| interaction.trigger == litchi_ppt::InteractionTrigger::Click)?;
        let hyperlinks = self.hyperlinks.as_ref()?;
        if interaction.action == litchi_ppt::InteractionAction::CustomShow
            || interaction.link_target == litchi_ppt::InteractionLinkTarget::CustomShow
        {
            let def = interaction.hyperlink(hyperlinks)?;
            let name = def.location.as_ref().or(def.target.as_ref())?;
            let show = *self.show_indices.get(name)?;
            self.recorder.converted(Category::Hyperlinks, 1);
            return Some((
                Link::CustomShow(show),
                def.extension.as_ref().and_then(|e| e.screen_tip.clone()),
            ));
        }
        let click =
            litchi_ppt::hyperlink::Click::resolve(interaction, hyperlinks, &self.slide_ids)?;
        let link = match click.target {
            litchi_ppt::hyperlink::Target::Url(url) => Link::Url(url),
            litchi_ppt::hyperlink::Target::Slide(position) => Link::Slide(position.get()),
            litchi_ppt::hyperlink::Target::Jump(jump) => match jump {
                litchi_ppt::InteractionJump::NextSlide => Link::NextSlide,
                litchi_ppt::InteractionJump::PreviousSlide => Link::PreviousSlide,
                litchi_ppt::InteractionJump::FirstSlide => Link::FirstSlide,
                litchi_ppt::InteractionJump::LastSlide => Link::LastSlide,
                litchi_ppt::InteractionJump::LastSlideViewed => Link::LastSlideViewed,
                litchi_ppt::InteractionJump::EndShow => Link::EndShow,
                litchi_ppt::InteractionJump::None => return None,
            },
        };
        self.recorder.converted(Category::Hyperlinks, 1);
        let tip = click.tooltip.or_else(|| {
            if interaction.action != litchi_ppt::InteractionAction::Jump {
                return None;
            }
            interaction
                .hyperlink(hyperlinks)?
                .extension
                .as_ref()?
                .screen_tip
                .clone()
        });
        Some((link, tip))
    }

    fn image(&mut self, blip: u32, location: Location) -> Result<Option<ImageRef>> {
        if let Some(known) = self.images.get(&blip) {
            return Ok(*known);
        }
        let file = self.presentation.image_at(blip).ok().flatten();
        let remaining = self
            .presentation
            .source_limits()
            .max_aggregate_bytes()
            .saturating_sub(self.retained_media_bytes);
        let bytes = file
            .as_ref()
            .and_then(|file| file.owned_file_data_within(remaining as u64).ok().flatten());
        let result = match bytes {
            Some(bytes) if !bytes.is_empty() => {
                let mut kind = PictureFormat::sniff(&bytes);
                if kind == PictureFormat::Other {
                    kind = file
                        .as_ref()
                        .and_then(|file| file.blip().ok())
                        .map(|blip| blip.kind())
                        .map_or(PictureFormat::Other, image_kind);
                }
                self.retained_media_bytes += bytes.len();
                let index = self.deck_images.len();
                self.deck_images.push(Image { bytes, kind });
                Some(ImageRef(index))
            },
            _ => {
                self.recorder
                    .dropped(Category::Images, location, Reason::UnreadableSource)?;
                None
            },
        };
        self.images.insert(blip, result);
        Ok(result)
    }

    fn geometry(
        &mut self,
        shape: &odraw::Shape<'_>,
        spt: u16,
        xfrm: Option<Xfrm>,
        location: Location,
    ) -> Result<Option<Geometry>> {
        let props = shape.props();
        if props.has(Id::Vertices) || props.has(Id::SegmentInfo) {
            if let Some((path, approximate)) = super::geometry::freeform(props, self.compact_paths)
            {
                if approximate {
                    self.recorder
                        .degraded(Category::Shapes, location, Reason::Approximated)?;
                }
                return Ok(Some(path));
            }
            self.recorder
                .degraded(Category::Shapes, location, Reason::Approximated)?;
        }
        if spt == presets::NOT_PRIMITIVE {
            return Ok(Some(Geometry::Preset {
                preset: Preset::Rect,
                adjust: Vec::new(),
            }));
        }
        let Some(preset) = presets::from_officeart(spt) else {
            self.recorder
                .degraded(Category::Shapes, location, Reason::Approximated)?;
            return Ok(Some(Geometry::Preset {
                preset: Preset::Rect,
                adjust: Vec::new(),
            }));
        };
        let adjust = match super::geometry::adjustments(spt, props, xfrm) {
            Some(adjust) => adjust,
            None => {
                self.recorder
                    .degraded(Category::Shapes, location, Reason::Approximated)?;
                Vec::new()
            },
        };
        Ok(Some(Geometry::Preset { preset, adjust }))
    }

    fn fill(&mut self, shape: &odraw::Shape<'_>, location: Location) -> Result<Fill> {
        let props = shape.props();
        let spt = shape.native_kind().raw();
        // Placeholders take the master's unfilled, unlined default.
        let placeholder = shape.placeholder().ok().flatten().is_some();
        let default_filled =
            !placeholder && !matches!(spt, presets::TEXT_BOX | 20) && shape.kind() != Kind::Line;
        let filled = props.get_bool(Id::Filled).unwrap_or(default_filled);
        if !filled {
            return Ok(Fill::None);
        }
        let color = props
            .get_color(Id::FillColor)
            .and_then(|color| self.office_color(color))
            .unwrap_or(Color::Rgb(RGBColor::new(0xFF, 0xFF, 0xFF)));
        let alpha = props.get_int(Id::FillOpacity).map_or(100_000, |opacity| {
            (i64::from(opacity) * 100_000 / 65_536).clamp(0, 100_000) as u32
        });
        let fill_type = props.get_int(Id::FillType).unwrap_or(0);
        Ok(match fill_type {
            1 => Fill::Pattern {
                foreground: color,
                background: props
                    .get_color(Id::FillBackColor)
                    .and_then(|color| self.office_color(color))
                    .unwrap_or(Color::Rgb(RGBColor::new(0xFF, 0xFF, 0xFF))),
            },
            2 | 3 => {
                let blip = props
                    .get_int(Id::FillBlip)
                    .and_then(|value| u32::try_from(value).ok());
                match blip {
                    Some(blip) => match self.image(blip, location)? {
                        Some(image) => Fill::Picture(image),
                        None => Fill::Solid { color, alpha },
                    },
                    None => Fill::Solid { color, alpha },
                }
            },
            4..=8 => {
                let back = props
                    .get_color(Id::FillBackColor)
                    .and_then(|color| self.office_color(color))
                    .unwrap_or(Color::Rgb(RGBColor::new(0xFF, 0xFF, 0xFF)));
                let mut stops = Vec::new();
                if let Ok(Some(shade)) = props.gradient_stops() {
                    for stop in shade.iter() {
                        if let Some(color) = self.office_color(stop.color()) {
                            let position = (i64::from(stop.position().raw()) * 100_000 / 65_536)
                                .clamp(0, 100_000)
                                as u32;
                            stops.push((position, color));
                        }
                    }
                }
                if stops.len() < 2 {
                    let focus = props.get_int(Id::FillFocus).unwrap_or(0);
                    stops = match focus {
                        100 | -100 => vec![(0, back), (100_000, color)],
                        50 | -50 => vec![(0, color), (50_000, back), (100_000, color)],
                        _ => vec![(0, color), (100_000, back)],
                    };
                }
                // OfficeArt measures the angle counterclockwise from
                // bottom-to-top; DrawingML clockwise from left-to-right.
                let angle = props
                    .get_int(Id::FillAngle)
                    .map_or(0.0, |fixed| f64::from(fixed) / 65536.0);
                let drawing = (90.0 - angle).rem_euclid(360.0);
                Fill::Gradient {
                    stops,
                    angle: (drawing * 60000.0).round() as i32,
                }
            },
            9 => Fill::Inherit,
            _ => Fill::Solid { color, alpha },
        })
    }

    fn line(&self, shape: &odraw::Shape<'_>, spt: u16) -> Line {
        let props = shape.props();
        let default_line = spt != presets::TEXT_BOX && shape.placeholder().ok().flatten().is_none();
        if !props.get_bool(Id::AnyLine).unwrap_or(default_line) {
            return Line::None;
        }
        let color = props
            .get_color(Id::LineColor)
            .and_then(|color| self.office_color(color))
            .unwrap_or(Color::Rgb(RGBColor::new(0, 0, 0)));
        let width = props.get_int(Id::LineWidth).map(i64::from);
        let dash = match props.get_int(Id::LineDashing).unwrap_or(0) {
            1 => Dash::SystemDash,
            2 => Dash::SystemDot,
            3 => Dash::SystemDashDot,
            4 => Dash::SystemDashDotDot,
            5 => Dash::Dot,
            6 => Dash::Dash,
            7 => Dash::LongDash,
            8 => Dash::DashDot,
            9 => Dash::LongDashDot,
            10 => Dash::LongDashDotDot,
            _ => Dash::Solid,
        };
        let arrow = |kind: Id, width: Id, length: Id| {
            let kind = match props.get_int(kind).unwrap_or(0) {
                1 => Arrow::Triangle,
                2 => Arrow::Stealth,
                3 => Arrow::Diamond,
                4 => Arrow::Oval,
                5 => Arrow::Open,
                _ => return None,
            };
            let size = |value: Option<i32>| match value.unwrap_or(1) {
                0 => ArrowSize::Small,
                2 => ArrowSize::Large,
                _ => ArrowSize::Medium,
            };
            Some(ArrowHead {
                kind,
                width: size(props.get_int(width)),
                length: size(props.get_int(length)),
            })
        };
        Line::Solid {
            color,
            width,
            dash,
            head: arrow(
                Id::LineStartArrowhead,
                Id::LineStartArrowWidth,
                Id::LineStartArrowLength,
            ),
            tail: arrow(
                Id::LineEndArrowhead,
                Id::LineEndArrowWidth,
                Id::LineEndArrowLength,
            ),
        }
    }

    /// The text body of a shape, from its `ClientTextbox` or the slide-list
    /// body it references.
    fn text(
        &mut self,
        shape: &odraw::Shape<'_>,
        outline: &[litchi_ppt::OutlineTextBody],
        location: Location,
        context: super::headers::Context<'_>,
        site: Option<ClickSite>,
    ) -> Result<Option<TextBody>> {
        let Some(textbox) = shape.textbox() else {
            return Ok(None);
        };
        let limits = litchi_ppt::SourceLimits::default();
        let mut records = parse_records(textbox.data(), &limits);
        if let Some(reference) = records
            .iter()
            .find(|record| record.record_type == RecordType::OutlineTextRefAtom)
        {
            let index = reference
                .data
                .as_slice()
                .get(..4)
                .and_then(|bytes| bytes.try_into().ok())
                .map(u32::from_le_bytes)
                .and_then(|index| usize::try_from(index).ok());
            records = index
                .and_then(|index| outline.get(index))
                .map(|body| parse_records(body.records(), &limits))
                .unwrap_or_default();
        }
        let mut extractor = TextRunExtractor::new();
        if extractor.extract_from_records(&records).is_err() {
            self.recorder
                .degraded(Category::Text, location, Reason::UnreadableSource)?;
            let text = shape.text().ok().flatten().unwrap_or_default();
            return Ok(Some(plain_body(&text)));
        }
        let runs = extractor.runs();
        for (present, field) in [
            (
                runs.iter()
                    .any(|run| run.formatting.shadow_explicit == Some(true)),
                "TextCFRun.shadow",
            ),
            (
                runs.iter()
                    .any(|run| run.formatting.embossed_explicit == Some(true)),
                "TextCFRun.emboss",
            ),
        ] {
            if present {
                self.recorder
                    .unmapped(Category::CharacterFormatting, location, field)?;
            }
        }
        let interactions = text_links(self, &records, location)?;
        let mut fields = HashMap::new();
        match litchi_ppt::text_metachar::metachars_from_records(&records) {
            Ok(marks) => {
                for mark in marks {
                    use litchi_ppt::MetacharKind as K;
                    let kind = match mark.kind() {
                        K::SlideNumber => super::headers::Marker::Number,
                        K::Footer => super::headers::Marker::Footer,
                        K::Header => super::headers::Marker::Header,
                        K::GenericDate => super::headers::Marker::GenericDate,
                        K::DateTime => super::headers::Marker::Date(
                            mark.datetime_format().map_or(1, |f| (f.get() + 1).min(13)),
                        ),
                        K::RtfDateTime => {
                            self.recorder.degraded(
                                Category::Fields,
                                location,
                                Reason::Approximated,
                            )?;
                            super::headers::Marker::Date(1)
                        },
                    };
                    if let std::collections::hash_map::Entry::Vacant(entry) =
                        fields.entry(mark.position() as usize)
                    {
                        entry.insert(kind);
                    } else {
                        self.recorder.degraded(
                            Category::Fields,
                            location,
                            Reason::UnreadableSource,
                        )?;
                    }
                }
            },
            Err(_) => {
                self.recorder
                    .degraded(Category::Fields, location, Reason::UnreadableSource)?
            },
        }
        let kind = records
            .iter()
            .find(|r| r.record_type == RecordType::TextHeaderAtom)
            .and_then(|r| r.data.as_slice().get(..4))
            .and_then(|b| b.try_into().ok())
            .map_or(4, |b| u32::from_le_bytes(b) as usize);
        if extractor.paragraph_runs().iter().any(|run| {
            let f = &run.formatting;
            f.wrap_flags_raw
                .is_some_and(|flags| nondefault_wrap(f.property_mask, flags))
        }) {
            self.recorder.unmapped(
                Category::ParagraphFormatting,
                location,
                "TextPFRun.wrapFlags",
            )?;
        }
        let (mut body, sites, losses) = self.paragraphs(
            kind,
            extractor.text(),
            extractor.runs(),
            extractor.paragraph_runs(),
            (&interactions, site),
            &mut fields,
        );
        if losses.absolute_size {
            self.recorder.unmapped(
                Category::ParagraphFormatting,
                location,
                "TextPFRun.bullet.size.points",
            )?;
        }
        if losses.approximated {
            self.recorder.degraded(
                Category::ParagraphFormatting,
                location,
                Reason::Approximated,
            )?;
        }
        if !sites.is_empty() {
            super::headers::resolve(&mut body, &sites, context);
            self.drawing_fields.insert(shape.id(), sites);
        }
        if !fields.is_empty() {
            self.recorder
                .degraded(Category::Fields, location, Reason::CachedValueOnly)?;
        }
        self.recorder.converted(Category::Text, 1);
        Ok(Some(body))
    }

    fn paragraphs(
        &mut self,
        kind: usize,
        text: &str,
        runs: &[litchi_ppt::text_run::TextRun],
        paragraph_runs: &[litchi_ppt::text_run::ParagraphRun],
        (links, site): (&[TextLink], Option<ClickSite>),
        fields: &mut HashMap<usize, super::headers::Marker>,
    ) -> (TextBody, Vec<super::headers::FieldSite>, BulletLosses) {
        let mut losses = BulletLosses::default();
        let mut sites = Vec::new();
        let characters: Vec<char> = text.chars().collect();
        let run_at = |position: usize| {
            runs.iter()
                .find(|run| position >= run.start_index && position < run.start_index + run.length)
                .map(|run| &run.formatting)
        };
        let paragraph_at = |position: usize| {
            paragraph_runs
                .iter()
                .find(|run| {
                    position >= run.start_index && position < run.start_index + run.length.max(1)
                })
                .map(|run| &run.formatting)
        };
        let mut remaining = links;
        let mut link_at = |position: usize| {
            while remaining
                .first()
                .is_some_and(|link| link.range.end <= position)
            {
                remaining = &remaining[1..];
            }
            remaining.iter().find(|link| link.range.contains(&position))
        };
        let mut body = TextBody::default();
        let mut utf16_position = 0usize;
        let mut start = 0usize;
        let mut index = 0usize;
        loop {
            let at_end = index >= characters.len();
            if at_end || characters[index] == '\r' {
                let formatting = paragraph_at(start);
                let mut paragraph = Paragraph {
                    props: formatting.map(|f| self.para_props(f)).unwrap_or_default(),
                    runs: Vec::new(),
                    end_props: None,
                };
                let mut current: Option<(RunProps, String)> = None;
                for (position, &character) in characters.iter().enumerate().take(index).skip(start)
                {
                    let mut props = run_at(position)
                        .map(|f| self.run_props(f))
                        .unwrap_or_default();
                    let link = link_at(utf16_position);
                    props.link = link.map(|v| v.target.clone());
                    if link.is_some_and(|v| v.range.start == utf16_position)
                        && let Some((prev, text)) = current.take()
                    {
                        paragraph.runs.push(text_run(text, prev));
                    }
                    if let (Some(site), Some(v)) = (site, link)
                        && let Some(tip) = &v.tip
                        && (v.range.start == utf16_position
                            || current.as_ref().is_none_or(|(prev, _)| *prev != props))
                    {
                        if let Some((prev, text)) = current.take() {
                            paragraph.runs.push(text_run(text, prev));
                        }
                        self.media.screen_tips.insert(
                            ClickSite {
                                run: Some((body.paragraphs.len(), paragraph.runs.len())),
                                ..site
                            },
                            tip.clone(),
                        );
                    }
                    let position_utf16 = utf16_position;
                    utf16_position += character.len_utf16();
                    if character == '*'
                        && let Some(field) = fields.remove(&position_utf16)
                    {
                        if let Some((props, text)) = current.take() {
                            paragraph.runs.push(text_run(text, props));
                        }
                        sites.push(super::headers::FieldSite {
                            paragraph: body.paragraphs.len(),
                            run: paragraph.runs.len(),
                            marker: field,
                        });
                        paragraph.runs.push(text_run(String::new(), props));
                        continue;
                    }
                    if character == '\u{b}' {
                        if let Some((props, text)) = current.take() {
                            paragraph.runs.push(text_run(text, props));
                        }
                        paragraph.runs.push(Run {
                            text: String::new(),
                            props,
                            line_break: true,
                            field: None,
                        });
                        continue;
                    }
                    match &mut current {
                        Some((current_props, text)) if *current_props == props => {
                            text.push(character)
                        },
                        _ => {
                            if let Some((props, text)) = current.take() {
                                paragraph.runs.push(text_run(text, props));
                            }
                            current = Some((props, character.to_string()));
                        },
                    }
                }
                if let Some((props, text)) = current.take() {
                    paragraph.runs.push(text_run(text, props));
                }
                utf16_position += 1; // The paragraph separator occupies one UTF-16 unit.
                let mark = run_at(index.min(characters.len().saturating_sub(1)))
                    .map(|f| self.run_props(f));
                paragraph.end_props = mark.map(|mut props| {
                    props.link = None;
                    props
                });
                self.resolve_paragraph(kind, formatting, &mut paragraph, &mut losses);
                body.paragraphs.push(paragraph);
                if at_end {
                    break;
                }
                start = index + 1;
            }
            index += 1;
        }
        // A trailing paragraph mark ends the last paragraph rather than
        // starting an empty one.
        if text.ends_with('\r') && body.paragraphs.len() > 1 {
            body.paragraphs.pop();
        }
        (body, sites, losses)
    }

    fn para_props(&self, formatting: &ParagraphRunFormatting) -> ParaProps {
        ParaProps {
            level: u8::try_from(formatting.indent_level.min(8)).unwrap_or(0),
            align: formatting.alignment.map(|alignment| match alignment {
                ParagraphAlignment::Left => Align::Left,
                ParagraphAlignment::Center => Align::Center,
                ParagraphAlignment::Right => Align::Right,
                ParagraphAlignment::Justify
                | ParagraphAlignment::JustifyLow
                | ParagraphAlignment::ThaiDistributed => Align::Justify,
                ParagraphAlignment::Distributed => Align::Distributed,
            }),
            margin_left: formatting
                .left_margin
                .map(|value| master_to_emu(i64::from(value))),
            indent: match (formatting.left_margin, formatting.indent) {
                (Some(margin), Some(indent)) => {
                    Some(master_to_emu(i64::from(indent) - i64::from(margin)))
                },
                _ => None,
            },
            line_spacing: formatting.line_spacing.map(i32::from).and_then(spacing),
            space_before: formatting.space_before.map(i32::from).and_then(spacing),
            space_after: formatting.space_after.map(i32::from).and_then(spacing),
            bullet: Bullet::Inherit,
            right_to_left: formatting.text_direction.map(|direction| {
                direction == litchi_ppt::text_run::ParagraphTextDirection::RightToLeft
            }),
        }
    }

    fn run_props(&self, formatting: &TextRunFormatting) -> RunProps {
        RunProps {
            bold: formatting.bold_explicit,
            italic: formatting.italic_explicit,
            underline: formatting.underline_explicit,
            strike: formatting.legacy_strikethrough,
            size: formatting
                .font_size
                .filter(|size| *size > 0)
                .map(|size| u32::from(size) * 100),
            color: formatting
                .font_color_raw
                .and_then(|raw| self.text_color(raw.cast_signed())),
            latin: formatting
                .font_index
                .and_then(|index| self.font_name(i32::from(index)))
                .or_else(|| {
                    formatting
                        .ansi_font_index
                        .and_then(|index| self.font_name(i32::from(index)))
                }),
            east_asian: formatting
                .asian_font_index
                .and_then(|index| self.font_name(i32::from(index))),
            complex: None,
            symbol: formatting
                .symbol_font_index
                .and_then(|index| self.font_name(i32::from(index))),
            baseline: formatting
                .baseline_position
                .map(|position| i32::from(position) * 1000),
            link: None,
        }
    }

    fn table(
        &mut self,
        shape: &odraw::Shape<'_>,
        host: Host,
        first_child: usize,
        outline: &[litchi_ppt::OutlineTextBody],
        context: super::headers::Context<'_>,
    ) -> Result<Option<Table>> {
        struct CellShape {
            left: i64,
            top: i64,
            right: i64,
            bottom: i64,
            index: usize,
        }
        let mut cells = Vec::new();
        let mut lines = Vec::new();
        for (index, child) in shape.children().iter().enumerate() {
            let Some(anchor) = odraw::anchor(child).ok().flatten() else {
                continue;
            };
            let bounds = (
                i64::from(anchor.left()),
                i64::from(anchor.top()),
                i64::from(anchor.right()),
                i64::from(anchor.bottom()),
            );
            if child.kind() == Kind::Line {
                lines.push((bounds, self.line(child, 20)));
            } else {
                cells.push(CellShape {
                    left: bounds.0,
                    top: bounds.1,
                    right: bounds.2,
                    bottom: bounds.3,
                    index,
                });
            }
        }
        if cells.is_empty() {
            return Ok(None);
        }
        let mut xs: Vec<i64> = cells
            .iter()
            .flat_map(|cell| [cell.left, cell.right])
            .collect();
        let mut ys: Vec<i64> = cells
            .iter()
            .flat_map(|cell| [cell.top, cell.bottom])
            .collect();
        xs.sort_unstable();
        xs.dedup();
        ys.sort_unstable();
        ys.dedup();
        if xs.len() < 2 || ys.len() < 2 || xs.len() > 1000 || ys.len() > 1000 {
            return Ok(None);
        }
        let columns = xs.len() - 1;
        let rows = ys.len() - 1;
        let mut grid: Vec<Vec<Option<Cell>>> = vec![vec![None; columns]; rows];
        // Wait until the grid has been accepted. Otherwise the fallback
        // group traversal would report the same child properties twice.
        for cell in cells {
            let child = &shape.children()[cell.index];
            let location = Location::Shape {
                container: host.container(),
                index: first_child + cell.index,
            };
            let (Some(column), Some(row)) = (
                xs.iter().position(|x| *x == cell.left),
                ys.iter().position(|y| *y == cell.top),
            ) else {
                continue;
            };
            let text = self
                .text(
                    child,
                    outline,
                    location,
                    context,
                    host.site(shape.id()).map(|site| ClickSite {
                        cell: Some((row, column)),
                        ..site
                    }),
                )?
                .map(|mut text| {
                    text.props = body_props(child.props());
                    text
                })
                .unwrap_or_default();
            let fill = self.fill(child, location)?;
            let end_column = xs
                .iter()
                .position(|x| *x == cell.right)
                .unwrap_or(column + 1);
            let end_row = ys.iter().position(|y| *y == cell.bottom).unwrap_or(row + 1);
            let span_columns = end_column.saturating_sub(column).max(1);
            let span_rows = end_row.saturating_sub(row).max(1);
            if row >= rows || column >= columns {
                continue;
            }
            for (r, row_cells) in grid.iter_mut().enumerate().skip(row).take(span_rows) {
                for (c, slot) in row_cells
                    .iter_mut()
                    .enumerate()
                    .skip(column)
                    .take(span_columns)
                {
                    if r == row && c == column {
                        continue;
                    }
                    *slot = Some(Cell {
                        grid_span: if r == row { 0 } else { 1 },
                        row_span: if r == row { 1 } else { 0 },
                        ..Cell::default()
                    });
                    if r != row && c != column {
                        if let Some(merged) = slot.as_mut() {
                            merged.grid_span = 0;
                            merged.row_span = 0;
                        }
                    }
                }
            }
            grid[row][column] = Some(Cell {
                text,
                fill: Some(fill),
                grid_span: u32::try_from(span_columns).unwrap_or(1),
                row_span: u32::try_from(span_rows).unwrap_or(1),
                borders: [None, None, None, None],
            });
        }
        // Border lines: a vertical line is the left border of the cells to
        // its right and the right border of those to its left; likewise for
        // horizontal lines.
        let mut table = Table {
            columns: xs
                .windows(2)
                .map(|pair| master_to_emu(pair[1] - pair[0]))
                .collect(),
            rows: Vec::with_capacity(rows),
        };
        for (row, cells) in grid.into_iter().enumerate() {
            let height = master_to_emu(ys[row + 1] - ys[row]);
            let mut converted = Vec::with_capacity(columns);
            for (column, cell) in cells.into_iter().enumerate() {
                let mut cell = cell.unwrap_or(Cell {
                    grid_span: 1,
                    row_span: 1,
                    ..Cell::default()
                });
                let (left, right, top, bottom) = (xs[column], xs[column + 1], ys[row], ys[row + 1]);
                for ((x1, y1, x2, y2), line) in &lines {
                    if x1 == x2 && y1 <= &top && y2 >= &bottom {
                        if *x1 == left {
                            cell.borders[0] = Some(line.clone());
                        }
                        if *x1 == right {
                            cell.borders[2] = Some(line.clone());
                        }
                    } else if y1 == y2 && x1 <= &left && x2 >= &right {
                        if *y1 == top {
                            cell.borders[1] = Some(line.clone());
                        }
                        if *y1 == bottom {
                            cell.borders[3] = Some(line.clone());
                        }
                    }
                }
                converted.push(cell);
            }
            table.rows.push((height, converted));
        }
        Ok(Some(table))
    }

    fn transition(
        &mut self,
        info: &litchi_ppt::transition::TransitionInfo,
        timing: Option<&litchi_ppt::ParsedSlideTiming>,
        slide: usize,
    ) -> Result<Option<Transition>> {
        use litchi_ppt::transition::{AdvanceMode, TransitionDirection, TransitionType};
        let direction = match info.direction {
            TransitionDirection::FromLeft => Some(Direction::Left),
            TransitionDirection::FromRight => Some(Direction::Right),
            TransitionDirection::FromTop => Some(Direction::Up),
            TransitionDirection::FromBottom => Some(Direction::Down),
            TransitionDirection::Horizontal
            | TransitionDirection::HorizontalIn
            | TransitionDirection::HorizontalOut => Some(Direction::Horizontal),
            TransitionDirection::Vertical
            | TransitionDirection::VerticalIn
            | TransitionDirection::VerticalOut => Some(Direction::Vertical),
            TransitionDirection::In => Some(Direction::In),
            TransitionDirection::Out => Some(Direction::Out),
            TransitionDirection::LeftDown => Some(Direction::LeftDown),
            TransitionDirection::LeftUp => Some(Direction::LeftUp),
            TransitionDirection::RightDown => Some(Direction::RightDown),
            TransitionDirection::RightUp => Some(Direction::RightUp),
            _ => None,
        };
        let mut exact = true;
        let effect = match info.transition_type {
            TransitionType::None => TransitionEffect::None,
            TransitionType::Blinds => TransitionEffect::Blinds,
            TransitionType::Box => TransitionEffect::Zoom,
            TransitionType::Checkerboard => TransitionEffect::Checker,
            TransitionType::Cover => TransitionEffect::Cover,
            TransitionType::Cut => TransitionEffect::Cut,
            TransitionType::Dissolve => TransitionEffect::Dissolve,
            TransitionType::Fade | TransitionType::AlphaFade => TransitionEffect::Fade,
            TransitionType::RandomBars => TransitionEffect::RandomBar,
            TransitionType::Split => TransitionEffect::Split,
            TransitionType::Strips => TransitionEffect::Strips,
            TransitionType::Uncover => TransitionEffect::Pull,
            TransitionType::Wipe => TransitionEffect::Wipe,
            TransitionType::Push => TransitionEffect::Push,
            TransitionType::Comb => TransitionEffect::Blinds,
            TransitionType::Wheel => TransitionEffect::Wheel,
            TransitionType::Wedge => TransitionEffect::Wedge,
            TransitionType::Zoom => TransitionEffect::Zoom,
            TransitionType::Random => TransitionEffect::Random,
            TransitionType::Newsflash => TransitionEffect::Newsflash,
            TransitionType::Diamond => TransitionEffect::Diamond,
            TransitionType::Plus => TransitionEffect::Plus,
            TransitionType::Circle => TransitionEffect::Circle,
            TransitionType::Undefined => return Ok(None),
            _ => {
                exact = false;
                TransitionEffect::Fade
            },
        };
        if matches!(
            info.transition_type,
            TransitionType::Comb | TransitionType::Box | TransitionType::Cover
        ) {
            exact = false;
        }
        if exact {
            self.recorder.converted(Category::Transitions, 1);
        } else {
            self.recorder.degraded(
                Category::Transitions,
                Location::Slide { slide },
                Reason::Approximated,
            )?;
        }
        let automatic = matches!(
            info.advance_mode,
            AdvanceMode::Automatic | AdvanceMode::Both
        );
        let after_ms = if automatic {
            info.advance_time_ms
                .or_else(|| timing.map(|timing| timing.advance_time_ms))
        } else {
            None
        };
        Ok(Some(Transition {
            effect,
            direction,
            speed: match info.speed {
                litchi_ppt::transition::TransitionSpeed::Slow => Speed::Slow,
                litchi_ppt::transition::TransitionSpeed::Medium => Speed::Medium,
                litchi_ppt::transition::TransitionSpeed::Fast => Speed::Fast,
            },
            on_click: !matches!(info.advance_mode, AdvanceMode::Automatic),
            after_ms,
        }))
    }
}

fn lost_link(action: &litchi_ppt::Interaction, resolved: bool) -> bool {
    use litchi_ppt::{InteractionAction, InteractionTrigger};
    matches!(
        action.action,
        InteractionAction::Hyperlink | InteractionAction::Jump | InteractionAction::CustomShow
    ) && (!resolved || action.trigger == InteractionTrigger::MouseOver)
}

struct TextLink {
    range: std::ops::Range<usize>,
    target: Link,
    tip: Option<String>,
}

/// Text hyperlinks of a shape, as UTF-16 ranges.
fn text_links(
    reader: &mut Reader<'_, '_, '_>,
    records: &[Record],
    location: Location,
) -> Result<Vec<TextLink>> {
    let Ok(interactions) = litchi_ppt::EscherTextboxWrapper::text_interactions_from_records(
        records,
        litchi_ppt::TextInteractionLimits::default(),
    ) else {
        reader.recorder.unmapped(
            Category::Hyperlinks,
            location,
            "unreadable text hyperlink range",
        )?;
        return Ok(Vec::new());
    };
    for text in &interactions {
        if text.interaction.sound_id != 0 {
            reader.unsupported_sound(text.interaction.sound_id, location)?;
        }
    }
    let mut links = Vec::new();
    for interaction in interactions {
        let Some((target, tip)) = reader.click(std::slice::from_ref(&interaction.interaction))
        else {
            if lost_link(&interaction.interaction, false) {
                reader.recorder.unmapped(
                    Category::Hyperlinks,
                    location,
                    "unresolved text hyperlink or hover action",
                )?;
            }
            continue;
        };
        let start = usize::try_from(interaction.range.begin()).unwrap_or(0);
        let end = usize::try_from(interaction.range.end()).unwrap_or(start);
        links.push(TextLink {
            range: start..end,
            target,
            tip,
        });
    }
    Ok(links)
}

fn text_run(text: String, props: RunProps) -> Run {
    Run {
        text,
        props,
        line_break: false,
        field: None,
    }
}

/// A body of unformatted paragraphs split at `\r` or `\n`.
pub(super) fn plain_body(text: &str) -> TextBody {
    TextBody {
        props: BodyProps::default(),
        paragraphs: text
            .split(['\r', '\n'])
            .map(|line| Paragraph {
                props: ParaProps::default(),
                runs: if line.is_empty() {
                    Vec::new()
                } else {
                    vec![text_run(line.to_owned(), RunProps::default())]
                },
                end_props: None,
            })
            .collect(),
    }
}

fn parse_records(data: &[u8], limits: &litchi_ppt::SourceLimits) -> Vec<Record> {
    let mut records = Vec::new();
    let mut offset = 0usize;
    while offset + 8 <= data.len() && records.len() < 4096 {
        match Record::parse(data, offset, limits) {
            Ok((record, consumed)) if consumed > 0 => {
                records.push(record);
                offset += consumed;
            },
            _ => break,
        }
    }
    records
}

fn spacing(value: i32) -> Option<Spacing> {
    if value >= 0 {
        // A percentage of the line.
        Some(Spacing::Percent(value.unsigned_abs().min(13_200) * 1000))
    } else {
        // Master units (eighths of a point) as hundredths of a point.
        Some(Spacing::Points(
            value.unsigned_abs().saturating_mul(100) / 8,
        ))
    }
}

fn alignment_from_raw(value: i32) -> Option<Align> {
    match value {
        0 => Some(Align::Left),
        1 => Some(Align::Center),
        2 => Some(Align::Right),
        3 | 5 | 6 => Some(Align::Justify),
        4 => Some(Align::Distributed),
        _ => None,
    }
}

fn crop_fraction(value: Option<i32>) -> i32 {
    // 16.16 fixed-point fractions of the picture.
    value.map_or(0, |fixed| {
        (i64::from(fixed) * 100_000 / 65_536).clamp(-100_000, 100_000) as i32
    })
}

fn body_props(props: &Props<'_>) -> BodyProps {
    let inset = |id: Id, default: i64| props.get_int(id).map_or(default, i64::from);
    let has_insets = [Id::TextLeft, Id::TextTop, Id::TextRight, Id::TextBottom]
        .iter()
        .any(|id| props.get_int(*id).is_some());
    BodyProps {
        warp: None,
        anchor: props.get_int(Id::AnchorText).map(|anchor| match anchor {
            1 | 4 | 7 => super::model::Anchor::Middle,
            2 | 5 | 8 | 9 => super::model::Anchor::Bottom,
            _ => super::model::Anchor::Top,
        }),
        insets: has_insets.then(|| {
            [
                inset(Id::TextLeft, 91_440),
                inset(Id::TextTop, 45_720),
                inset(Id::TextRight, 91_440),
                inset(Id::TextBottom, 45_720),
            ]
        }),
        wrap: props.get_int(Id::WrapText).map(|wrap| wrap != 2),
        autofit: props.get_bool(Id::FitShapeToText).map(|fit| {
            if fit {
                super::model::Autofit::Shape
            } else {
                super::model::Autofit::None
            }
        }),
        vertical: matches!(props.get_int(Id::TextFlow), Some(1 | 3 | 5)),
    }
}

fn odraw_name(shape: &odraw::Shape<'_>) -> Option<String> {
    property_text(shape.props(), Id::from(0x0380u16))
}

fn property_text(props: &Props<'_>, id: Id) -> Option<String> {
    let bytes = props.get_binary(id)?;
    let units: Vec<u16> = bytes
        .chunks_exact(2)
        .map(|pair| u16::from_le_bytes([pair[0], pair[1]]))
        .take_while(|unit| *unit != 0)
        .collect();
    let name = String::from_utf16_lossy(&units);
    (!name.is_empty()).then_some(name)
}

fn image_kind(kind: litchi_ppt::writer::PictureKind) -> PictureFormat {
    use litchi_ppt::writer::PictureKind;
    match kind {
        PictureKind::Emf => PictureFormat::Emf,
        PictureKind::Wmf => PictureFormat::Wmf,
        PictureKind::Pict => PictureFormat::Pict,
        PictureKind::Jpeg | PictureKind::CmykJpeg => PictureFormat::Jpeg,
        PictureKind::Png => PictureFormat::Png,
        PictureKind::Dib => PictureFormat::Bmp,
        PictureKind::Tiff => PictureFormat::Tiff,
        _ => PictureFormat::Other,
    }
}

fn placeholder_kind(kind: litchi_ppt::PlaceholderKind) -> Option<PlaceholderKind> {
    use litchi_ppt::PlaceholderKind as K;
    Some(match kind {
        K::MasterTitle | K::Title => PlaceholderKind::Title,
        K::MasterBody | K::Body => PlaceholderKind::Body,
        K::MasterCenterTitle | K::CenterTitle => PlaceholderKind::CenterTitle,
        K::MasterSubTitle | K::SubTitle => PlaceholderKind::SubTitle,
        K::MasterNotesSlideImage | K::NotesSlideImage => PlaceholderKind::SlideImage,
        K::MasterNotesBody | K::NotesBody => PlaceholderKind::Body,
        K::MasterDate => PlaceholderKind::Date,
        K::MasterSlideNumber => PlaceholderKind::SlideNumber,
        K::MasterFooter => PlaceholderKind::Footer,
        K::MasterHeader => PlaceholderKind::Header,
        K::VerticalTitle => PlaceholderKind::VerticalTitle,
        K::VerticalBody => PlaceholderKind::VerticalBody,
        K::Object => PlaceholderKind::Object,
        K::Graph => PlaceholderKind::Chart,
        K::Table => PlaceholderKind::Table,
        K::ClipArt => PlaceholderKind::ClipArt,
        K::OrgChart => PlaceholderKind::Diagram,
        K::Media => PlaceholderKind::Media,
        K::VerticalObject => PlaceholderKind::VerticalObject,
        K::Picture => PlaceholderKind::Picture,
    })
}

/// A title slide without a title master can still have a positioned
/// centered title and subtitle. Require both slots and both inherited
/// styles before synthesizing their layout.
fn title_bounds(shapes: &[Shape], master: &[Shape]) -> Option<[Xfrm; 2]> {
    fn unique(shapes: &[Shape], kind: PlaceholderKind) -> Option<&Shape> {
        let mut matches = shapes
            .iter()
            .filter(|shape| shape.placeholder.is_some_and(|p| p.kind == kind));
        let only = matches.next()?;
        matches.next().is_none().then_some(only)
    }
    unique(master, PlaceholderKind::Title)?;
    unique(master, PlaceholderKind::Body)?;
    Some([
        unique(shapes, PlaceholderKind::CenterTitle)?.xfrm?,
        unique(shapes, PlaceholderKind::SubTitle)?.xfrm?,
    ])
}

fn title_placeholders(master: &[Shape], bounds: [Xfrm; 2]) -> Vec<Shape> {
    // Inherit styles and prompt text from the master. The slide contributes
    // only its geometry, never its content or click targets.
    let mut shapes = layout_placeholders(master, LayoutRole::TitleAndContent);
    for shape in &mut shapes {
        if let Some(placeholder) = &mut shape.placeholder {
            match placeholder.kind {
                PlaceholderKind::Title => {
                    placeholder.kind = PlaceholderKind::CenterTitle;
                    shape.xfrm = Some(bounds[0]);
                },
                PlaceholderKind::Body => {
                    placeholder.kind = PlaceholderKind::SubTitle;
                    placeholder.index = 1;
                    shape.xfrm = Some(bounds[1]);
                },
                _ => {},
            }
        }
    }
    shapes
}

/// Layout placeholders derived from the master's: title and body, plus the
/// date, footer and slide number.
fn layout_placeholders(master: &[Shape], role: LayoutRole) -> Vec<Shape> {
    let mut shapes = Vec::new();
    for shape in master {
        let Some(placeholder) = shape.placeholder else {
            continue;
        };
        let keep = match placeholder.kind {
            PlaceholderKind::Title => !matches!(role, LayoutRole::Blank),
            PlaceholderKind::Body => matches!(
                role,
                LayoutRole::TitleAndContent | LayoutRole::Custom | LayoutRole::VerticalTitleAndText
            ),
            PlaceholderKind::Date | PlaceholderKind::Footer | PlaceholderKind::SlideNumber => true,
            _ => false,
        };
        if keep {
            let mut copy = shape.clone();
            if matches!(
                placeholder.kind,
                PlaceholderKind::Title | PlaceholderKind::Body
            ) && let Some(text) = &mut copy.text
            {
                text.paragraphs.truncate(1);
            }
            shapes.push(copy);
        }
    }
    shapes
}

pub(super) const fn role_name(role: LayoutRole) -> &'static str {
    match role {
        LayoutRole::Title => "Title Slide",
        LayoutRole::TitleAndContent => "Title and Content",
        LayoutRole::SectionHeader => "Section Header",
        LayoutRole::TwoContent => "Two Content",
        LayoutRole::Comparison => "Comparison",
        LayoutRole::TitleOnly => "Title Only",
        LayoutRole::Blank => "Blank",
        LayoutRole::ContentWithCaption => "Content with Caption",
        LayoutRole::PictureWithCaption => "Picture with Caption",
        LayoutRole::VerticalTitleAndText => "Vertical Title and Text",
        _ => "Custom Layout",
    }
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn generated_layout_keeps_every_master_footer_paragraph() {
        let mut footer = Shape::new(7, ShapeKind::Shape { text_box: true });
        footer.placeholder = Some(Placeholder {
            kind: PlaceholderKind::Footer,
            index: 3,
        });
        footer.text = Some(plain_body("Laboratory\rMartin Marcus"));
        let layout = layout_placeholders(&[footer], LayoutRole::Blank);
        assert_eq!(
            layout[0].text.as_ref().unwrap().text(),
            "Laboratory\nMartin Marcus"
        );
    }

    #[test]
    fn master_units_convert_to_emus() {
        assert_eq!(master_to_emu(576), 914_400);
        assert_eq!(master_to_emu(1), 1588);
        assert_eq!(master_to_emu(-1), -1588);
        assert_eq!(master_to_emu(7680), 12_192_000);
    }

    #[test]
    fn spacing_distinguishes_percent_and_points() {
        assert_eq!(spacing(100), Some(Spacing::Percent(100_000)));
        assert_eq!(spacing(-96), Some(Spacing::Points(1200)));
    }
}

#[cfg(test)]
mod shared_sound_tests;
