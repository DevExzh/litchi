//! Writes the neutral model as a PPT presentation with `litchi-ppt`'s
//! builder.
//!
//! PPT has no layout part and the builder writes one default master, so the
//! decorative shapes of each slide's layout and master are drawn on the
//! slide itself, behind its own shapes, and inherited text formatting is
//! already explicit in the model.

use litchi_core::{FileFormat, Position, RGBColor};
use litchi_ppt::animation::{
    AnimationInfo, LegacyAnimationAtom, LegacyAnimationBuild, LegacyAnimationEffect,
};
use litchi_ppt::odraw::Native;
use litchi_ppt::writer::shape_style::{
    ArrowSize as PptArrowSize, ArrowStyle, FillType, LineDashStyle,
};
use litchi_ppt::writer::table::{CellBorder as PptCellBorder, CellBorderSide as PptCellBorderSide};
use litchi_ppt::writer::{
    Builder, CommentDateTime, CustomShow as PptCustomShow, FillStyle, FontEntity, FreeformGeometry,
    GeometryRect, Hyperlink, HyperlinkTarget, LineStyleConfig, Paragraph as PptParagraph,
    PictureKind, ShapeColor, ShapeOptions, ShapePathType, ShapeProperties, ShapeType, SlideComment,
    SlideTiming, Table as PptTable, TextAlign, TextAnchor, TextColor, TextInsets, TextLayout,
    TextRun as PptTextRun,
};
use litchi_pptx::animations::{Direction as PptxDirection, Effect as PptxEffect, Trigger};
use std::collections::HashMap;

use super::model::Preset;
use super::model::{
    Align, Anchor, Arrow, ArrowSize, Autofit, Bullet, Color, Dash, Deck, Direction, Fill, Geometry,
    Line, Link, PathCommand, PlaceholderKind, Run, Shape, ShapeKind, Spacing, Speed, TextBody,
    TransitionEffect, Xfrm,
};
use super::presets;
use crate::error::{Error, Result};
use crate::report::{Category, ImageKind, Location, Reason, Recorder, ShapeContainer};

fn write_error(error: litchi_ppt::writer::WriteError) -> Error {
    Error::write(
        FileFormat::Ppt,
        litchi_ppt::Error::Corrupted(error.to_string()),
    )
}

/// Writes `deck` as a PPT presentation.
pub(crate) fn write(deck: &Deck, recorder: &mut Recorder<'_>) -> Result<litchi_ppt::Package> {
    let width = i32::try_from(deck.width).unwrap_or(i32::MAX);
    let height = i32::try_from(deck.height).unwrap_or(i32::MAX);
    let mut writer = Writer {
        deck,
        recorder,
        builder: Builder::with_dimensions(width, height),
        fonts: HashMap::new(),
        pictures: HashMap::new(),
    };
    for _ in 1..deck.masters.len() {
        writer.builder.add_master().map_err(write_error)?;
    }
    let mut omitted_master_content = false;
    for (master_index, master) in deck.masters.iter().enumerate() {
        for shape in &master.shapes {
            if shape.placeholder.is_some() {
                continue;
            }
            if let ShapeKind::Picture { image, crop } = &shape.kind {
                let Some(xfrm) = shape.xfrm else {
                    omitted_master_content = true;
                    continue;
                };
                let Some(source) = deck.images.get(image.0) else {
                    omitted_master_content = true;
                    continue;
                };
                let Some(blip_id) = writer.master_picture(image.0, source, master_index)? else {
                    continue;
                };
                writer
                    .builder
                    .add_master_picture_id(
                        master_index,
                        emu_to_points(xfrm.x),
                        emu_to_points(xfrm.y),
                        emu_to_points(xfrm.cx).max(1),
                        emu_to_points(xfrm.cy).max(1),
                        blip_id,
                    )
                    .map_err(write_error)?;
                writer.recorder.converted(Category::Images, 1);
                if *crop != super::model::Crop::default() {
                    writer.recorder.degraded(
                        Category::Images,
                        Location::Master {
                            index: master_index,
                        },
                        Reason::Approximated,
                    )?;
                }
                continue;
            }
            let Some(text) = shape.text.as_ref().map(TextBody::text) else {
                omitted_master_content = true;
                continue;
            };
            let Some(xfrm) = shape.xfrm else {
                omitted_master_content = true;
                continue;
            };
            writer
                .builder
                .add_master_text_box(
                    master_index,
                    emu_to_points(xfrm.x),
                    emu_to_points(xfrm.y),
                    emu_to_points(xfrm.cx).max(1),
                    emu_to_points(xfrm.cy).max(1),
                    text,
                )
                .map_err(write_error)?;
        }
        if master.layouts.iter().any(|layout| {
            layout
                .shapes
                .iter()
                .any(|shape| shape.placeholder.is_none())
        }) {
            omitted_master_content = true;
        }
    }
    if omitted_master_content {
        writer.recorder.dropped(
            Category::MastersLayouts,
            Location::Document,
            Reason::NotRepresentable,
        )?;
    }
    writer.write()?;
    let Writer { mut builder, .. } = writer;
    let package = builder
        .build()
        .map_err(|error| Error::write(FileFormat::Ppt, error))?;
    drop(builder);
    finish(package, deck, recorder)
}

fn verify_shapes(package: &litchi_ppt::Package, recorder: &mut Recorder<'_>) -> Result<()> {
    let presentation = package
        .presentation()
        .map_err(|error| Error::write(FileFormat::Ppt, error))?;
    let report = presentation
        .collect_tolerance_report()
        .map_err(|error| Error::write(FileFormat::Ppt, error))?;
    if !report.is_clean() {
        recorder.dropped(
            Category::Shapes,
            Location::Document,
            Reason::NotRepresentable,
        )?;
        return Err(Error::write(
            FileFormat::Ppt,
            litchi_ppt::Error::Corrupted("generated PPT contains unreadable shape records".into()),
        ));
    }
    Ok(())
}

fn finish(
    mut package: litchi_ppt::Package,
    deck: &Deck,
    recorder: &mut Recorder<'_>,
) -> Result<litchi_ppt::Package> {
    // A shape failure takes precedence over a loss reported by an equation edit.
    verify_shapes(&package, recorder)?;
    let equation_limits = recorder.options().equation_limits;
    let mut equations = Vec::new();
    for (slide_index, slide) in deck.slides.iter().enumerate() {
        collect_equations(slide_index, &slide.shapes, &mut equations);
    }
    if equations.is_empty() {
        return Ok(package);
    }
    let mut edit = package.edit_equations().map_err(|error| {
        Error::write(
            FileFormat::Ppt,
            litchi_ppt::Error::InvalidFormat(error.to_string()),
        )
    })?;
    let mut changed = false;
    for (slide_index, shape, omml) in equations {
        let Some(xfrm) = shape.xfrm else {
            recorder.dropped(
                Category::Equations,
                Location::Slide { slide: slide_index },
                Reason::NotRepresentable,
            )?;
            continue;
        };
        let left = i32::try_from(xfrm.x.saturating_mul(2) / 3175).unwrap_or(0);
        let top = i32::try_from(xfrm.y.saturating_mul(2) / 3175).unwrap_or(0);
        match edit.add(
            Position::new(slide_index),
            left,
            top,
            12.0,
            litchi_ppt::equation::Source::Omml(omml),
            &equation_limits,
        ) {
            Ok(_) => {
                recorder.converted(Category::Equations, 1);
                changed = true;
            },
            Err(_) => {
                recorder.dropped(
                    Category::Equations,
                    Location::Slide { slide: slide_index },
                    Reason::EquationConversionFailed,
                )?;
            },
        }
    }
    if changed {
        let commit = edit.commit().map_err(|error| {
            Error::write(
                FileFormat::Ppt,
                litchi_ppt::Error::InvalidFormat(error.to_string()),
            )
        })?;
        package = commit.into_parts().0;
    }
    Ok(package)
}

fn collect_equations<'a>(
    slide: usize,
    shapes: &'a [Shape],
    output: &mut Vec<(usize, &'a Shape, &'a str)>,
) {
    for shape in shapes {
        if let Some(equation) = shape.equation.as_deref() {
            output.push((slide, shape, equation));
        }
        if let ShapeKind::Group { children, .. } = &shape.kind {
            collect_equations(slide, children, output);
        }
    }
}

struct Writer<'d, 'r, 'o> {
    deck: &'d Deck,
    recorder: &'r mut Recorder<'o>,
    builder: Builder,
    fonts: HashMap<String, u16>,
    pictures: HashMap<usize, Option<litchi_ppt::writer::PictureId>>,
}

/// A transform from a group's child space to slide space.
#[derive(Debug, Clone, Copy)]
struct Space {
    offset: (f64, f64),
    scale: (f64, f64),
    child: (f64, f64),
}

impl Space {
    const IDENTITY: Self = Self {
        offset: (0.0, 0.0),
        scale: (1.0, 1.0),
        child: (0.0, 0.0),
    };

    fn apply(self, xfrm: Xfrm) -> Xfrm {
        let x = self.offset.0 + (xfrm.x as f64 - self.child.0) * self.scale.0;
        let y = self.offset.1 + (xfrm.y as f64 - self.child.1) * self.scale.1;
        Xfrm {
            x: x.round() as i64,
            y: y.round() as i64,
            cx: (xfrm.cx as f64 * self.scale.0).round() as i64,
            cy: (xfrm.cy as f64 * self.scale.1).round() as i64,
            ..xfrm
        }
    }
}

impl Writer<'_, '_, '_> {
    fn write(&mut self) -> Result<()> {
        let deck = self.deck;
        for (index, slide) in deck.slides.iter().enumerate() {
            let number = self.builder.add_slide().map_err(write_error)?;
            self.builder
                .set_slide_master(index, slide.master)
                .map_err(write_error)?;
            let location = Location::Slide { slide: index };
            // The background, then the layout and master decorations.
            let master = deck.masters.get(slide.master);
            let layout = master
                .and_then(|master| slide.layout.and_then(|layout| master.layouts.get(layout)));
            let background = slide
                .background
                .clone()
                .or_else(|| layout.and_then(|layout| layout.background.clone()))
                .or_else(|| master.and_then(|master| master.background.clone()));
            let white = |fill: &Fill| matches!(fill, Fill::Solid { color, alpha: 100_000 } if color.rgb() == RGBColor::new(0xFF, 0xFF, 0xFF));
            if let Some(fill) = background
                .filter(|fill| !matches!(fill, Fill::Inherit | Fill::None) && !white(fill))
            {
                let mut shape = Shape::new(0, ShapeKind::Shape { text_box: false });
                shape.xfrm = Some(Xfrm {
                    cx: deck.width,
                    cy: deck.height,
                    ..Xfrm::default()
                });
                shape.fill = fill;
                shape.line = Line::None;
                shape.name = Some("Background".to_owned());
                self.shape(number, &shape, Space::IDENTITY, location)?;
                self.recorder
                    .degraded(Category::Backgrounds, location, Reason::Approximated)?;
            }
            for (shape_index, shape) in slide.shapes.iter().enumerate() {
                let location = Location::Shape {
                    container: ShapeContainer::Slide(index),
                    index: shape_index,
                };
                let before = self
                    .builder
                    .slide_shape_count(number)
                    .map_err(write_error)?;
                self.shape(number, shape, Space::IDENTITY, location)?;
                let after = self
                    .builder
                    .slide_shape_count(number)
                    .map_err(write_error)?;
                self.animation(
                    number,
                    (after == before.saturating_add(1)).then_some(before),
                    shape,
                    slide.timing.as_ref(),
                    location,
                )?;
            }
            if let Some(notes) = &slide.notes {
                self.builder
                    .set_slide_notes(number, &notes.text())
                    .map_err(write_error)?;
                self.recorder.converted(Category::SpeakerNotes, 1);
            }
            for comment in &slide.comments {
                let date = comment.date.unwrap_or((2000, 1, 1, 0, 0, 0));
                let converted = SlideComment {
                    author: comment.author.clone(),
                    text: comment.text.clone(),
                    initials: comment.initials.clone(),
                    x: i32::try_from(comment.x * 2 / 3175).unwrap_or(0),
                    y: i32::try_from(comment.y * 2 / 3175).unwrap_or(0),
                    date: CommentDateTime {
                        year: date.0,
                        month: date.1,
                        day: date.2,
                        hour: date.3,
                        minute: date.4,
                        second: date.5,
                        millisecond: 0,
                    },
                };
                if self.builder.add_comment(number, converted).is_ok() {
                    self.recorder.converted(Category::Comments, 1);
                } else {
                    self.recorder.dropped(
                        Category::Comments,
                        location,
                        Reason::UnreadableSource,
                    )?;
                }
            }
            if let Some(transition) = slide.transition {
                self.transition(number, transition, location)?;
            }
            if slide.hidden {
                let timing = SlideTiming {
                    hidden: true,
                    advance_on_click: true,
                    ..SlideTiming::default()
                };
                self.builder
                    .set_slide_timing(number, timing)
                    .map_err(write_error)?;
            }
        }
        if deck.masters.iter().any(|master| !master.layouts.is_empty()) {
            // PPT has no layout parts. Layout-only content is reported above
            // while representable master text stays on its selected master.
            self.recorder
                .degraded(Category::Themes, Location::Document, Reason::Approximated)?;
        }
        for show in &deck.custom_shows {
            self.builder.add_custom_show(PptCustomShow {
                name: show.name.clone(),
                slide_indices: show.slides.clone(),
            });
            self.recorder.converted(Category::SlideShows, 1);
        }
        if let Some(metadata) = &deck.metadata {
            // The converted deck is authored by litchi, not the source
            // application.
            let metadata = litchi_core::Metadata {
                application: Some(litchi_core::producer::NAME.to_owned()),
                ..metadata.clone()
            };
            match self.builder.set_metadata(metadata) {
                Ok(()) => self.recorder.converted(Category::Metadata, 1),
                Err(_) => self.recorder.dropped(
                    Category::Metadata,
                    Location::Document,
                    Reason::NotRepresentable,
                )?,
            }
        }
        Ok(())
    }

    fn animation(
        &mut self,
        slide: usize,
        shape_index: Option<usize>,
        shape: &Shape,
        timing: Option<&litchi_pptx::animations::Sequence>,
        location: Location,
    ) -> Result<()> {
        let Some(timing) = timing else {
            return Ok(());
        };
        for animation in timing
            .animations
            .iter()
            .filter(|animation| animation.shape_id == shape.id)
        {
            let Some(shape_index) = shape_index else {
                self.recorder
                    .dropped(Category::Animations, location, Reason::NotRepresentable)?;
                continue;
            };
            let (effect, direction) = match animation.effect {
                PptxEffect::Fade => (LegacyAnimationEffect::Fade, 0),
                PptxEffect::Wipe => {
                    let direction = match animation.direction {
                        None | Some(PptxDirection::Right) => 0,
                        Some(PptxDirection::Down) => 1,
                        Some(PptxDirection::Left) => 2,
                        Some(PptxDirection::Up) => 3,
                        _ => {
                            self.recorder.dropped(
                                Category::Animations,
                                location,
                                Reason::NotRepresentable,
                            )?;
                            continue;
                        },
                    };
                    (LegacyAnimationEffect::Wipe, direction)
                },
                _ => {
                    self.recorder.dropped(
                        Category::Animations,
                        location,
                        Reason::NotYetSupported,
                    )?;
                    continue;
                },
            };
            let mut atom = LegacyAnimationAtom {
                build_type: LegacyAnimationBuild::OneBuild,
                effect,
                effect_direction: direction,
                automatic: matches!(
                    animation.trigger,
                    Trigger::AfterPrevious | Trigger::WithPrevious
                ),
                play: true,
                delay_time_ms: i32::try_from(animation.delay).unwrap_or(i32::MAX),
                order_id: i16::try_from(animation.order).unwrap_or(i16::MAX),
                ..LegacyAnimationAtom::default()
            };
            if atom.delay_time_ms < 0 {
                atom.delay_time_ms = 0;
            }
            let mut info = AnimationInfo::new();
            info.legacy_atom = Some(atom);
            self.builder
                .set_shape_animation(slide, shape_index, info)
                .map_err(write_error)?;
            self.recorder.converted(Category::Animations, 1);
        }
        Ok(())
    }

    fn transition(
        &mut self,
        slide: usize,
        transition: super::model::Transition,
        location: Location,
    ) -> Result<()> {
        use litchi_ppt::transition::{
            AdvanceMode, TransitionDirection, TransitionInfo, TransitionSpeed, TransitionType,
        };
        let kind = match transition.effect {
            TransitionEffect::None => TransitionType::None,
            TransitionEffect::Fade => TransitionType::Fade,
            TransitionEffect::Cut => TransitionType::Cut,
            TransitionEffect::Push => TransitionType::Push,
            TransitionEffect::Wipe => TransitionType::Wipe,
            TransitionEffect::Split => TransitionType::Split,
            TransitionEffect::Pull => TransitionType::Uncover,
            TransitionEffect::Cover => TransitionType::Cover,
            TransitionEffect::RandomBar => TransitionType::RandomBars,
            TransitionEffect::Circle => TransitionType::Circle,
            TransitionEffect::Dissolve => TransitionType::Dissolve,
            TransitionEffect::Checker => TransitionType::Checkerboard,
            TransitionEffect::Blinds => TransitionType::Blinds,
            TransitionEffect::Strips => TransitionType::Strips,
            TransitionEffect::Zoom => TransitionType::Box,
            TransitionEffect::Random => TransitionType::Random,
            TransitionEffect::Diamond => TransitionType::Diamond,
            TransitionEffect::Plus => TransitionType::Plus,
            TransitionEffect::Wedge => TransitionType::Wedge,
            TransitionEffect::Wheel => TransitionType::Wheel,
            TransitionEffect::Newsflash => TransitionType::Newsflash,
        };
        let direction = match (transition.effect, transition.direction) {
            (TransitionEffect::Wheel, _) => TransitionDirection::Spokes4,
            (_, Some(Direction::Left)) => TransitionDirection::FromLeft,
            (_, Some(Direction::Right)) => TransitionDirection::FromRight,
            (_, Some(Direction::Up)) => TransitionDirection::FromTop,
            (_, Some(Direction::Down)) => TransitionDirection::FromBottom,
            (_, Some(Direction::LeftUp)) => TransitionDirection::LeftUp,
            (_, Some(Direction::RightUp)) => TransitionDirection::RightUp,
            (_, Some(Direction::LeftDown)) => TransitionDirection::LeftDown,
            (_, Some(Direction::RightDown)) => TransitionDirection::RightDown,
            (TransitionEffect::Split, Some(Direction::Vertical)) => {
                TransitionDirection::VerticalOut
            },
            (TransitionEffect::Split, _) => TransitionDirection::HorizontalOut,
            (_, Some(Direction::Horizontal)) => TransitionDirection::Horizontal,
            (_, Some(Direction::Vertical)) => TransitionDirection::Vertical,
            (_, Some(Direction::In)) => TransitionDirection::In,
            (_, Some(Direction::Out)) => TransitionDirection::Out,
            (
                TransitionEffect::Blinds | TransitionEffect::Checker | TransitionEffect::RandomBar,
                None,
            ) => TransitionDirection::Horizontal,
            (TransitionEffect::Strips, None) => TransitionDirection::LeftDown,
            (
                TransitionEffect::Push
                | TransitionEffect::Wipe
                | TransitionEffect::Cover
                | TransitionEffect::Pull,
                None,
            ) => TransitionDirection::FromLeft,
            _ => TransitionDirection::None,
        };
        let mut info = TransitionInfo::with_type(kind);
        info.direction = direction;
        info.speed = match transition.speed {
            Speed::Slow => TransitionSpeed::Slow,
            Speed::Medium => TransitionSpeed::Medium,
            Speed::Fast => TransitionSpeed::Fast,
        };
        info.advance_mode = match (transition.on_click, transition.after_ms.is_some()) {
            (true, true) => AdvanceMode::Both,
            (false, true) => AdvanceMode::Automatic,
            _ => AdvanceMode::OnClick,
        };
        info.advance_time_ms = transition.after_ms;
        match self.builder.set_slide_transition(slide, info) {
            Ok(()) => {
                if transition.effect == TransitionEffect::Zoom {
                    self.recorder.degraded(
                        Category::Transitions,
                        location,
                        Reason::Approximated,
                    )?;
                } else {
                    self.recorder.converted(Category::Transitions, 1);
                }
            },
            Err(_) => {
                self.recorder
                    .dropped(Category::Transitions, location, Reason::NotRepresentable)?
            },
        }
        Ok(())
    }

    fn font(&mut self, name: &str) -> u16 {
        if let Some(index) = self.fonts.get(name) {
            return *index;
        }
        let entity = FontEntity {
            name: name.to_owned(),
            ..FontEntity::arial()
        };
        let index = self.builder.add_font_checked(entity).unwrap_or(0);
        self.fonts.insert(name.to_owned(), index);
        index
    }

    fn picture(
        &mut self,
        image: usize,
        location: Location,
    ) -> Result<Option<litchi_ppt::writer::PictureId>> {
        if let Some(known) = self.pictures.get(&image) {
            return Ok(*known);
        }
        let Some(source) = self.deck.images.get(image) else {
            return Ok(None);
        };
        let Some((bytes, kind)) = self.prepare_picture(source, location)? else {
            self.pictures.insert(image, None);
            return Ok(None);
        };
        let id = match self.builder.add_picture_data_as(bytes, kind) {
            Ok(id) => Some(id),
            Err(_) => {
                self.recorder.dropped(
                    Category::Images,
                    location,
                    Reason::ImageConversionFailed {
                        from: super::pptx::image_kind(source.kind),
                    },
                )?;
                None
            },
        };
        self.pictures.insert(image, id);
        Ok(id)
    }

    fn prepare_picture(
        &mut self,
        source: &litchi_pptx::authoring::Image,
        location: Location,
    ) -> Result<Option<(Vec<u8>, PictureKind)>> {
        let source_kind = super::pptx::image_kind(source.kind);
        let Some(picture) = crate::shared::image::prepare(
            &source.bytes,
            source_kind,
            FileFormat::Ppt,
            location,
            self.recorder,
        )?
        else {
            return Ok(None);
        };
        let kind = match picture.kind {
            ImageKind::Png => PictureKind::Png,
            ImageKind::Jpeg => PictureKind::Jpeg,
            ImageKind::Emf => PictureKind::Emf,
            ImageKind::Wmf => PictureKind::Wmf,
            ImageKind::Pict => PictureKind::Pict,
            ImageKind::Tiff => PictureKind::Tiff,
            ImageKind::Bmp => PictureKind::Dib,
            _ => {
                self.recorder.dropped(
                    Category::Images,
                    location,
                    Reason::ImageConversionFailed { from: picture.kind },
                )?;
                return Ok(None);
            },
        };
        let bytes = if kind == PictureKind::Dib {
            match bmp_to_dib(picture.bytes.as_ref()) {
                Some(body) => body,
                None => {
                    self.recorder.dropped(
                        Category::Images,
                        location,
                        Reason::ImageConversionFailed { from: picture.kind },
                    )?;
                    return Ok(None);
                },
            }
        } else {
            picture.bytes.into_owned()
        };
        Ok(Some((bytes, kind)))
    }

    fn master_picture(
        &mut self,
        image: usize,
        source: &litchi_pptx::authoring::Image,
        master: usize,
    ) -> Result<Option<litchi_ppt::writer::PictureId>> {
        if let Some(known) = self.pictures.get(&image) {
            return Ok(*known);
        }
        let location = Location::Master { index: master };
        let Some((bytes, kind)) = self.prepare_picture(source, location)? else {
            self.pictures.insert(image, None);
            return Ok(None);
        };
        let id = match self.builder.add_picture_data_as(bytes, kind) {
            Ok(id) => Some(id),
            Err(_) => {
                self.recorder.dropped(
                    Category::Images,
                    location,
                    Reason::ImageConversionFailed {
                        from: super::pptx::image_kind(source.kind),
                    },
                )?;
                None
            },
        };
        self.pictures.insert(image, id);
        Ok(id)
    }

    #[allow(
        clippy::too_many_lines,
        reason = "one dispatch over the shape families"
    )]
    fn shape(
        &mut self,
        slide: usize,
        shape: &Shape,
        space: Space,
        location: Location,
    ) -> Result<()> {
        let xfrm = shape.xfrm.map(|xfrm| space.apply(xfrm));
        match &shape.kind {
            ShapeKind::Group { children, child } => {
                let Some(group) = xfrm else { return Ok(()) };
                self.builder
                    .begin_group(
                        slide,
                        emu_to_points(group.x),
                        emu_to_points(group.y),
                        emu_to_points(group.cx.max(0)),
                        emu_to_points(group.cy.max(0)),
                        i32::try_from(child.0).unwrap_or(0),
                        i32::try_from(child.1).unwrap_or(0),
                        i32::try_from(child.2.max(1)).unwrap_or(i32::MAX),
                        i32::try_from(child.3.max(1)).unwrap_or(i32::MAX),
                    )
                    .map_err(write_error)?;
                for child_shape in children {
                    self.shape(slide, child_shape, Space::IDENTITY, location)?;
                }
                self.builder.end_group(slide).map_err(write_error)?;
                if group.rotation != 0 || group.flip_h || group.flip_v {
                    self.recorder
                        .degraded(Category::Shapes, location, Reason::Approximated)?;
                }
                return Ok(());
            },
            ShapeKind::Chart(_) => {
                self.recorder
                    .dropped(Category::Charts, location, Reason::NotYetSupported)?;
                return Ok(());
            },
            ShapeKind::Table(table) => {
                let Some(xfrm) = xfrm else { return Ok(()) };
                let rows = table.rows.len();
                let columns = table.columns.len();
                if rows == 0 || columns == 0 {
                    return Ok(());
                }
                let Ok(mut converted) = PptTable::new(rows, columns) else {
                    self.recorder.dropped(
                        Category::Tables,
                        location,
                        Reason::ExceedsTargetLimit {
                            limit: crate::report::TargetLimit::TableColumns,
                            value: columns as u64,
                            maximum: litchi_ppt::writer::MAX_TABLE_DIMENSION as u64,
                        },
                    )?;
                    return Ok(());
                };
                for (column, width) in table.columns.iter().enumerate() {
                    let _ = converted.set_column_width(column, emu_to_points(*width).max(1));
                }
                let mut lossy = false;
                for (row, (height, cells)) in table.rows.iter().enumerate() {
                    let _ = converted.set_row_height(row, emu_to_points(*height).max(1));
                    for (column, cell) in cells.iter().enumerate().take(columns) {
                        let text = cell.text.text();
                        if !text.is_empty() {
                            let _ = converted.set_cell_text(row, column, &text);
                        }
                        if let Some(Fill::Solid { color, alpha }) = cell.fill.as_ref() {
                            if *alpha > 0 {
                                let _ = converted.set_cell_fill_rgb(
                                    row,
                                    column,
                                    shape_color(*color).to_rgbx(),
                                );
                            }
                            if *alpha != 100_000 {
                                lossy = true;
                            }
                        } else if cell.fill.is_some() {
                            lossy = true;
                        }
                        let mut border_style = None;
                        for (index, border) in cell.borders.iter().enumerate() {
                            let Some(Line::Solid { color, width, .. }) = border else {
                                if border.is_some() {
                                    lossy = true;
                                }
                                continue;
                            };
                            let candidate = PptCellBorder {
                                color: shape_color(*color).to_rgbx(),
                                width_pt: emu_to_points(width.unwrap_or(9_525)).max(1),
                            };
                            if border_style.is_some_and(|known| known != candidate) {
                                lossy = true;
                            }
                            border_style = Some(candidate);
                            let side = match index {
                                0 => PptCellBorderSide::Left,
                                1 => PptCellBorderSide::Top,
                                2 => PptCellBorderSide::Right,
                                _ => PptCellBorderSide::Bottom,
                            };
                            let _ = converted.set_cell_border(row, column, side, candidate);
                        }
                        if cell.grid_span != 1 || cell.row_span != 1 {
                            lossy = true;
                        }
                    }
                }
                self.builder
                    .add_table(
                        slide,
                        emu_to_points(xfrm.x),
                        emu_to_points(xfrm.y),
                        converted,
                    )
                    .map_err(write_error)?;
                self.recorder.converted(Category::Tables, 1);
                if lossy {
                    // Cell fills, borders, merges and character formatting.
                    self.recorder
                        .degraded(Category::Tables, location, Reason::Approximated)?;
                }
                return Ok(());
            },
            ShapeKind::Opaque { fallback, .. } => {
                if let ShapeKind::Opaque {
                    what: super::model::Opaque::Media,
                    payload: Some(payload),
                    ..
                } = &shape.kind
                {
                    let Some(frame) = xfrm else {
                        self.recorder.dropped(
                            Category::Media,
                            location,
                            Reason::NotRepresentable,
                        )?;
                        return Ok(());
                    };
                    let object = match payload.media_kind {
                        Some(litchi_pptx::authoring::MediaKind::Audio)
                            if payload.content_type == "audio/wav" && !payload.bytes.is_empty() =>
                        {
                            let sound = self
                                .builder
                                .add_embedded_sound("media.wav", payload.bytes.clone())
                                .map_err(write_error)?;
                            litchi_ppt::external_media::Object::EmbeddedWav(
                                litchi_ppt::external_media::EmbeddedWav {
                                    media: litchi_ppt::external_media::Media {
                                        id: 1,
                                        loop_playback: false,
                                        rewind_after_playing: false,
                                        narration: false,
                                        unused: [0, 0],
                                    },
                                    sound_id: Some(sound.get()),
                                    duration_ms: 0,
                                },
                            )
                        },
                        Some(litchi_pptx::authoring::MediaKind::Audio)
                            if let Some(target) = payload.target.clone() =>
                        {
                            let Some(kind) = linked_audio_kind(&payload.content_type, &target)
                            else {
                                self.recorder.dropped(
                                    Category::Media,
                                    location,
                                    Reason::NotRepresentable,
                                )?;
                                return Ok(());
                            };
                            litchi_ppt::external_media::Object::LinkedAudio(
                                litchi_ppt::external_media::LinkedAudio {
                                    kind,
                                    media: litchi_ppt::external_media::Media {
                                        id: 1,
                                        loop_playback: false,
                                        rewind_after_playing: false,
                                        narration: false,
                                        unused: [0, 0],
                                    },
                                    path: Some(target),
                                },
                            )
                        },
                        Some(litchi_pptx::authoring::MediaKind::Video)
                            if let Some(target) = payload.target.clone() =>
                        {
                            let Some(kind) = movie_kind(&payload.content_type, &target) else {
                                self.recorder.dropped(
                                    Category::Media,
                                    location,
                                    Reason::NotRepresentable,
                                )?;
                                return Ok(());
                            };
                            litchi_ppt::external_media::Object::Movie(
                                litchi_ppt::external_media::Movie {
                                    kind,
                                    video: litchi_ppt::external_media::Video {
                                        media: litchi_ppt::external_media::Media {
                                            id: 1,
                                            loop_playback: false,
                                            rewind_after_playing: false,
                                            narration: false,
                                            unused: [0, 0],
                                        },
                                        path: Some(target),
                                    },
                                },
                            )
                        },
                        _ => {
                            self.recorder.dropped(
                                Category::Media,
                                location,
                                Reason::NotRepresentable,
                            )?;
                            return Ok(());
                        },
                    };
                    self.builder
                        .add_external_media(
                            slide,
                            emu_to_points(frame.x),
                            emu_to_points(frame.y),
                            emu_to_points(frame.cx).max(1),
                            emu_to_points(frame.cy).max(1),
                            object,
                        )
                        .map_err(write_error)?;
                    self.recorder.converted(Category::Media, 1);
                    return Ok(());
                }
                if let ShapeKind::Opaque {
                    what: super::model::Opaque::OleObject,
                    payload: Some(payload),
                    ..
                } = &shape.kind
                {
                    if let Some(frame) = xfrm {
                        self.builder
                            .add_ole_object(
                                slide,
                                emu_to_points(frame.x),
                                emu_to_points(frame.y),
                                emu_to_points(frame.cx).max(1),
                                emu_to_points(frame.cy).max(1),
                                payload.bytes.clone(),
                                litchi_ppt::embedded::object::ObjectSubtype::Default,
                                "Package",
                                payload.content_type.clone(),
                            )
                            .map_err(write_error)?;
                        self.recorder.converted(Category::EmbeddedObjects, 1);
                        return Ok(());
                    }
                }
                if let Some(image) = fallback {
                    let mut picture = shape.clone();
                    picture.kind = ShapeKind::Picture {
                        image: *image,
                        crop: super::model::Crop::default(),
                    };
                    return self.shape(slide, &picture, space, location);
                }
                return Ok(());
            },
            _ => {},
        }
        let Some(mut xfrm) = xfrm else {
            if shape.text.as_ref().is_some_and(|text| !text.is_empty()) {
                self.recorder
                    .dropped(Category::Text, location, Reason::UnreadableSource)?;
            }
            return Ok(());
        };
        if matches!(shape.kind, ShapeKind::Shape { text_box: true })
            && let Some(body) = &shape.text
        {
            let paragraphs = self.paragraphs(body, location)?;
            self.builder
                .add_rich_textbox(
                    slide,
                    emu_to_points(xfrm.x),
                    emu_to_points(xfrm.y),
                    emu_to_points(xfrm.cx).max(1),
                    emu_to_points(xfrm.cy).max(1),
                    paragraphs,
                )
                .map_err(write_error)?;
            self.recorder.converted(Category::Shapes, 1);
            return Ok(());
        }
        // OfficeArt stores the bounds of a shape turned by 45 to 135 or 225
        // to 315 degrees with width and height exchanged.
        let degrees = f64::from(xfrm.rotation) / 60000.0;
        let normalized = degrees.rem_euclid(360.0);
        if (45.0..135.0).contains(&normalized) || (225.0..315.0).contains(&normalized) {
            let (center_x, center_y) = (xfrm.x * 2 + xfrm.cx, xfrm.y * 2 + xfrm.cy);
            std::mem::swap(&mut xfrm.cx, &mut xfrm.cy);
            xfrm.x = (center_x - xfrm.cx) / 2;
            xfrm.y = (center_y - xfrm.cy) / 2;
        }
        let clamp = |value: i64| {
            i32::try_from(value).unwrap_or(if value < 0 { i32::MIN } else { i32::MAX })
        };
        let mut properties = ShapeProperties {
            shape_type: ShapeType::Rectangle,
            x: clamp(xfrm.x),
            y: clamp(xfrm.y),
            width: clamp(xfrm.cx.max(0)),
            height: clamp(xfrm.cy.max(0)),
            rotation: degrees as f32,
            flip_h: xfrm.flip_h,
            flip_v: xfrm.flip_v,
            ..ShapeProperties::default()
        };
        let mut options = ShapeOptions::new();
        let linear;
        match &shape.kind {
            ShapeKind::Picture { image, crop } => {
                let Some(id) = self.picture(image.0, location)? else {
                    return Ok(());
                };
                properties.shape_type = ShapeType::Picture;
                properties.picture_index = Some(id);
                properties.fill = Some(FillStyle::picture(id));
                if *crop != super::model::Crop::default() {
                    options = options.crop(litchi_ppt::writer::PictureCrop {
                        left: crop.left,
                        top: crop.top,
                        right: crop.right,
                        bottom: crop.bottom,
                    });
                }
                linear = false;
            },
            ShapeKind::Shape { text_box } => {
                linear =
                    self.geometry(shape, *text_box, &mut properties, &mut options, location)?;
            },
            ShapeKind::Connector => {
                linear = true;
                let _ = self.geometry(shape, false, &mut properties, &mut options, location)?;
                if options.officeart_type.is_none() {
                    options = options.officeart_type(Native::from_raw(32));
                }
            },
            _ => return Ok(()),
        }
        if !matches!(shape.kind, ShapeKind::Picture { .. }) {
            properties.fill = Some(self.fill(&shape.fill, location)?);
            properties.line = Some(self.line(&shape.line, linear));
        } else if let Line::Solid { .. } = shape.line {
            properties.line = Some(self.line(&shape.line, false));
        }
        if let Some(placeholder) = shape.placeholder {
            if let Some(kind) = ppt_placeholder(placeholder.kind) {
                options = options.placeholder(kind);
            }
        }
        if let Some(body) = &shape.text {
            if !body.paragraphs.is_empty() && !body.is_empty() {
                properties.paragraphs = Some(self.paragraphs(body, location)?);
                properties.text_interactions = self.text_links(body, location)?;
            }
            options = options.text_layout(text_layout(body));
        }
        if let Some(link) = &shape.click {
            let hyperlink = match link {
                Link::Url(url) => Some(Hyperlink::url(url.clone())),
                Link::Slide(index) => Some(Hyperlink::slide(u32::try_from(index + 1).unwrap_or(1))),
                Link::NextSlide => Some(Hyperlink::next_slide()),
                Link::PreviousSlide => Some(Hyperlink::prev_slide()),
                Link::FirstSlide => Some(Hyperlink {
                    target: HyperlinkTarget::FirstSlide,
                    ..Hyperlink::next_slide()
                }),
                Link::LastSlide => Some(Hyperlink {
                    target: HyperlinkTarget::LastSlide,
                    ..Hyperlink::next_slide()
                }),
                Link::EndShow => None,
            };
            match hyperlink {
                Some(hyperlink) => {
                    properties.hyperlink_id = Some(self.builder.add_hyperlink(hyperlink));
                    self.recorder.converted(Category::Hyperlinks, 1);
                },
                None => {
                    self.recorder
                        .dropped(Category::Actions, location, Reason::NotYetSupported)?
                },
            }
        }
        let freeform = properties.freeform_geometry.is_some();
        match self
            .builder
            .add_shape_with(slide, properties.clone(), options.clone())
        {
            Ok(()) => self.recorder.converted(Category::Shapes, 1),
            Err(_) if freeform => {
                // Geometry OfficeArt refuses becomes its bounding rectangle.
                properties.freeform_geometry = None;
                properties.shape_type = ShapeType::Rectangle;
                self.recorder
                    .degraded(Category::Shapes, location, Reason::Approximated)?;
                self.builder
                    .add_shape_with(slide, properties, options)
                    .map_err(write_error)?;
            },
            Err(_) => {
                self.recorder
                    .dropped(Category::Shapes, location, Reason::UnreadableSource)?
            },
        }
        Ok(())
    }

    /// Sets the shape type and geometry; returns whether the shape is a line.
    fn geometry(
        &mut self,
        shape: &Shape,
        text_box: bool,
        properties: &mut ShapeProperties,
        options: &mut ShapeOptions,
        location: Location,
    ) -> Result<bool> {
        match &shape.geometry {
            None if text_box => {
                properties.shape_type = ShapeType::TextBox;
                Ok(false)
            },
            None => Ok(false),
            Some(Geometry::Preset { preset, adjust }) => {
                if text_box && *preset == Preset::Rect {
                    properties.shape_type = ShapeType::TextBox;
                    return Ok(false);
                }
                let spt = presets::nearest_officeart(*preset);
                if presets::officeart(*preset).is_none() {
                    self.recorder
                        .degraded(Category::Shapes, location, Reason::Approximated)?;
                }
                *options = std::mem::take(options).officeart_type(Native::from_raw(spt));
                if let Some((_, value)) = adjust.first() {
                    if *preset == Preset::RoundRect {
                        properties.adjust_values =
                            vec![i32::try_from(value * 21_600 / 100_000).unwrap_or(3600)];
                    } else {
                        self.recorder
                            .degraded(Category::Shapes, location, Reason::Approximated)?;
                    }
                }
                Ok(presets::is_linear(*preset))
            },
            Some(Geometry::Custom(paths)) => {
                let (width, height) = paths.first().map_or((21_600, 21_600), |path| {
                    (path.width.max(1), path.height.max(1))
                });
                let mut vertices = Vec::new();
                let mut segments = Vec::new();
                let mut closed = false;
                let mut curves = false;
                for path in paths {
                    let sx = |x: i64| {
                        if path.width > 0 {
                            x * width / path.width
                        } else {
                            x
                        }
                    };
                    let sy = |y: i64| {
                        if path.height > 0 {
                            y * height / path.height
                        } else {
                            y
                        }
                    };
                    for command in &path.commands {
                        match command {
                            PathCommand::MoveTo(x, y) => {
                                vertices.push((clamp32(sx(*x)), clamp32(sy(*y))));
                                segments.push(0x4000);
                            },
                            PathCommand::LineTo(x, y) => {
                                vertices.push((clamp32(sx(*x)), clamp32(sy(*y))));
                                segments.push(0x0001);
                            },
                            PathCommand::CubicTo(points) => {
                                for (x, y) in points {
                                    vertices.push((clamp32(sx(*x)), clamp32(sy(*y))));
                                }
                                segments.push(0x2001);
                                curves = true;
                            },
                            PathCommand::Close => {
                                segments.push(0x6001);
                                closed = true;
                            },
                        }
                    }
                }
                segments.push(0x8000);
                let path_type = match (closed, curves) {
                    (false, false) => ShapePathType::Lines,
                    (true, false) => ShapePathType::LinesClosed,
                    (false, true) => ShapePathType::Curves,
                    (true, true) => ShapePathType::CurvesClosed,
                };
                let geometry = FreeformGeometry::new(
                    GeometryRect {
                        left: 0,
                        top: 0,
                        right: clamp32(width),
                        bottom: clamp32(height),
                    },
                    path_type,
                    vertices,
                    segments,
                );
                properties.shape_type = ShapeType::Freeform;
                properties.freeform_geometry = Some(geometry);
                Ok(false)
            },
        }
    }

    fn fill(&mut self, fill: &Fill, location: Location) -> Result<FillStyle> {
        Ok(match fill {
            Fill::None | Fill::Inherit => FillStyle::none(),
            Fill::Solid { color, alpha } => {
                let style = FillStyle::solid(shape_color(*color));
                if *alpha < 100_000 {
                    style.with_opacity(u8::try_from(alpha / 1000).unwrap_or(100))
                } else {
                    style
                }
            },
            Fill::Gradient { stops, angle } => {
                let first = stops
                    .first()
                    .map_or(Color::Rgb(RGBColor::new(0xFF, 0xFF, 0xFF)), |stop| stop.1);
                let last = stops.last().map_or(first, |stop| stop.1);
                if stops.len() > 2 {
                    self.recorder
                        .degraded(Category::Shapes, location, Reason::Approximated)?;
                }
                let degrees = (360 - (angle / 60000).rem_euclid(360)).rem_euclid(360);
                FillStyle::gradient(
                    shape_color(first),
                    shape_color(last),
                    i16::try_from(degrees).unwrap_or(0),
                )
            },
            Fill::Pattern {
                foreground,
                background,
            } => {
                let mut style = FillStyle::solid(shape_color(*foreground));
                style.fill_type = FillType::Pattern;
                style.back_color = Some(shape_color(*background));
                self.recorder
                    .degraded(Category::Shapes, location, Reason::Approximated)?;
                style
            },
            Fill::Picture(image) => match self.picture(image.0, location)? {
                Some(id) => {
                    let mut style = FillStyle::picture(id);
                    style.fill_type = FillType::Picture;
                    style
                },
                None => FillStyle::none(),
            },
        })
    }

    fn line(&self, line: &Line, linear: bool) -> LineStyleConfig {
        match line {
            Line::Inherit if linear => LineStyleConfig::default_line(),
            Line::Inherit | Line::None => LineStyleConfig::none(),
            Line::Solid {
                color,
                width,
                dash,
                head,
                tail,
            } => {
                let mut config = LineStyleConfig::default_line();
                config.color = shape_color(*color);
                if let Some(width) = width {
                    config.width = u32::try_from(*width).unwrap_or(9525).max(1);
                }
                config.dash = match dash {
                    Dash::Solid => LineDashStyle::Solid,
                    Dash::SystemDash => LineDashStyle::DashSys,
                    Dash::SystemDot => LineDashStyle::DotSys,
                    Dash::SystemDashDot => LineDashStyle::DashDotSys,
                    Dash::SystemDashDotDot => LineDashStyle::DashDotDotSys,
                    Dash::Dot => LineDashStyle::DotGel,
                    Dash::Dash => LineDashStyle::Dash,
                    Dash::LongDash => LineDashStyle::LongDash,
                    Dash::DashDot => LineDashStyle::DashDot,
                    Dash::LongDashDot => LineDashStyle::LongDashDot,
                    Dash::LongDashDotDot => LineDashStyle::LongDashDotDot,
                };
                let arrow = |kind: Arrow| match kind {
                    Arrow::Triangle => ArrowStyle::Triangle,
                    Arrow::Stealth => ArrowStyle::Stealth,
                    Arrow::Diamond => ArrowStyle::Diamond,
                    Arrow::Oval => ArrowStyle::Oval,
                    Arrow::Open => ArrowStyle::Open,
                };
                let size = |size: ArrowSize| match size {
                    ArrowSize::Small => PptArrowSize::Small,
                    ArrowSize::Medium => PptArrowSize::Medium,
                    ArrowSize::Large => PptArrowSize::Large,
                };
                if let Some(head) = head {
                    config.start_arrow = arrow(head.kind);
                    config.start_arrow_width = size(head.width);
                    config.start_arrow_length = size(head.length);
                }
                if let Some(tail) = tail {
                    config.end_arrow = arrow(tail.kind);
                    config.end_arrow_width = size(tail.width);
                    config.end_arrow_length = size(tail.length);
                }
                config
            },
        }
    }

    fn paragraphs(&mut self, body: &TextBody, location: Location) -> Result<Vec<PptParagraph>> {
        let mut paragraphs = Vec::with_capacity(body.paragraphs.len());
        let mut lossy = false;
        for paragraph in &body.paragraphs {
            let mut runs = Vec::new();
            for run in &paragraph.runs {
                if run.field.is_some() {
                    // The builder writes no field metacharacters; the
                    // field's current text stays.
                    self.recorder
                        .degraded(Category::Fields, location, Reason::CachedValueOnly)?;
                }
                runs.push(self.run(run, &mut lossy));
            }
            if runs.is_empty() {
                let mut empty = PptTextRun::new("");
                if let Some(size) = paragraph.end_props.as_ref().and_then(|props| props.size) {
                    empty = empty.size(u16::try_from(size / 100).unwrap_or(18).max(1));
                }
                runs.push(empty);
            }
            let props = &paragraph.props;
            let mut converted =
                PptParagraph::with_runs(runs).indent_level(u16::from(props.level.min(4)));
            if let Some(align) = props.align {
                converted = converted.align(match align {
                    Align::Left => TextAlign::Left,
                    Align::Center => TextAlign::Center,
                    Align::Right => TextAlign::Right,
                    Align::Justify => TextAlign::Justify,
                    Align::Distributed => TextAlign::Distributed,
                });
            }
            if let Some(margin) = props.margin_left {
                converted = converted.left_margin(emu_to_master(margin));
                converted =
                    converted.first_line_indent(emu_to_master(margin + props.indent.unwrap_or(0)));
            }
            if let Some(spacing) = props.line_spacing {
                converted = converted.line_spacing(ppt_spacing(spacing));
            }
            if let Some(spacing) = props.space_before {
                converted = converted.space_before(ppt_spacing(spacing));
            }
            if let Some(spacing) = props.space_after {
                converted = converted.space_after(ppt_spacing(spacing));
            }
            match &props.bullet {
                Bullet::Inherit => {},
                Bullet::None => converted = converted.bullet_enabled(false),
                Bullet::Char {
                    character,
                    font,
                    size,
                    color,
                } => {
                    converted = converted.with_bullet(*character);
                    if let Some(font) = font {
                        let index = self.font(font);
                        converted = converted.bullet_font(index).bullet_font_enabled(true);
                    }
                    if let Some(size) = size {
                        converted = converted
                            .bullet_size(i16::try_from(size / 1000).unwrap_or(100))
                            .bullet_size_enabled(true);
                    }
                    if let Some(color) = color {
                        let rgb = color.rgb();
                        converted = converted
                            .bullet_color_rgb(rgb.r, rgb.g, rgb.b)
                            .bullet_color_enabled(true);
                    }
                },
                Bullet::Number { .. } => {
                    // Automatic numbering lives in a PowerPoint 9 extension
                    // the builder does not write; keep a bullet.
                    converted = converted.with_bullet('\u{2022}');
                    lossy = true;
                },
            }
            paragraphs.push(converted);
        }
        if lossy {
            self.recorder.degraded(
                Category::ParagraphFormatting,
                location,
                Reason::Approximated,
            )?;
        }
        Ok(paragraphs)
    }

    /// The hyperlinks of `body` as ranges of its UTF-16 text, whose
    /// paragraphs the builder joins with a carriage return.
    fn text_links(
        &mut self,
        body: &TextBody,
        location: Location,
    ) -> Result<Vec<litchi_ppt::TextInteraction>> {
        let mut interactions = Vec::new();
        let mut offset = 0u32;
        for (index, paragraph) in body.paragraphs.iter().enumerate() {
            if index > 0 {
                offset += 1;
            }
            for run in &paragraph.runs {
                let length = if run.line_break {
                    1
                } else {
                    u32::try_from(run.text.encode_utf16().count()).unwrap_or(u32::MAX)
                };
                if let Some(link) = &run.props.link {
                    let interaction = self
                        .hyperlink(link)
                        .and_then(|id| self.builder.hyperlink_interaction(id));
                    let range = litchi_ppt::TextRange::new(offset, offset.saturating_add(length));
                    match (interaction, range) {
                        (Some(interaction), Ok(range)) => {
                            match litchi_ppt::TextInteraction::new(range, interaction) {
                                Ok(value) => {
                                    interactions.push(value);
                                    self.recorder.converted(Category::Hyperlinks, 1);
                                },
                                Err(_) => self.recorder.dropped(
                                    Category::Hyperlinks,
                                    location,
                                    Reason::NotRepresentable,
                                )?,
                            }
                        },
                        _ => self.recorder.dropped(
                            Category::Hyperlinks,
                            location,
                            Reason::NotRepresentable,
                        )?,
                    }
                }
                offset = offset.saturating_add(length);
            }
        }
        Ok(interactions)
    }

    /// Registers the hyperlink a link needs; `None` for an action the
    /// builder's hyperlinks cannot name.
    fn hyperlink(&mut self, link: &Link) -> Option<u32> {
        let hyperlink = match link {
            Link::Url(url) => Hyperlink::url(url.clone()),
            Link::Slide(index) => Hyperlink::slide(u32::try_from(index + 1).unwrap_or(1)),
            Link::NextSlide => Hyperlink::next_slide(),
            Link::PreviousSlide => Hyperlink::prev_slide(),
            Link::FirstSlide => Hyperlink {
                target: HyperlinkTarget::FirstSlide,
                ..Hyperlink::next_slide()
            },
            Link::LastSlide => Hyperlink {
                target: HyperlinkTarget::LastSlide,
                ..Hyperlink::next_slide()
            },
            Link::EndShow => return None,
        };
        Some(self.builder.add_hyperlink(hyperlink))
    }

    fn run(&mut self, run: &Run, lossy: &mut bool) -> PptTextRun {
        let text = if run.line_break {
            "\u{b}".to_owned()
        } else {
            run.text
                .replace(['\r', '\n'], "\u{b}")
                .replace('\u{a0}', " ")
        };
        let props = &run.props;
        let mut converted = PptTextRun::new(text);
        if let Some(size) = props.size {
            converted = converted.size(
                u16::try_from(size.div_ceil(100).max(1))
                    .unwrap_or(4000)
                    .min(4000),
            );
            if size % 100 != 0 {
                *lossy = true;
            }
        }
        if let Some(bold) = props.bold {
            converted = converted.bold_value(bold);
        }
        if let Some(italic) = props.italic {
            converted = converted.italic_value(italic);
        }
        if let Some(underline) = props.underline {
            converted = converted.underline_value(underline);
        }
        if let Some(strike) = props.strike {
            converted = converted.strikethrough(strike);
        }
        match props.color {
            Some(color) => {
                let rgb = color.rgb();
                converted = converted.color_rgb(rgb.r, rgb.g, rgb.b);
            },
            None => converted.color = TextColor::BLACK,
        }
        if let Some(latin) = &props.latin {
            let index = self.font(latin);
            converted = converted.font(index);
        }
        if let Some(east_asian) = &props.east_asian {
            let index = self.font(east_asian);
            converted = converted.asian_font(index);
        }
        if let Some(symbol) = &props.symbol {
            let index = self.font(symbol);
            converted = converted.symbol_font(index);
        }
        if let Some(baseline) = props.baseline {
            converted = converted.baseline_position(i16::try_from(baseline / 1000).unwrap_or(0));
        }
        converted
    }
}

fn clamp32(value: i64) -> i32 {
    i32::try_from(value).unwrap_or(if value < 0 { i32::MIN } else { i32::MAX })
}

fn linked_audio_kind(
    content_type: &str,
    target: &str,
) -> Option<litchi_ppt::external_media::LinkedAudioKind> {
    let content_type = content_type.split(';').next()?.trim().to_ascii_lowercase();
    let extension = std::path::Path::new(target)
        .extension()
        .and_then(|value| value.to_str())
        .map(str::to_ascii_lowercase);
    if content_type == "audio/midi"
        || content_type == "audio/x-midi"
        || matches!(extension.as_deref(), Some("mid" | "midi"))
    {
        Some(litchi_ppt::external_media::LinkedAudioKind::Midi)
    } else if content_type == "audio/wav"
        || content_type == "audio/x-wav"
        || matches!(extension.as_deref(), Some("wav"))
    {
        Some(litchi_ppt::external_media::LinkedAudioKind::Wav)
    } else {
        None
    }
}

fn movie_kind(content_type: &str, target: &str) -> Option<litchi_ppt::external_media::MovieKind> {
    let content_type = content_type.split(';').next()?.trim().to_ascii_lowercase();
    let extension = std::path::Path::new(target)
        .extension()
        .and_then(|value| value.to_str())
        .map(str::to_ascii_lowercase);
    if content_type == "video/mci" || matches!(extension.as_deref(), Some("mci")) {
        Some(litchi_ppt::external_media::MovieKind::Mci)
    } else if content_type == "video/avi" || matches!(extension.as_deref(), Some("avi")) {
        Some(litchi_ppt::external_media::MovieKind::Avi)
    } else {
        None
    }
}

fn emu_to_points(value: i64) -> i32 {
    clamp32((value + 6350).div_euclid(12_700))
}

fn bmp_to_dib(bytes: &[u8]) -> Option<Vec<u8>> {
    if bytes.len() < 18 || bytes.get(..2) != Some(b"BM") {
        return None;
    }
    let declared_size = u32::from_le_bytes(bytes[2..6].try_into().ok()?) as usize;
    if declared_size != 0 && declared_size > bytes.len() {
        return None;
    }
    let pixel_offset = u32::from_le_bytes(bytes[10..14].try_into().ok()?) as usize;
    let header_size = u32::from_le_bytes(bytes[14..18].try_into().ok()?) as usize;
    if pixel_offset < 14
        || pixel_offset > bytes.len()
        || header_size < 12
        || header_size > bytes.len().saturating_sub(14)
    {
        return None;
    }
    Some(bytes[14..].to_vec())
}

fn emu_to_master(value: i64) -> i16 {
    i16::try_from((value * 2 + 1587) / 3175).unwrap_or(if value < 0 { i16::MIN } else { i16::MAX })
}

fn ppt_spacing(spacing: Spacing) -> i16 {
    match spacing {
        Spacing::Percent(value) => i16::try_from(value / 1000).unwrap_or(100),
        // Hundredths of a point as negative master units (eighths of a point).
        Spacing::Points(value) => -i16::try_from(value * 8 / 100).unwrap_or(i16::MAX),
    }
}

fn shape_color(color: Color) -> ShapeColor {
    let rgb = color.rgb();
    ShapeColor::rgb(rgb.r, rgb.g, rgb.b)
}

fn text_layout(body: &TextBody) -> TextLayout {
    let props = body.props;
    TextLayout {
        anchor: props.anchor.map(|anchor| match anchor {
            Anchor::Top => TextAnchor::Top,
            Anchor::Middle => TextAnchor::Middle,
            Anchor::Bottom => TextAnchor::Bottom,
        }),
        insets: props.insets.map(|[left, top, right, bottom]| {
            let inset = |value: i64| u32::try_from(value.max(0)).unwrap_or(0);
            TextInsets {
                left: inset(left),
                top: inset(top),
                right: inset(right),
                bottom: inset(bottom),
            }
        }),
        wrap: props.wrap,
        fit_shape_to_text: props.autofit.map(|autofit| autofit == Autofit::Shape),
        vertical: props.vertical,
    }
}

fn ppt_placeholder(kind: PlaceholderKind) -> Option<litchi_ppt::PlaceholderKind> {
    use litchi_ppt::PlaceholderKind as K;
    Some(match kind {
        PlaceholderKind::Title => K::Title,
        PlaceholderKind::CenterTitle => K::CenterTitle,
        PlaceholderKind::SubTitle => K::SubTitle,
        PlaceholderKind::Body => K::Body,
        PlaceholderKind::Object => K::Object,
        PlaceholderKind::Chart => K::Graph,
        PlaceholderKind::Table => K::Table,
        PlaceholderKind::ClipArt => K::ClipArt,
        PlaceholderKind::Diagram => K::OrgChart,
        PlaceholderKind::Media => K::Media,
        PlaceholderKind::Picture => K::Picture,
        PlaceholderKind::VerticalTitle => K::VerticalTitle,
        PlaceholderKind::VerticalBody => K::VerticalBody,
        PlaceholderKind::VerticalObject => K::VerticalObject,
        // Slide-level date, footer and slide-number placeholders hold the
        // master's text in PPT; on a slide they become plain text.
        PlaceholderKind::Date
        | PlaceholderKind::Footer
        | PlaceholderKind::SlideNumber
        | PlaceholderKind::Header
        | PlaceholderKind::SlideImage => return None,
    })
}

#[cfg(test)]
mod tests {
    use super::*;
    use crate::{LeafError, OnLoss, Options};
    use litchi_pptx::authoring::Slide;

    #[test]
    fn bad_shapes_are_refused_before_equation_losses_in_both_modes() {
        let mut builder = Builder::new();
        let slide = builder.add_slide().unwrap();
        builder
            .add_rich_textbox(slide, 10, 10, 200, 40, vec![PptParagraph::new("abcd")])
            .unwrap();
        let clean = builder.build().unwrap();
        let mut bytes = clean.to_bytes().unwrap();

        // An equation without a transform cannot be placed on the slide.
        let mut equation = Shape::new(1, ShapeKind::Shape { text_box: true });
        equation.equation = Some(
            r#"<oMath xmlns="http://schemas.openxmlformats.org/officeDocument/2006/math"><r><t>x</t></r></oMath>"#.into(),
        );
        let deck = Deck {
            slides: vec![Slide::new(vec![equation])],
            ..Deck::default()
        };
        let strict = Options::new().on_loss(OnLoss::Fail);
        let check =
            |package, options: &Options| finish(package, &deck, &mut Recorder::new(options));
        assert!(
            matches!(check(clean, &strict), Err(Error::LossRefused { finding })
            if finding.category == Category::Equations && finding.reason == Reason::NotRepresentable)
        );

        // Overstate the first paragraph run's character count in the only
        // StyleTextPropAtom. The PPT reader reports this repair when it reads the shape.
        let header = [0, 0, 0xA1, 0x0F];
        let mut atoms = bytes
            .windows(header.len())
            .enumerate()
            .filter(|(_, part)| *part == header);
        let count = atoms.next().unwrap().0 + 8;
        assert!(atoms.next().is_none());
        assert_eq!(&bytes[count..count + 4], &5_u32.to_le_bytes());
        bytes[count..count + 4].copy_from_slice(&9_u32.to_le_bytes());
        let damaged = litchi_ppt::Package::from_bytes(&bytes).unwrap();
        for verify in [true, false] {
            let options = strict.clone().verify_output(verify);
            assert!(
                matches!(check(damaged.clone(), &options), Err(Error::LossRefused { finding })
                if finding.category == Category::Shapes)
            );
        }
        let unchecked = Options::new().verify_output(false);
        assert!(matches!(
            check(damaged, &unchecked),
            Err(Error::Write {
                format: FileFormat::Ppt,
                source: LeafError::Ppt(litchi_ppt::Error::Corrupted(_))
            })
        ));

        // A record that extends past its enclosing textbox causes a hard read-back error.
        bytes[count - 4..count].copy_from_slice(&0xFFFF_u32.to_le_bytes());
        let unreadable = litchi_ppt::Package::from_bytes(&bytes).unwrap();
        assert!(matches!(
            check(unreadable, &strict),
            Err(Error::Write {
                format: FileFormat::Ppt,
                ..
            })
        ));
    }
}
