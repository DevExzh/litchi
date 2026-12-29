//! Writes the neutral model as a PPT presentation with `litchi-ppt`'s
//! builder.
//!
//! Slide masters and layouts are mapped to native master drawings.

mod losses;
mod placement;
mod sounds;

use litchi_core::{FileFormat, Position, RGBColor};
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
use std::collections::HashMap;

use super::model::Preset;
use super::model::{
    Align, Anchor, Arrow, ArrowSize, Autofit, Bullet, ClickSite, Color, Dash, Deck, Direction,
    Fill, Geometry, Line, Link, PathCommand, PlaceholderKind, Run, Shape, ShapeKind, Spacing,
    Speed, TextBody, TransitionEffect, Xfrm,
};
use super::presets;
use crate::error::{Error, Result};
use crate::report::{Category, ImageKind, Location, Reason, Recorder, ShapeContainer};

pub(super) fn write_error(error: litchi_ppt::writer::WriteError) -> Error {
    Error::write(
        FileFormat::Ppt,
        litchi_ppt::Error::Corrupted(error.to_string()),
    )
}

/// Writes `deck` as a PPT presentation.
pub(crate) fn write(
    mut source: super::model::SourceDeck,
    recorder: &mut Recorder<'_>,
) -> Result<litchi_ppt::Package> {
    let deck = &source.deck;
    let width = i32::try_from(deck.width).unwrap_or(i32::MAX);
    let height = i32::try_from(deck.height).unwrap_or(i32::MAX);
    let tips = std::mem::take(&mut source.actions.screen_tips);
    let mut writer = Writer {
        deck,
        recorder,
        builder: Builder::with_dimensions(width, height),
        fonts: HashMap::new(),
        pictures: HashMap::new(),
        next_shape: 0,
        navigation: &source.actions,
        output_slide: 0,
        tips,
        sounds: sounds::Sounds::new(&mut source.media),
    };
    writer.builder.use_slide_ids_for_hyperlinks();
    let masters = writer.masters()?;
    writer.write(&masters)?;
    let package = writer
        .builder
        .build()
        .map_err(|error| Error::write(FileFormat::Ppt, error))?;
    if writer.builder.hyperlink_cache_omitted() {
        writer.recorder.unmapped(
            Category::Metadata,
            Location::Document,
            "Office hyperlink cache",
        )?;
    }
    drop(writer.builder);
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

#[derive(Clone, Copy)]
enum TextOwner {
    Shape,
    TableCell,
}

struct MasterMap {
    main: usize,
    layouts: Vec<usize>,
}

fn layout_geometry(role: super::model::LayoutRole) -> litchi_ppt::writer::spec::SlideLayoutType {
    use super::model::LayoutRole as R;
    use litchi_ppt::writer::spec::SlideLayoutType as G;
    match role {
        R::Title => G::TitleSlide,
        R::TitleOnly => G::TitleOnly,
        R::TwoContent | R::Comparison => G::TwoColumns,
        R::TitleAndContent | R::SectionHeader | R::ContentWithCaption | R::PictureWithCaption => {
            G::TitleBody
        },
        R::VerticalTitleAndText => G::VerticalTitleBody,
        _ => G::Blank,
    }
}

/// OfficeArt hints put the title first, then content slots in layout order.
fn layout_hint(
    layout: &super::model::Layout,
) -> (litchi_ppt::writer::spec::SlideLayoutType, [u8; 8], bool) {
    use litchi_ppt::PlaceholderKind as P;
    use litchi_ppt::writer::spec::SlideLayoutType as G;
    let preferred = layout_geometry(layout.role);
    let mut title = None;
    let mut body = [(0_i64, 0_i64, 0_u8); 4];
    let mut count = 0;
    for shape in &layout.shapes {
        let Some(kind) = shape.placeholder.and_then(|p| ppt_placeholder(p.kind)) else {
            continue;
        };
        match kind {
            P::MasterDate | P::MasterFooter | P::MasterHeader | P::MasterSlideNumber => continue,
            P::Title | P::CenterTitle | P::VerticalTitle => {
                if title.replace(kind as u8).is_some() {
                    return (G::Blank, [0; 8], true);
                }
            },
            _ => {
                let Some(slot) = body.get_mut(count) else {
                    return (G::Blank, [0; 8], true);
                };
                let bounds = shape.xfrm.unwrap_or_default();
                *slot = (bounds.x, bounds.y, kind as u8);
                count += 1;
            },
        }
    }
    // Layouts with rows list slots from top to bottom. The remaining
    // multi-slot forms list the columns from left to right.
    let sorted_hints = |geometry| {
        let mut slots = body;
        slots[..count].sort_by_key(|&(x, y, _)| match geometry {
            G::TwoRows | G::TwoColumnsRow => (y, x),
            _ => (x, y),
        });
        let mut hints = [0; 8];
        for (out, p) in hints.iter_mut().zip(
            title
                .into_iter()
                .chain(slots[..count].iter().map(|&(_, _, p)| p)),
        ) {
            *out = p;
        }
        hints
    };
    // PowerPoint cannot print or export a title slide whose hints are an
    // ordinary title and body, unless it has these placeholders.
    let ordinary_title = title != Some(P::CenterTitle as u8);
    let preferred = match preferred {
        G::TitleSlide if ordinary_title => G::TitleBody,
        preferred => preferred,
    };
    let hints = sorted_hints(preferred);
    if preferred.accepts_slide_placeholders(&hints) && (preferred != G::Blank || hints == [0; 8]) {
        return (preferred, hints, false);
    }
    let vertical_pair = count == 2 && body[0].1.abs_diff(body[1].1) > body[0].0.abs_diff(body[1].0);
    let pair = if vertical_pair {
        [G::TwoRows, G::TwoColumns]
    } else {
        [G::TwoColumns, G::TwoRows]
    };
    let mut columns = body;
    columns[..count].sort_by_key(|&(x, y, _)| (x, y));
    let two_left =
        count == 3 && columns[0].0.abs_diff(columns[1].0) < columns[1].0.abs_diff(columns[2].0);
    let triple = if two_left {
        [G::TwoRowsColumn, G::ColumnTwoRows]
    } else {
        [G::ColumnTwoRows, G::TwoRowsColumn]
    };
    for closest in [
        G::TitleSlide,
        G::TitleOnly,
        G::TitleBody,
        pair[0],
        pair[1],
        triple[0],
        triple[1],
        G::TwoColumnsRow,
        G::FourObjects,
        G::BigObject,
        G::VerticalTitleBody,
        G::VerticalTwoRows,
    ] {
        let hints = sorted_hints(closest);
        if closest.accepts_slide_placeholders(&hints)
            && !(closest == G::TitleSlide && ordinary_title)
        {
            return (closest, hints, true);
        }
    }
    (G::Blank, [0; 8], true)
}

struct Writer<'d, 'r, 'o> {
    deck: &'d Deck,
    recorder: &'r mut Recorder<'o>,
    builder: Builder,
    fonts: HashMap<String, u16>,
    next_shape: usize,
    navigation: &'d super::model::DrawingActions,
    output_slide: usize,
    tips: HashMap<ClickSite, String>,
    sounds: sounds::Sounds<'d>,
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
    fn masters(&mut self) -> Result<Vec<MasterMap>> {
        let used: std::collections::HashSet<_> = self
            .deck
            .slides
            .iter()
            .filter_map(|slide| slide.layout.map(|layout| (slide.master, layout)))
            .collect();
        let mut maps = Vec::new();
        for (index, master) in self.deck.masters.iter().enumerate() {
            let main = if index == 0 {
                0
            } else {
                self.builder.add_master().map_err(write_error)?
            };
            let master_location = Location::Master { index };
            let mut drawing = Vec::new();
            self.master_drawing(
                &master.shapes,
                false,
                Space::IDENTITY,
                master_location,
                &mut drawing,
            )?;
            self.builder
                .set_master_shapes(main, drawing)
                .map_err(write_error)?;
            let mut layouts = Vec::new();
            let mut has_title = false;
            for (n, layout) in master.layouts.iter().enumerate() {
                let location = Location::Layout { index: n };
                if !used.contains(&(index, n))
                    || (layout.shapes.is_empty() && !layout.hide_master_shapes)
                {
                    layouts.push(main);
                    continue;
                }
                let title = layout.role == super::model::LayoutRole::Title && !has_title;
                let layout_master = if title {
                    has_title = true;
                    self.builder.add_title_master(main)
                } else {
                    self.builder.add_master()
                }
                .map_err(write_error)?;
                let mut drawing = Vec::new();
                // Put the effective decorations on the selected master. A
                // title master still links to its main master for text styles.
                if !layout.hide_master_shapes {
                    for shape in master.shapes.iter().filter(|s| s.placeholder.is_none()) {
                        self.master_drawing(
                            std::slice::from_ref(shape),
                            false,
                            Space::IDENTITY,
                            location,
                            &mut drawing,
                        )?;
                    }
                }
                self.master_drawing(
                    &layout.shapes,
                    title,
                    Space::IDENTITY,
                    location,
                    &mut drawing,
                )?;
                self.builder
                    .set_master_shapes(layout_master, drawing)
                    .map_err(write_error)?;
                layouts.push(layout_master);
            }
            maps.push(MasterMap { main, layouts });
        }
        Ok(maps)
    }

    fn master_drawing(
        &mut self,
        shapes: &[Shape],
        title: bool,
        space: Space,
        location: Location,
        out: &mut Vec<(ShapeProperties, ShapeOptions)>,
    ) -> Result<()> {
        use litchi_ppt::PlaceholderKind as P;
        for shape in shapes {
            let Some(xfrm) = shape.xfrm.map(|x| space.apply(x)) else {
                self.missing_links(shape, location)?;
                if shape.placeholder.is_none() {
                    self.recorder.dropped(
                        Category::MastersLayouts,
                        location,
                        Reason::UnreadableSource,
                    )?;
                }
                continue;
            };
            self.frame_losses(shape, location, true)?;
            if let ShapeKind::Group { children, child } = &shape.kind {
                if child.2 <= 0 || child.3 <= 0 {
                    self.recorder.dropped(
                        Category::MastersLayouts,
                        location,
                        Reason::UnreadableSource,
                    )?;
                    continue;
                }
                self.master_drawing(
                    children,
                    title,
                    Space {
                        offset: (xfrm.x as f64, xfrm.y as f64),
                        scale: (
                            xfrm.cx as f64 / child.2 as f64,
                            xfrm.cy as f64 / child.3 as f64,
                        ),
                        child: (child.0 as f64, child.1 as f64),
                    },
                    location,
                    out,
                )?;
                self.recorder
                    .degraded(Category::Shapes, location, Reason::Approximated)?;
                continue;
            }
            let Some((properties, mut options)) = self.drawing_shape(shape, xfrm, location)? else {
                self.recorder.dropped(
                    Category::MastersLayouts,
                    location,
                    Reason::NotRepresentable,
                )?;
                continue;
            };
            if let Some(ph) = shape.placeholder {
                let kind = match ph.kind {
                    PlaceholderKind::Title
                    | PlaceholderKind::CenterTitle
                    | PlaceholderKind::VerticalTitle => {
                        if title {
                            P::MasterCenterTitle
                        } else {
                            P::MasterTitle
                        }
                    },
                    PlaceholderKind::Date => P::MasterDate,
                    PlaceholderKind::SlideNumber => P::MasterSlideNumber,
                    PlaceholderKind::Footer => P::MasterFooter,
                    PlaceholderKind::Header | PlaceholderKind::SlideImage => {
                        self.recorder.dropped(
                            Category::Placeholders,
                            location,
                            Reason::NotRepresentable,
                        )?;
                        continue;
                    },
                    _ => {
                        if title {
                            P::MasterSubTitle
                        } else {
                            P::MasterBody
                        }
                    },
                };
                options = options.placeholder(kind);
            }
            self.recorder
                .converted(Category::Hyperlinks, retained_clicks(&properties));
            out.push((properties, options));
        }
        Ok(())
    }

    fn write(&mut self, masters: &[MasterMap]) -> Result<()> {
        let deck = self.deck;
        for (index, slide) in deck.slides.iter().enumerate() {
            // Only a lack of drawing identifiers refuses a slide.
            let number = self.builder.add_slide().map_err(|_full| {
                let reason = "a PPT presentation holds at most 4094 slides and layouts";
                Error::write(
                    FileFormat::Ppt,
                    litchi_ppt::Error::ResourceLimit(reason.into()),
                )
            })?;
            let chosen = masters.get(slide.master);
            let selected = chosen.map_or(0, |m| {
                slide
                    .layout
                    .and_then(|n| m.layouts.get(n))
                    .copied()
                    .unwrap_or(m.main)
            });
            self.builder
                .set_slide_master(index, selected)
                .map_err(write_error)?;
            let location = Location::Slide { slide: index };
            // The background, then the layout and master decorations.
            let master = deck.masters.get(slide.master);
            let layout = master
                .and_then(|master| slide.layout.and_then(|layout| master.layouts.get(layout)));
            if let Some(layout) = layout {
                let (geometry, placeholders, approximated) = layout_hint(layout);
                if approximated {
                    self.recorder.degraded(
                        Category::MastersLayouts,
                        location,
                        Reason::Approximated,
                    )?;
                }
                self.builder
                    .set_slide_layout(index, geometry, placeholders, !slide.hide_master_shapes)
                    .map_err(write_error)?;
            }
            if let Some(fill) = slide
                .background
                .as_ref()
                .or_else(|| layout.and_then(|layout| layout.background.as_ref()))
                .or_else(|| master.and_then(|master| master.background.as_ref()))
                .filter(|fill| !matches!(fill, Fill::Inherit))
            {
                let style = self.fill(fill, location, Category::Backgrounds)?;
                self.builder
                    .set_slide_background(number, Some(style))
                    .map_err(write_error)?;
                self.recorder.converted(Category::Backgrounds, 1);
            }
            let mut targets = HashMap::new();
            self.next_shape = 0;
            self.output_slide = index;
            let source = self
                .navigation
                .source_slides
                .get(index)
                .copied()
                .unwrap_or(index);
            for shape in &slide.shapes {
                let location = self.drawing_location(ShapeContainer::Slide(source));
                let before = self
                    .builder
                    .slide_shape_count(number)
                    .map_err(write_error)?;
                self.shape(number, shape, Space::IDENTITY, location)?;
                let after = self
                    .builder
                    .slide_shape_count(number)
                    .map_err(write_error)?;
                self.sounds.actions(
                    number,
                    shape.id,
                    (after == before + 1 && !matches!(shape.kind, ShapeKind::Group { .. }))
                        .then_some(before),
                    location,
                    self.recorder,
                )?;
                if slide.timing.is_some() {
                    super::animation::index_target(
                        &mut targets,
                        shape,
                        super::animation::Target {
                            location,
                            shape_index: (after == before + 1).then_some(before),
                        },
                    );
                }
            }
            if let Some(sequence) = &slide.timing {
                super::animation::write(
                    &mut self.builder,
                    number,
                    sequence,
                    &targets,
                    self.recorder,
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
            self.sounds
                .actions(number, 0, None, location, self.recorder)?;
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
        for show in &deck.custom_shows {
            self.builder.add_custom_show(PptCustomShow {
                name: show.name.clone(),
                slide_indices: show.slides.clone(),
            });
            self.recorder.converted(Category::SlideShows, 1);
        }
        self.sounds.publish(&mut self.builder, self.recorder)?;
        if deck.masters.iter().any(|master| !master.layouts.is_empty()) {
            // PPT has no layout parts. Layout-only content is reported above
            // while representable master text stays on its selected master.
            self.recorder
                .degraded(Category::Themes, Location::Document, Reason::Approximated)?;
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

    fn chart(
        &mut self,
        slide: usize,
        frame: Option<Xfrm>,
        spec: &super::model::chart::Spec,
        location: Location,
    ) -> Result<()> {
        use super::model::chart::Kind;
        use litchi_ppt::builder::{Chart, ChartKind};
        let Some(frame) = frame else {
            return self
                .recorder
                .dropped(Category::Charts, location, Reason::UnreadableSource);
        };
        let limits = self.recorder.options().image_limits;
        let preview = super::chart_preview::render(spec, &limits)
            .and_then(|emf| {
                litchi_imgconv::convert_metafile(
                    &emf,
                    litchi_imgconv::InputFormat::Emf,
                    litchi_imgconv::OutputFormat::Png,
                    litchi_imgconv::Options::default().limits(limits),
                )
                .ok()
            })
            .map(|image| {
                self.builder
                    .add_picture_data_as(image.bytes, PictureKind::Png)
            })
            .transpose()
            .map_err(write_error)?;
        let kind = match spec.variant().kind {
            Kind::Column | Kind::Bar => Some(ChartKind::Bar),
            Kind::Line => Some(ChartKind::Line),
            Kind::Pie => Some(ChartKind::Pie),
            _ => None,
        };
        let embedded = if let Some(kind) = kind {
            let mut chart = Chart::new(kind);
            if let Some(picture) = preview {
                chart.set_preview(picture);
            }
            if let Some(title) = spec.title() {
                chart.set_title(title);
            }
            chart.set_categories(spec.categories().iter().cloned());
            spec.series().iter().all(|series| {
                chart
                    .add_series(Some(&series.name), series.values.clone())
                    .is_ok()
            }) && self
                .builder
                .add_chart(
                    slide,
                    emu_to_points(frame.x),
                    emu_to_points(frame.y),
                    emu_to_points(frame.cx),
                    emu_to_points(frame.cy),
                    chart,
                )
                .is_ok()
        } else {
            false
        };
        if !embedded {
            if let Some(picture) = preview {
                self.builder
                    .add_shape_with(
                        slide,
                        ShapeProperties {
                            shape_type: ShapeType::Picture,
                            x: clamp32(frame.x),
                            y: clamp32(frame.y),
                            width: clamp32(frame.cx.max(0)),
                            height: clamp32(frame.cy.max(0)),
                            picture_index: Some(picture),
                            fill: Some(FillStyle::picture(picture)),
                            ..Default::default()
                        },
                        ShapeOptions::new(),
                    )
                    .map_err(write_error)?;
                return self.recorder.degraded(
                    Category::Charts,
                    location,
                    Reason::ReplacedByPicture,
                );
            }
            return self
                .recorder
                .dropped(Category::Charts, location, Reason::NotRepresentable);
        }
        self.recorder.converted(Category::Charts, 1);
        // Graph preserves the cached data and title. Its axes, legend and style use Graph defaults.
        self.recorder
            .degraded(Category::Charts, location, Reason::Approximated)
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
        let Location::Shape { container, index } = location else {
            unreachable!("slide drawing has a location")
        };
        let site = ClickSite::shape(slide, index as u32);
        let xfrm = shape.xfrm.map(|xfrm| space.apply(xfrm));
        if xfrm.is_none() {
            self.missing_links(shape, location)?;
        } else if !matches!(shape.kind, ShapeKind::Group { .. } | ShapeKind::Table(_)) {
            self.frame_losses(shape, location, false)?;
        }
        match &shape.kind {
            ShapeKind::Group { children, child } => {
                let Some(group) = xfrm else { return Ok(()) };
                let flatten = placement::has_media(children, &self.sounds, slide);
                self.frame_losses(shape, location, flatten)?;
                if flatten {
                    self.recorder
                        .degraded(Category::Shapes, location, Reason::Approximated)?;
                    return self.flatten_media(
                        slide,
                        children,
                        placement::Transform::group(group, *child),
                        location,
                    );
                }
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
                if let Some(frame) = self.group_frame(shape, site) {
                    self.builder.set_group_frame(frame).map_err(write_error)?;
                }
                for child_shape in children {
                    let child_location = self.drawing_location(container);
                    self.shape(slide, child_shape, Space::IDENTITY, child_location)?;
                }
                self.builder.end_group(slide).map_err(write_error)?;
                return Ok(());
            },
            ShapeKind::Chart(spec) => return self.chart(slide, xfrm, spec, location),
            ShapeKind::Table(table) => {
                let Some(xfrm) = xfrm else { return Ok(()) };
                let rows = table.rows.len();
                let columns = table.columns.len();
                if rows == 0 || columns == 0 {
                    return self.missing_links(shape, location);
                }
                let Ok(mut converted) = PptTable::new(rows, columns) else {
                    self.missing_links(shape, location)?;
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
                self.frame_losses(shape, location, false)?;
                if let Some(frame) = self.group_frame(shape, site) {
                    converted.set_frame(frame);
                }
                for (column, width) in table.columns.iter().enumerate() {
                    let _ = converted.set_column_width(column, emu_to_points(*width).max(1));
                }
                let mut lossy = false;
                for (row, (height, cells)) in table.rows.iter().enumerate() {
                    let _ = converted.set_row_height(row, emu_to_points(*height).max(1));
                    for (column, cell) in cells.iter().enumerate() {
                        if !converted.has_cell(row, column)
                            || cell.grid_span == 0
                            || cell.row_span == 0
                        {
                            self.missing_text(
                                &cell.text,
                                location,
                                "omitted table cell hyperlink",
                            )?;
                            continue;
                        }
                        self.cell_losses(cell, location)?;
                        if (cell.grid_span > 1 || cell.row_span > 1)
                            && converted
                                .merge_cells(
                                    row,
                                    column,
                                    cell.row_span as usize,
                                    cell.grid_span as usize,
                                )
                                .is_err()
                        {
                            lossy = true;
                        }
                        if !cell.text.is_empty() {
                            let actions = self.text_links(
                                &cell.text,
                                location,
                                ClickSite {
                                    cell: Some((row, column)),
                                    ..site
                                },
                            )?;
                            let count = actions.len() as u64;
                            converted
                                .set_cell_content(
                                    row,
                                    column,
                                    self.paragraphs(&cell.text, location, TextOwner::TableCell)?,
                                    actions,
                                )
                                .map_err(write_error)?;
                            self.recorder.converted(Category::Hyperlinks, count);
                        }
                        if let Some(Fill::Solid { color, alpha }) = cell.fill.as_ref() {
                            if *alpha > 0 {
                                let _ = converted.set_cell_fill_rgb(
                                    row,
                                    column,
                                    shape_color(*color).to_rgbx(),
                                );
                            }
                        }
                        for (index, border) in cell.borders.iter().enumerate() {
                            let Some(Line::Solid { color, width, .. }) = border else {
                                if !matches!(border, None | Some(Line::None | Line::Inherit)) {
                                    lossy = true;
                                }
                                continue;
                            };
                            let candidate = PptCellBorder {
                                color: shape_color(*color).to_rgbx(),
                                width_pt: emu_to_points(width.unwrap_or(9_525)).max(1),
                            };
                            let side = match index {
                                0 => PptCellBorderSide::Left,
                                1 => PptCellBorderSide::Top,
                                2 => PptCellBorderSide::Right,
                                _ => PptCellBorderSide::Bottom,
                            };
                            let _ = converted.set_cell_border(row, column, side, candidate);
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
                    payload: None,
                    ..
                } = &shape.kind
                {
                    // Keep the poster through the ordinary fallback path below.
                    self.recorder.unmapped(
                        Category::Media,
                        location,
                        shape
                            .name
                            .as_deref()
                            .filter(|name| !name.is_empty())
                            .unwrap_or("media"),
                    )?;
                }
                if let ShapeKind::Opaque {
                    what: super::model::Opaque::Media,
                    payload: Some(payload),
                    ..
                } = &shape.kind
                {
                    let name = shape
                        .name
                        .as_deref()
                        .filter(|name| !name.is_empty())
                        .or_else(|| payload.target.as_deref()?.rsplit('/').next())
                        .unwrap_or("audio");
                    let Some(frame) = xfrm.filter(sounds::fits_anchor) else {
                        self.recorder.unmapped(
                            Category::Media,
                            location,
                            &format!("{name} (invalid position)"),
                        )?;
                        return Ok(());
                    };
                    let Some(target) = payload.target.as_deref().filter(|_| {
                        payload.media_kind == Some(super::model::MediaKind::Audio)
                            && matches!(payload.content_type.as_str(), "audio/wav" | "audio/x-wav")
                    }) else {
                        self.recorder.unmapped(Category::Media, location, name)?;
                        return Ok(());
                    };
                    let Some(index) =
                        self.sounds
                            .reference(target, name, location, self.recorder)?
                    else {
                        return Ok(());
                    };
                    let preview = match fallback {
                        Some(image) => self.picture(image.0, location)?,
                        None => None,
                    };
                    self.sounds.frame(
                        index,
                        sounds::Frame {
                            slide,
                            rect: frame,
                            name_location: shape
                                .name
                                .as_ref()
                                .is_some_and(|s| !s.is_empty())
                                .then_some(location),
                            hidden: shape.hidden,
                            position: self.builder.media_position(slide).map_err(write_error)?,
                            preview,
                        },
                    );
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
        let Some(xfrm) = xfrm else {
            if shape.text.as_ref().is_some_and(|text| !text.is_empty()) {
                self.recorder
                    .dropped(Category::Text, location, Reason::UnreadableSource)?;
            }
            return Ok(());
        };
        if let Some((properties, options)) = self.drawing_shape(shape, xfrm, location)? {
            let retained = retained_clicks(&properties);
            self.builder
                .add_shape_with(slide, properties, options)
                .map_err(write_error)?;
            self.recorder.converted(Category::Hyperlinks, retained);
            self.recorder.converted(Category::Shapes, 1);
        }
        Ok(())
    }

    fn drawing_shape(
        &mut self,
        shape: &Shape,
        mut xfrm: Xfrm,
        location: Location,
    ) -> Result<Option<(ShapeProperties, ShapeOptions)>> {
        // OfficeArt stores the bounds of a shape turned by 45 to 135 or 225
        // to 315 degrees with width and height exchanged.
        let degrees = f64::from(xfrm.rotation) / 60000.0;
        let normalized = degrees.rem_euclid(360.0);
        if (45.0..135.0).contains(&normalized) || (225.0..315.0).contains(&normalized) {
            let (center_x, center_y) = (
                i128::from(xfrm.x) * 2 + i128::from(xfrm.cx),
                i128::from(xfrm.y) * 2 + i128::from(xfrm.cy),
            );
            std::mem::swap(&mut xfrm.cx, &mut xfrm.cy);
            xfrm.x = ((center_x - i128::from(xfrm.cx)) / 2)
                .clamp(i128::from(i64::MIN), i128::from(i64::MAX)) as i64;
            xfrm.y = ((center_y - i128::from(xfrm.cy)) / 2)
                .clamp(i128::from(i64::MIN), i128::from(i64::MAX)) as i64;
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
        // The rich-text box builder rounds the origin and size independently
        // in points, before the two edges are encoded in master units.
        if matches!(shape.kind, ShapeKind::Shape { text_box: true })
            && shape.text.is_some()
            && matches!(
                location,
                Location::Shape {
                    container: ShapeContainer::Slide(_),
                    ..
                }
            )
        {
            use litchi_core::unit::pt_to_emu_i32;
            properties.x = pt_to_emu_i32(emu_to_points(xfrm.x));
            properties.y = pt_to_emu_i32(emu_to_points(xfrm.y));
            properties.width = pt_to_emu_i32(emu_to_points(xfrm.cx).max(1));
            properties.height = pt_to_emu_i32(emu_to_points(xfrm.cy).max(1));
        }
        let mut options = ShapeOptions::new();
        options.name.clone_from(&shape.name);
        options.description.clone_from(&shape.description);
        options.hidden = shape.hidden;
        let linear;
        match &shape.kind {
            ShapeKind::Picture { image, crop } => {
                let Some(id) = self.picture(image.0, location)? else {
                    self.missing_links(shape, location)?;
                    return Ok(None);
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
            _ => return Ok(None),
        }
        if !matches!(shape.kind, ShapeKind::Picture { .. }) {
            properties.fill = Some(self.fill(&shape.fill, location, Category::Shapes)?);
            properties.line = Some(self.line(&shape.line, linear));
        } else if let Line::Solid { .. } = shape.line {
            properties.line = Some(self.line(&shape.line, false));
        }
        if let Some(placeholder) = shape.placeholder {
            if let Some(kind) = ppt_placeholder(placeholder.kind) {
                options = options.placeholder(kind);
            }
        }
        let site = match location {
            Location::Shape {
                container: ShapeContainer::Slide(_),
                index,
            } => ClickSite::shape(self.output_slide, index as u32),
            _ => ClickSite::shape(usize::MAX, shape.id),
        };
        if let Some(body) = &shape.text {
            self.layout_losses(body, location)?;
            if !body.paragraphs.is_empty() && !body.is_empty() {
                properties.paragraphs = Some(self.paragraphs(body, location, TextOwner::Shape)?);
                properties.text_interactions = self.text_links(body, location, site)?;
            }
            options = options.text_layout(text_layout(body));
        }
        if let Some(link) = &shape.click {
            if let Some(click) = self.interaction(link, site) {
                properties.interactions.push(click);
            } else {
                self.recorder.unmapped(
                    Category::Hyperlinks,
                    location,
                    &format!("missing shape click target {link:?}"),
                )?;
            }
        }
        if properties.freeform_geometry.is_some() && properties.validate().is_err() {
            properties.freeform_geometry = None;
            properties.shape_type = ShapeType::Rectangle;
            self.recorder
                .degraded(Category::Shapes, location, Reason::Approximated)?;
        }
        Ok(Some((properties, options)))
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

    fn fill(&mut self, fill: &Fill, location: Location, category: Category) -> Result<FillStyle> {
        Ok(match fill {
            Fill::None | Fill::Inherit => FillStyle::none(),
            Fill::Solid { color, alpha } => {
                let style = FillStyle::solid(shape_color(*color));
                if alpha % 1000 != 0 {
                    self.recorder
                        .unmapped(category, location, "fractional fill transparency")?;
                }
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
                if stops.len() > 2
                    || stops.first().is_some_and(|s| s.0 != 0)
                    || stops.last().is_some_and(|s| s.0 != 100_000)
                {
                    self.recorder
                        .unmapped(category, location, "gradient stop positions")?;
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
                    .degraded(category, location, Reason::Approximated)?;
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

    fn paragraphs(
        &mut self,
        body: &TextBody,
        location: Location,
        owner: TextOwner,
    ) -> Result<Vec<PptParagraph>> {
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
                runs.push(self.run(run, &mut lossy, owner));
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
        site: ClickSite,
    ) -> Result<Vec<litchi_ppt::TextInteraction>> {
        let mut interactions = Vec::new();
        if !losses::linked(body) {
            return Ok(interactions);
        }
        let limits = litchi_ppt::TextInteractionLimits::default();
        let oversized = body
            .paragraphs
            .iter()
            .flat_map(|p| &p.runs)
            .map(|r| r.text.len().max(1))
            .sum::<usize>()
            .saturating_add(body.paragraphs.len())
            > limits.max_text_units as usize
            && body.text().encode_utf16().count() > limits.max_text_units as usize;
        let mut offset = 0u32;
        for (index, paragraph) in body.paragraphs.iter().enumerate() {
            offset = offset.saturating_add(u32::from(index > 0));
            for (run_index, run) in paragraph.runs.iter().enumerate() {
                let start = offset;
                offset = offset.saturating_add(if run.line_break {
                    1
                } else {
                    u32::try_from(run.text.encode_utf16().count()).unwrap_or(u32::MAX)
                });
                if let Some(link) = &run.props.link {
                    if !oversized
                        && interactions.len() < limits.max_interactions
                        && let Ok(range) = litchi_ppt::TextRange::new(start, offset)
                        && let Some(click) = self.interaction(
                            link,
                            ClickSite {
                                run: Some((index, run_index)),
                                ..site
                            },
                        )
                        && let Ok(action) = litchi_ppt::TextInteraction::new(range, click)
                    {
                        interactions.push(action);
                    } else {
                        self.recorder.unmapped(
                            Category::Hyperlinks,
                            location,
                            &format!("text hyperlink range {link:?}"),
                        )?;
                    }
                }
            }
        }
        Ok(interactions)
    }

    fn group_frame(
        &mut self,
        shape: &Shape,
        site: ClickSite,
    ) -> Option<litchi_ppt::writer::shape_options::GroupFrame> {
        if !shape.hidden
            && shape.click.is_none()
            && shape.name.as_deref().is_none_or(str::is_empty)
            && shape.description.as_deref().is_none_or(str::is_empty)
        {
            return None;
        }
        let mut frame = litchi_ppt::writer::shape_options::GroupFrame::default();
        frame.name.clone_from(&shape.name);
        frame.description.clone_from(&shape.description);
        frame.hidden = shape.hidden;
        frame.click = shape
            .click
            .as_ref()
            .and_then(|link| self.interaction(link, site));
        Some(frame)
    }

    fn interaction(&mut self, link: &Link, site: ClickSite) -> Option<litchi_ppt::Interaction> {
        use litchi_ppt::{
            Interaction, InteractionAction, InteractionJump, InteractionLinkTarget,
            InteractionTrigger,
        };
        let tip = self.tips.remove(&site);
        // PowerPoint uses just the jump atom for history and end-show
        // actions. A tip needs a definition to hold its extension.
        if tip.is_none() && matches!(link, Link::LastSlideViewed | Link::EndShow) {
            let mut click = Interaction::new(
                InteractionTrigger::Click,
                InteractionAction::Jump,
                InteractionLinkTarget::Nil,
            );
            click.jump = if *link == Link::LastSlideViewed {
                InteractionJump::LastSlideViewed
            } else {
                InteractionJump::EndShow
            };
            return Some(click);
        }
        let target = match link {
            Link::Url(url) => HyperlinkTarget::Url(url.clone()),
            Link::Slide(index) => {
                self.deck.slides.get(*index)?;
                HyperlinkTarget::Slide(u32::try_from(index.checked_add(1)?).ok()?)
            },
            Link::CustomShow(index) => {
                let show = self.deck.custom_shows.get(*index)?;
                if show.slides.is_empty() {
                    return None;
                }
                HyperlinkTarget::CustomShow(show.name.clone())
            },
            Link::NextSlide => HyperlinkTarget::NextSlide,
            Link::PreviousSlide => HyperlinkTarget::PrevSlide,
            Link::FirstSlide => HyperlinkTarget::FirstSlide,
            Link::LastSlide => HyperlinkTarget::LastSlide,
            Link::LastSlideViewed => HyperlinkTarget::LastSlideViewed,
            Link::EndShow => HyperlinkTarget::EndShow,
        };
        let id = self.builder.add_hyperlink_with_tip(
            Hyperlink {
                target,
                ..Hyperlink::next_slide()
            },
            tip,
        );
        self.builder.hyperlink_interaction(id)
    }

    fn run(&mut self, run: &Run, lossy: &mut bool, owner: TextOwner) -> PptTextRun {
        let text = if run.line_break {
            "\u{b}".to_owned()
        } else {
            let text = run.text.replace(['\r', '\n'], "\u{b}");
            match owner {
                TextOwner::TableCell => text,
                TextOwner::Shape => text.replace('\u{a0}', " "),
            }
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

fn retained_clicks(properties: &ShapeProperties) -> u64 {
    (properties.text_interactions.len() + properties.interactions.len()) as u64
}

fn clamp32(value: i64) -> i32 {
    i32::try_from(value).unwrap_or(if value < 0 { i32::MIN } else { i32::MAX })
}

fn emu_to_points(value: i64) -> i32 {
    clamp32(value.saturating_add(6350).div_euclid(12_700))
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
    fn a_deck_with_too_many_slides_is_refused_with_the_reason() {
        let deck = |slides| Deck {
            slides: vec![Slide::new(Vec::new()); slides],
            ..Deck::default()
        };
        let options = Options::default();
        let full = write(deck(4_094).into(), &mut Recorder::new(&options)).unwrap();
        assert_eq!(full.presentation().unwrap().slide_count(), 4_094);
        let error = write(deck(4_095).into(), &mut Recorder::new(&options)).unwrap_err();
        let reason = std::error::Error::source(&error).unwrap().to_string();
        assert!(reason.contains("at most 4094 slides"), "{reason}");
    }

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
