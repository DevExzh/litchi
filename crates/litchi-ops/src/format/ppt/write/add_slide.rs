//! Resolve the add-only body shorthand before staging the native slide.
use super::{
    Code, Error, FileFormat, Operation, Position, Props, Result, SLIDE_WRITE_TABLE, Scalar,
    SlideSetter, invalid_geometry,
};
use litchi_ppt::package::edit;
use litchi_ppt::slide_order::{BackgroundEdit, DrawingChange, SlideSettings};
use litchi_ppt::writer::spec::SlideLayoutType as Layout;

#[derive(Default)]
pub(super) struct Slide {
    name: Option<String>,
    title: Option<String>,
    body: Option<String>,
    layout: Option<Layout>,
    duplicate: Option<Position>,
    hidden: bool,
    advance: Option<edit::SlideAdvance>,
    visual: Option<edit::SlideTransitionVisual>,
    background: Option<Box<BackgroundEdit>>,
}

impl Slide {
    pub(super) fn parse(props: &Props<'_>, limits: &super::SemanticLimits) -> Result<Self> {
        let mut slide = Self::default();
        let mut click = None;
        let mut delay = None;
        let mut seen = 0u128;
        for (key, value) in props.iter() {
            let annotate = |e: Error| {
                e.with_format(FileFormat::Ppt)
                    .with_property_wire(key.as_str())
            };
            let (index, entry) = SLIDE_WRITE_TABLE.resolve(key.as_str()).map_err(annotate)?;
            if seen & (1 << index) != 0 {
                return Err(annotate(Error::new(
                    Code::InvalidArgument,
                    "duplicate slide property",
                )));
            }
            seen |= 1 << index;
            entry
                .prepare(Operation::Add, value, |setter, value| {
                    match (setter, value) {
                        (SlideSetter::DuplicateFrom, Some(Scalar::Int(n))) => {
                            slide.duplicate = Some(Position::new((n - 1) as usize));
                        },
                        (SlideSetter::Hidden, Some(Scalar::Bool(hidden))) => slide.hidden = hidden,
                        (SlideSetter::AdvanceClick, Some(Scalar::Bool(v))) => click = Some(v),
                        (SlideSetter::AdvanceTime, Some(Scalar::Int(v))) => delay = Some(v as u32),
                        (SlideSetter::AdvanceTime, None) => {},
                        (SlideSetter::Transition, Some(Scalar::Text(v))) => {
                            slide.visual = transition(v)?;
                        },
                        (SlideSetter::Background, value) => {
                            let mut background = BackgroundEdit::default();
                            super::background::assign(
                                &mut background,
                                "background",
                                value,
                                limits.max_staged_bytes(),
                            )?;
                            if matches!(
                                background.paint,
                                Some(
                                    DrawingChange::Image { .. }
                                        | DrawingChange::KeepImage
                                        | DrawingChange::Pattern(..)
                                )
                            ) {
                                return Err(Error::new(
                                    Code::UnsupportedProperty,
                                    "set a picture or pattern background after adding the slide",
                                ));
                            }
                            slide.background = Some(Box::new(background));
                        },
                        (SlideSetter::Name, Some(Scalar::Text(s))) => {
                            slide.name = Some(s.to_owned())
                        },
                        (SlideSetter::Title, Some(Scalar::Text(s))) => {
                            slide.title = Some(s.to_owned())
                        },
                        (SlideSetter::Body, Some(Scalar::Text(s))) => {
                            slide.body = Some(s.to_owned())
                        },
                        (SlideSetter::Layout, Some(Scalar::Text(s))) => {
                            slide.layout =
                                Some(super::super::layout::parse(s).ok_or_else(|| {
                                    if s.is_empty() || s.parse::<i64>().is_ok() {
                                        invalid_geometry(
                                            "invalid binary slide layout number or empty name",
                                        )
                                    } else {
                                        Error::new(
                                            Code::UnsupportedProperty,
                                            "no matching binary slide layout",
                                        )
                                        .with_suggestion(super::super::layout::suggestion())
                                    }
                                })?);
                        },
                        _ => return Err(invalid_geometry("invalid slide property")),
                    }
                    Ok(())
                })
                .map_err(annotate)?;
        }
        if slide.duplicate.is_some()
            && let Some((key, _)) = props.iter().find(|(key, _)| {
                !["duplicateFrom", "title", "text", "layout"]
                    .iter()
                    .any(|name| key.eq_ignore_ascii_case(name))
            })
        {
            return Err(Error::new(
                Code::UnsupportedProperty,
                "set the slide name, timing, visibility or background after duplicating the slide",
            )
            .with_format(FileFormat::Ppt)
            .with_property_wire(key.as_str()));
        }
        if click.is_some() || delay.is_some() {
            slide.advance = Some(
                edit::SlideAdvance::new(click.unwrap_or(true), delay.is_some(), delay.unwrap_or(0))
                    .map_err(|_| invalid_geometry("invalid slide advance delay"))?,
            );
        }
        Ok(slide)
    }

    pub(super) fn add_error(&self, mut error: Error, props: &Props<'_>) -> Error {
        if self.duplicate.is_some()
            && props.len() > 1
            && error.property_wire().is_none()
            && error.code() == Code::UnsupportedCapability
        {
            error = super::presentation::named_error(error, "duplicateFrom");
        }
        super::text::authored_key(error, props)
    }

    pub(super) fn insert(
        &self,
        edit: &mut edit::Edit,
        position: Position,
    ) -> std::result::Result<(), edit::Error> {
        match self.duplicate {
            Some(source) => edit.duplicate_slide_with(
                source,
                position,
                self.layout,
                self.title.as_deref(),
                self.body.as_deref(),
            ),
            None => edit.insert_slides_with_settings(position, std::iter::once(self.native())),
        }
    }

    fn native(&self) -> (edit::NewSlide<'_>, SlideSettings<'_>) {
        (
            edit::NewSlide {
                layout: self
                    .layout
                    .unwrap_or(if self.title.is_some() || self.body.is_some() {
                        Layout::TitleBody
                    } else {
                        Layout::Blank
                    }),
                name: self.name.as_deref().filter(|name| !name.is_empty()),
                title: self.title.as_deref(),
                body: self.body.as_deref(),
                hidden: self.hidden,
            },
            SlideSettings {
                advance: self.advance,
                transition: self.visual,
                background: self.background.as_deref(),
            },
        )
    }
}

fn transition(value: &str) -> Result<Option<edit::SlideTransitionVisual>> {
    use litchi_ppt::{TransitionDirection as Direction, TransitionSpeed as Speed, TransitionType};
    let refusal = || {
        #[cfg(feature = "pptx")]
        let known = match crate::format::pptx::write::transition::parse(value) {
            Ok(_) => true,
            Err(e) => e.code() == Code::UnsupportedCapability,
        };
        #[cfg(not(feature = "pptx"))]
        let known = crate::format::slide_transition::recognised(value);
        if known {
            Error::new(
                Code::UnsupportedProperty,
                "this transition has no exact binary representation",
            )
        } else {
            invalid_geometry("invalid transition type or modifier")
        }
    };
    let value = value.trim();
    if value.eq_ignore_ascii_case("none") || value.eq_ignore_ascii_case("false") {
        return Ok(None);
    }
    let tokens = crate::format::slide_transition::parse(value).map_err(invalid_geometry)?;
    let name = tokens.kind.to_ascii_lowercase();
    let alias = match name.as_str() {
        "uncover" => "pull",
        "clock" => "wheel",
        "diagonal" => "strips",
        "venetian" => "blinds",
        "bars" => "randomBar",
        "checkerboard" => "checker",
        other => other,
    };
    let (kind, mut direction) = super::transition_effect(alias).map_err(|_| refusal())?;
    let speed = match tokens.speed {
        Some("fast") => Speed::Fast,
        Some("slow") => Speed::Slow,
        _ => Speed::Medium,
    };
    if let Some(number) = tokens.number {
        if name != "wheel" || !tokens.directions.is_empty() {
            return Err(refusal());
        }
        direction = match number {
            1 => Direction::Spokes1,
            2 => Direction::Spokes2,
            3 => Direction::Spokes3,
            4 => Direction::Spokes4,
            8 => Direction::Spokes8,
            _ => return Err(refusal()),
        };
    }
    if tokens.number.is_none() && tokens.directions.is_empty() {
        direction = match kind {
            TransitionType::Wheel if name != "clock" => Direction::Spokes4,
            TransitionType::Blinds => Direction::Horizontal,
            TransitionType::Strips => Direction::RightDown,
            TransitionType::Uncover => Direction::FromRight,
            // PowerPoint saves binary Fade as p:fade with thruBlk set.
            TransitionType::Fade if tokens.through_black => Direction::None,
            _ => direction,
        };
    }
    if name == "split" && !tokens.directions.is_empty() {
        let (mut vertical, mut outward) = (false, false);
        for option in tokens.directions {
            match option.to_ascii_lowercase().as_str() {
                "horizontal" | "h" | "horiz" | "horz" => vertical = false,
                "vertical" | "v" | "vert" => vertical = true,
                "in" => outward = false,
                "out" => outward = true,
                _ => return Err(refusal()),
            }
        }
        direction = match (vertical, outward) {
            (false, false) => Direction::HorizontalIn,
            (false, true) => Direction::HorizontalOut,
            (true, false) => Direction::VerticalIn,
            (true, true) => Direction::VerticalOut,
        };
    } else if let [dir] = tokens.directions.as_slice() {
        direction = match dir.to_ascii_lowercase().as_str() {
            // MS-PPT SlideShowSlideInfoAtom names the direction of travel.
            "left" | "l" => Direction::FromLeft,
            "right" | "r" => Direction::FromRight,
            "up" | "u" => Direction::FromTop,
            "down" | "d" => Direction::FromBottom,
            "lu" | "leftup" | "upleft" => Direction::LeftUp,
            "ru" | "rightup" | "upright" => Direction::RightUp,
            "ld" | "leftdown" | "downleft" => Direction::LeftDown,
            "rd" | "rightdown" | "downright" => Direction::RightDown,
            "horizontal" | "h" | "horiz" | "horz" => Direction::Horizontal,
            "vertical" | "v" | "vert" => Direction::Vertical,
            "in" => Direction::In,
            "out" => Direction::Out,
            _ => return Err(refusal()),
        };
    } else if !tokens.directions.is_empty() {
        return Err(refusal());
    }
    edit::SlideTransitionVisual::new(kind, direction, speed)
        .map(Some)
        .map_err(|_| refusal())
}

/// The slides and the bytes of text that share one binary revision. The
/// text of a full group leaves room for the drawings and the slide list in
/// the native patch.
pub(crate) const GROUP: usize = 256;
pub(crate) const GROUP_TEXT: usize = 32 * 2 * 65_534;

/// What a group appends.
#[derive(Clone, Copy, PartialEq, Eq)]
pub(crate) enum Append {
    Slides,
    /// Shapes, text boxes and connectors, also on different slides.
    Drawings,
}

/// Why a group was not appended.
pub(crate) enum Refused {
    /// This item cannot join: its own insertion tells why.
    Item(usize),
    /// The slides are fine, but not all of them in one revision.
    Group,
}

/// Append one slide per item and return the position of the first.
pub(crate) fn append(
    file: &super::Ppt,
    items: &[crate::BatchItem<'_>],
    limits: &super::SemanticLimits,
) -> std::result::Result<(super::WriteCommit, usize), Refused> {
    let group = |_| Refused::Group;
    file.admit_edit_for_write().map_err(group)?;
    let start = file.slide_count().map_err(group)?;
    let mut slides = Vec::with_capacity(items.len());
    for (i, item) in items.iter().enumerate() {
        slides.push(match &item.props {
            Some(props) => Slide::parse(props, limits).map_err(|_| Refused::Item(i))?,
            None => Slide::default(),
        });
    }
    let mut taken = 0;
    let mut accepted = false;
    let native = super::stage_structural(file, slides.len(), limits, |edit| {
        let slides = slides.iter().inspect(|_| taken += 1).map(Slide::native);
        edit.insert_slides_with_settings(Position::new(start), slides)?;
        accepted = true;
        Ok(())
    });
    match native {
        Ok(native) => super::finish_commit(file, native, limits)
            .map(|commit| (commit, start))
            .map_err(group),
        Err(_) if accepted || taken == 0 => Err(Refused::Group),
        Err(_) => Err(Refused::Item(taken - 1)),
    }
}
