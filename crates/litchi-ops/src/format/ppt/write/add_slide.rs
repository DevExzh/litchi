//! Resolve the add-only body shorthand before staging the native slide.
use super::{
    Code, Error, FileFormat, Operation, Position, Props, Result, SLIDE_WRITE_TABLE, Scalar,
    SlideSetter, invalid_geometry,
};
use litchi_ppt::package::edit;
use litchi_ppt::writer::spec::SlideLayoutType as Layout;

#[derive(Default)]
pub(super) struct Slide {
    name: Option<String>,
    title: Option<String>,
    body: Option<String>,
    layout: Option<Layout>,
    duplicate: Option<Position>,
    hidden: bool,
}

impl Slide {
    pub(super) fn parse(props: &Props<'_>) -> Result<Self> {
        let mut slide = Self::default();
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
                            if props.len() != 1 {
                                return Err(invalid_geometry(
                                    "use duplicateFrom alone, without a slide name, layout or text",
                                ));
                            }
                            slide.duplicate = Some(Position::new((n - 1) as usize));
                        },
                        (SlideSetter::Hidden, Some(Scalar::Bool(hidden))) => slide.hidden = hidden,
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
        Ok(slide)
    }

    pub(super) fn insert(
        &self,
        edit: &mut edit::Edit,
        position: Position,
    ) -> std::result::Result<(), edit::Error> {
        match self.duplicate {
            Some(source) => edit.duplicate_slide(source, position),
            None => edit.insert_slides(position, std::iter::once(self.native())),
        }
    }

    fn native(&self) -> edit::NewSlide<'_> {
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
        }
    }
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
            Some(props) => Slide::parse(props).map_err(|_| Refused::Item(i))?,
            None => Slide::default(),
        });
    }
    let mut taken = 0;
    let mut accepted = false;
    let native = super::stage_structural(file, slides.len(), limits, |edit| {
        let slides = slides.iter().inspect(|_| taken += 1).map(Slide::native);
        edit.insert_slides(Position::new(start), slides)?;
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
