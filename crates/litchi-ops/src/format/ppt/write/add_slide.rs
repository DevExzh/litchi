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
        if let Some(source) = self.duplicate {
            return edit.duplicate_slide(source, position);
        }
        let layout = self
            .layout
            .unwrap_or(if self.title.is_some() || self.body.is_some() {
                Layout::TitleBody
            } else {
                Layout::Blank
            });
        edit.insert_slide_with_text(
            position,
            layout,
            self.name.as_deref(),
            self.title.as_deref(),
            self.body.as_deref(),
        )
    }
}

/// Even with two full text atoms per slide, the group leaves room for
/// the drawing and slide directory in the native patch.
pub(crate) const GROUP: usize = 16;

pub(crate) fn append(
    file: &super::Ppt,
    items: &[crate::BatchItem<'_>],
    limits: &super::SemanticLimits,
) -> Option<(super::WriteCommit, usize)> {
    file.admit_edit_for_write().ok()?;
    let start = file.slide_count().ok()?;
    let slides = items
        .iter()
        .map(|item| Slide::parse(item.props.as_ref()?).ok())
        .collect::<Option<Vec<_>>>()?;
    let native = super::stage_structural(file, slides.len(), limits, |edit| {
        for (i, slide) in (start..).zip(slides) {
            slide.insert(edit, Position::new(i))?;
        }
        Ok(())
    })
    .ok()?;
    Some((super::finish_commit(file, native, limits).ok()?, start))
}
