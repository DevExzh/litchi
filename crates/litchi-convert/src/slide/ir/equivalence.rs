//! Resolve the printed canvas and compare the serialized PowerPoint frames.
//! The presentation reader reports unsupported markup separately.
use super::{Error, FileFormat, Recorder, Result, pptx, pptx_open_options};
use crate::Category;
use crate::shared::odf::equivalence::{Check, require};
use crate::slide::model::*;

pub(super) fn check(input: &[u8], output: &[u8], rec: &mut Recorder<'_>) -> Result<Check<()>> {
    let source = crate::slide::odp::read(input, FileFormat::Pptx, rec)?;
    let error = |e| Error::read(FileFormat::Pptx, e);
    let package =
        litchi_pptx::Package::from_bytes_with_options(output, pptx_open_options(rec.options())?)
            .map_err(error)?;
    let actual = pptx::read(&package, FileFormat::Odp, rec)?;
    let slides = package
        .presentation()
        .and_then(|p| p.slides())
        .map_err(error)?;
    if source.slide_names.len() != slides.len() {
        return Ok(Err(Category::SlideShows));
    }
    for ((index, name), slide) in source.slide_names.iter().zip(&slides) {
        if slide.name().map_err(error)? != *name || *index >= actual.slides.len() {
            return Ok(Err(Category::SlideShows));
        }
    }
    Ok(compare(source.deck, actual))
}

fn compare(mut a: Deck, b: Deck) -> Check<()> {
    require(
        (a.width, a.height) == (b.width, b.height) && a.width > 0 && a.height > 0,
        Category::SlideSize,
    )?;
    require(
        a.slides.len() == b.slides.len()
            && !a.slides.is_empty()
            && a.custom_shows == b.custom_shows
            && a.first_slide_number.max(1) == b.first_slide_number.max(1),
        Category::SlideShows,
    )?;
    require(
        a.images.len() == b.images.len()
            && a.images
                .iter()
                .zip(&b.images)
                .all(|(x, y)| x.kind == y.kind && x.bytes == y.bytes),
        Category::Images,
    )?;
    require(
        a.handout_master.is_none() && b.handout_master.is_none(),
        Category::Handouts,
    )?;
    require(
        a.masters.len() == 1 && b.masters.len() == 1,
        Category::MastersLayouts,
    )?;
    for master in [&a.masters[0], &b.masters[0]] {
        // Blank layouts have no visible master content. Theme fonts and
        // default paragraph levels are inert without text or placeholders.
        require(
            master.shapes.is_empty()
                && master.header_footer.is_none()
                && master.layouts.iter().all(|l| {
                    l.shapes.is_empty() && l.background.is_none() && !l.hide_master_shapes
                }),
            Category::MastersLayouts,
        )?;
    }
    for (x, y) in a.slides.iter_mut().zip(b.slides) {
        require(
            x.master == 0
                && y.master == 0
                && x.hide_master_shapes == y.hide_master_shapes
                && x.layout.is_none_or(|i| i < a.masters[0].layouts.len())
                && y.layout.is_none_or(|i| i < b.masters[0].layouts.len()),
            Category::MastersLayouts,
        )?;
        require(x.hidden == y.hidden, Category::SlideShows)?;
        // A fully opaque, explicit paint hides any master background.
        require(
            matches!(
                x.background,
                Some(Fill::Solid {
                    color: Color::Rgb(_),
                    alpha: 100000
                })
            ) && x.background == y.background,
            Category::Backgrounds,
        )?;
        require(x.transition == y.transition, Category::Transitions)?;
        require(
            x.timing.is_none() && y.timing.is_none(),
            Category::Animations,
        )?;
        require(x.comments == y.comments, Category::Comments)?;
        require(x.notes == y.notes, Category::SpeakerNotes)?;
        if x.notes.is_some() {
            require(
                a.notes_size.is_some()
                    && a.notes_size == b.notes_size
                    && a.notes_master.is_none()
                    && b.notes_master.is_none(),
                Category::SpeakerNotes,
            )?;
        }
        require(x.shapes.len() == y.shapes.len(), Category::Shapes)?;
        for (left, right) in x.shapes.iter_mut().zip(y.shapes) {
            frame(left, &right)?;
        }
    }
    Ok(())
}

fn frame(a: &mut Shape, b: &Shape) -> Check<()> {
    require(a.xfrm.is_some() && a.xfrm == b.xfrm, Category::Shapes)?;
    require(
        a.placeholder.is_none() && b.placeholder.is_none(),
        Category::Placeholders,
    )?;
    // Direct text is not yet admitted: equal runs do not establish the
    // same baseline on import. Compare every run and body property too.
    require(
        a.text == b.text && a.text.is_none(),
        Category::ParagraphFormatting,
    )?;
    match a.kind {
        ShapeKind::Shape { text_box: false } => {
            require(
                a.geometry.is_some()
                    && !matches!(a.fill, Fill::Inherit)
                    && !matches!(a.line, Line::Inherit | Line::Solid { width: None, .. }),
                Category::Shapes,
            )?;
        },
        ShapeKind::Picture { .. } => {
            // Pictures without a clip path occupy their entire rectangle.
            if a.geometry.is_none() {
                a.geometry = Some(Geometry::Preset {
                    preset: Preset::Rect,
                    adjust: Vec::new(),
                })
            }
        },
        _ => return Err(Category::Shapes),
    }
    if a.name.is_none() && b.name.as_deref() == Some(&format!("Shape {}", a.id)) {
        a.name.clone_from(&b.name);
    }
    require(a == b, Category::Shapes)
}

#[cfg(test)]
mod tests {
    use super::*;
    #[test]
    fn a_changed_frame_or_unresolved_paint_fails_readback() {
        let mut a = Shape::new(2, ShapeKind::Shape { text_box: false });
        a.geometry = Some(Geometry::Preset {
            preset: Preset::Rect,
            adjust: vec![],
        });
        a.xfrm = Some(Xfrm {
            cx: 12700,
            cy: 12700,
            ..Default::default()
        });
        a.line = Line::None;
        a.fill = Fill::None;
        let mut b = a.clone();
        frame(&mut a, &b).unwrap();
        b.xfrm.as_mut().unwrap().cy += 1;
        assert_eq!(frame(&mut a, &b), Err(Category::Shapes));
        a.fill = Fill::Inherit;
        assert_eq!(frame(&mut a.clone(), &a), Err(Category::Shapes));
    }
}
