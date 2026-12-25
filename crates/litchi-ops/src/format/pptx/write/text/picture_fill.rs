//! The picture fill of a shape or table cell.
use super::{Code, LimitKind, Result, Scalar, SemanticLimits, bound, error};
use litchi_pptx::opened::{FillImage, PictureFill, RelativeRect};
use std::sync::Arc;

/// A property of a picture fill.
#[derive(Clone, Copy, PartialEq, Eq)]
pub(in crate::format::pptx) enum Part {
    Image,
    FillRect,
    SourceRect,
}

#[derive(Clone)]
enum Image {
    Keep,
    Remove,
    Set(Arc<[u8]>),
}

/// Assignments to a picture fill.
#[derive(Clone, Default)]
pub(in crate::format::pptx) struct Assignments {
    image: Option<Image>,
    fill_rect: Option<Option<RelativeRect>>,
    source_rect: Option<Option<RelativeRect>>,
}

fn rect(text: &str) -> Option<RelativeRect> {
    let mut sides = text.split(',').map(|side| side.trim().parse().ok());
    let rect = [
        sides.next()??,
        sides.next()??,
        sides.next()??,
        sides.next()??,
    ];
    sides.next().is_none().then_some(rect)
}

/// A relative rectangle as `left,top,right,bottom` in thousandths of a
/// percent.
pub(in crate::format::pptx) fn rect_text([l, t, r, b]: RelativeRect) -> String {
    format!("{l},{t},{r},{b}")
}

impl Assignments {
    /// Whether they only fill the target with an image, which any target
    /// takes.
    pub(super) fn is_new(&self) -> bool {
        matches!(self.image, Some(Image::Set(_)))
            && self.fill_rect.is_none()
            && self.source_rect.is_none()
    }

    pub(super) fn has(&self, part: Part) -> bool {
        match part {
            Part::Image => self.image.is_some(),
            Part::FillRect => self.fill_rect.is_some(),
            Part::SourceRect => self.source_rect.is_some(),
        }
    }

    pub(super) fn charge(&self) -> usize {
        match &self.image {
            Some(Image::Set(bytes)) => bytes.len(),
            _ => 0,
        }
    }

    pub(super) fn value(&self) -> PictureFill<'_> {
        let mut fill = PictureFill::default();
        fill.image = self.image.as_ref().map(|image| match image {
            Image::Keep => FillImage::Keep,
            Image::Remove => FillImage::Remove,
            Image::Set(bytes) => FillImage::Set(bytes),
        });
        fill.fill_rect = self.fill_rect;
        fill.source_rect = self.source_rect;
        fill
    }

    /// A picture that is removed cannot be placed or cropped as well.
    fn check_removal(&self) -> Result<()> {
        if matches!(self.image, Some(Image::Remove))
            && [self.fill_rect, self.source_rect]
                .iter()
                .any(|rect| matches!(rect, Some(Some(_))))
        {
            return Err(error(
                Code::UnsupportedProperty,
                "a picture fill cannot be removed and placed at once",
            ));
        }
        Ok(())
    }

    pub(super) fn stage(
        &mut self,
        part: Part,
        value: Option<Scalar<'_>>,
        limits: &SemanticLimits,
    ) -> Result<()> {
        let text = match value {
            Some(Scalar::Text(text)) => text.trim(),
            None => "",
            _ => unreachable!("text coercion"),
        };
        let clears = text.is_empty()
            || ["none", "clear", "false"]
                .iter()
                .any(|word| word.eq_ignore_ascii_case(text));
        if part == Part::Image {
            self.image = Some(if clears {
                Image::Remove
            } else if text.eq_ignore_ascii_case("true") {
                Image::Keep
            } else {
                let maximum = limits.max_staged_bytes();
                bound(LimitKind::StagedBytes, text.len(), maximum)?;
                let bytes = crate::format::pptx::picture::read_source(text, maximum)?;
                if litchi_pptx::ImageFormat::detect_from_bytes(&bytes).is_none() {
                    return Err(error(
                        Code::InvalidValue,
                        "the picture is not in a known image format",
                    ));
                }
                Image::Set(bytes.into())
            });
            return self.check_removal();
        }
        let rect = if clears {
            None
        } else {
            Some(rect(text).ok_or_else(|| {
                error(
                    Code::InvalidValue,
                    "use left,top,right,bottom in thousandths of a percent, such as 10000,0,10000,0",
                )
            })?)
        };
        if part == Part::FillRect {
            self.fill_rect = Some(rect);
        } else {
            self.source_rect = Some(rect);
        }
        self.check_removal()
    }
}
