//! The picture fill of a shape or table cell.
use super::{Code, LimitKind, Result, Scalar, SemanticLimits, bound, error};
use litchi_pptx::opened::{FillImage as Image, PictureFill, RelativeRect};

/// A property of a picture fill.
#[derive(Clone, Copy, PartialEq, Eq)]
pub(in crate::format::pptx) enum Part {
    Image,
    FillRect,
    SourceRect,
}

/// Assignments to a picture fill.
#[derive(Clone, Default)]
pub(in crate::format::pptx) struct Assignments(PictureFill);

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
        matches!(self.0.image, Some(Image::Set(_)))
            && self.0.fill_rect.is_none()
            && self.0.source_rect.is_none()
    }

    pub(super) fn has(&self, part: Part) -> bool {
        match part {
            Part::Image => self.0.image.is_some(),
            Part::FillRect => self.0.fill_rect.is_some(),
            Part::SourceRect => self.0.source_rect.is_some(),
        }
    }

    pub(super) fn charge(&self) -> usize {
        match &self.0.image {
            // The SVG also stages the preview, its relationship and the extension.
            Some(Image::Set(bytes))
                if litchi_pptx::ImageFormat::detect_from_bytes(bytes).is_none() =>
            {
                bytes.len().saturating_add(512)
            },
            Some(Image::Set(bytes)) => bytes.len(),
            _ => 0,
        }
    }

    pub(super) const fn value(&self) -> &PictureFill {
        &self.0
    }

    /// A picture that is removed cannot be placed or cropped as well.
    fn check_removal(&self) -> Result<()> {
        if matches!(self.0.image, Some(Image::Remove))
            && [self.0.fill_rect, self.0.source_rect]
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
            self.0.image = Some(if clears {
                Image::Remove
            } else if text.eq_ignore_ascii_case("true") {
                Image::Keep
            } else {
                let maximum = limits.max_staged_bytes();
                bound(LimitKind::StagedBytes, text.len(), maximum)?;
                let bytes = crate::format::pptx::picture::read_source(text, maximum)?;
                if litchi_pptx::ImageFormat::detect_from_bytes(&bytes).is_none()
                    && litchi_ooxml_common::picture::svg_type(&bytes).is_none()
                {
                    return Err(error(
                        Code::InvalidValue,
                        "use a recognized image or well-formed SVG without a DTD",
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
            self.0.fill_rect = Some(rect);
        } else {
            self.0.source_rect = Some(rect);
        }
        self.check_removal()
    }
}
