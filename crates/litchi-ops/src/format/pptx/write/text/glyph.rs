//! The fill, the outline and the raised or lowered position of glyphs.
use super::{Code, Result, Scalar, error};
use crate::format::chart::formatting::color;
use crate::format::paint::{alpha, pt};
use crate::format::pptx::text::drawing_color;
use crate::value::{Color, ColorContext, Length, LengthContext};
use litchi_drawingml::chart::edit::formatting::Color as LineBase;
use litchi_pptx::opened::{GlyphFill, GlyphOutline, LinearGradient};

/// A part of `textOutline` an assignment names.
#[derive(Clone, Copy, PartialEq, Eq)]
pub(in crate::format::pptx) enum Part {
    /// `WIDTH:COLOR`, or one of them.
    Whole,
    Color,
    Width,
}

type LineColor = (LineBase, Option<u32>);

/// Assignments to the fill and outline of glyphs.
#[derive(Clone, Default)]
pub(in crate::format::pptx) struct Glyph {
    /// Outer `None`: not assigned. Inner `None`: no fill.
    fill: Option<Option<LinearGradient>>,
    parts: u8,
    /// `textOutline=none` removes the whole line.
    removed: bool,
    width: Option<Option<u32>>,
    color: Option<Option<LineColor>>,
}

fn cleared(text: &str) -> bool {
    text.is_empty() || text.eq_ignore_ascii_case("none") || text.eq_ignore_ascii_case("false")
}

fn width(text: &str) -> Option<u32> {
    let width = Length::parse_in(text, LengthContext::LineWidth).ok()?.emu();
    u32::try_from(width).ok().filter(|w| *w <= 20_116_800)
}

fn line_color(text: &str) -> Result<LineColor> {
    if let Some(value) = color(text) {
        return Ok((value, None));
    }
    let Ok(parsed) = Color::parse(text, ColorContext::Drawing) else {
        return Err(error(
            Code::InvalidValue,
            "use WIDTH:COLOR such as 0.5pt:FF0000, a width, a color or none",
        ));
    };
    let opacity = alpha(text);
    if parsed.transforms().is_empty()
        && opacity != 255
        && let crate::value::Base::Rgb(rgb) = parsed.base()
    {
        let rgb = litchi_drawingml::color::Rgb::new(rgb.red(), rgb.green(), rgb.blue());
        return Ok((LineBase::Rgb(rgb), Some(u32::from(opacity) * 100_000 / 255)));
    }
    Err(error(
        Code::UnsupportedProperty,
        "a text outline takes an RGB or theme color without transforms",
    ))
}

impl Glyph {
    pub(super) fn has_fill(&self) -> bool {
        self.fill.is_some()
    }

    pub(super) fn has(&self, part: Part) -> bool {
        self.parts & (1 << part as u8) != 0
    }

    /// The bytes the assignments keep.
    pub(super) fn charge(&self) -> usize {
        let stops = |g: &LinearGradient| size_of_val(&*g.0).saturating_add(size_of_val(&*g.1));
        self.fill.as_ref().and_then(Option::as_ref).map_or(0, stops)
    }

    pub(super) fn fill(&self) -> Option<GlyphFill<'_>> {
        Some(match self.fill.as_ref()? {
            None => GlyphFill::None,
            Some(gradient) => GlyphFill::Linear(gradient),
        })
    }

    pub(super) fn outline(&self) -> Option<Option<GlyphOutline>> {
        if self.parts == 0 {
            return None;
        }
        if self.removed {
            return Some(None);
        }
        let whole = self.has(Part::Whole);
        let mut outline = GlyphOutline::default();
        // The whole outline drops the part its text leaves out.
        let named = self.width.is_some() || self.color.is_some();
        outline.width = self.width.or((whole && named).then_some(None));
        outline.color = self.color.or((whole && named).then_some(None));
        Some(Some(outline))
    }

    /// Assign `textFill`, a gradient or no fill. A color is the text color,
    /// which `false` leaves to the caller.
    pub(super) fn stage_fill(&mut self, text: &str) -> Result<bool> {
        let text = text.trim();
        if text.eq_ignore_ascii_case("none") {
            self.fill = Some(None);
            return Ok(true);
        }
        if !super::super::paint::is_gradient(text) {
            return Ok(false);
        }
        let gradient = crate::format::paint::gradient(text).ok_or_else(|| {
            error(
                Code::UnsupportedProperty,
                "a text gradient is linear with opaque colors",
            )
        })?;
        self.fill = Some(Some(gradient));
        Ok(true)
    }

    pub(super) fn stage_outline(&mut self, part: Part, value: Option<Scalar<'_>>) -> Result<()> {
        let text = match value {
            Some(Scalar::Text(text)) => text.trim(),
            None => "",
            _ => unreachable!("text coercion"),
        };
        let conflict = || {
            // Each value is good on its own, so warning mode can go on
            // without this one.
            error(
                Code::UnsupportedProperty,
                "the assignments to the text outline contradict each other",
            )
        };
        let given = |found: Option<u32>| {
            found.ok_or_else(|| error(Code::InvalidValue, "use a line width such as 0.5pt"))
        };
        let (mut new_width, mut new_color) = (None, None);
        match part {
            Part::Width if cleared(text) => new_width = Some(None),
            Part::Width => new_width = Some(Some(given(width(text))?)),
            Part::Color if cleared(text) => new_color = Some(None),
            Part::Color => new_color = Some(Some(line_color(text)?)),
            Part::Whole if cleared(text) => {
                if self.parts != 0 {
                    return Err(conflict());
                }
                self.removed = true;
            },
            Part::Whole if text.eq_ignore_ascii_case("true") => {},
            Part::Whole => {
                if let Some((w, c)) = text.split_once(':') {
                    new_width = Some(Some(given(width(w))?));
                    new_color = Some(if c.trim().eq_ignore_ascii_case("none") {
                        None
                    } else {
                        Some(line_color(c.trim())?)
                    });
                } else if let Some(w) = width(text) {
                    new_width = Some(Some(w));
                } else {
                    new_color = Some(Some(line_color(text)?));
                }
            },
        }
        let clash = self.removed && self.parts != 0
            || matches!((self.width, new_width), (Some(a), Some(b)) if a != b)
            || matches!((self.color, new_color), (Some(a), Some(b)) if a != b);
        if clash {
            return Err(conflict());
        }
        self.width = self.width.or(new_width);
        self.color = self.color.or(new_color);
        self.parts |= 1 << part as u8;
        Ok(())
    }
}

/// What a run reports for its outline.
pub(in crate::format::pptx) fn outline_text(
    outline: &litchi_drawingml::text::body::GlyphOutline,
    part: Part,
) -> Option<String> {
    let width = outline.width.map(|w| format!("{}pt", pt(w)));
    let color = outline.color.as_ref().and_then(drawing_color);
    let color = color.map(|c| c.to_string());
    match part {
        Part::Width => width,
        Part::Color => color,
        Part::Whole if outline.hidden => None,
        Part::Whole => Some(match (width, color) {
            (Some(width), Some(color)) => format!("{width}:{color}"),
            (Some(one), None) | (None, Some(one)) => one,
            (None, None) => "true".to_owned(),
        }),
    }
}
