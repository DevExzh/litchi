//! The authoring text model as the `DrawingML` text-body model, which
//! `litchi-drawingml` writes.

use litchi_drawingml::color;
use litchi_drawingml::text::body::{
    self as dml, Bullet as DmlBullet, BulletColor, BulletFont, BulletSize, Field, Font, Hyperlink,
    RunKind, TextFill,
};
use litchi_drawingml::text::{Alignment, AutoNumber, Strike, TextSize, Underline};
use litchi_opc::constants::relationship_type as rt;

use super::model::{
    Align, Bullet, Color, FieldKind, Link, Numbering, ParaProps, Paragraph, Run, RunProps,
    SchemeSlot, Spacing,
};
use super::writer::PartDraft;

/// A color as a `DrawingML` color choice.
pub(super) fn color(value: Color) -> color::Value {
    match value {
        Color::Rgb(rgb) => color::Value::rgb(color::Rgb::new(rgb.r, rgb.g, rgb.b)),
        Color::Scheme(slot, _) => color::Value::scheme(match slot {
            SchemeSlot::Dark1 => color::Scheme::Text,
            SchemeSlot::Light1 => color::Scheme::Background,
            SchemeSlot::Dark2 => color::Scheme::Text2,
            SchemeSlot::Light2 => color::Scheme::Background2,
            SchemeSlot::Accent(0) => color::Scheme::Accent1,
            SchemeSlot::Accent(1) => color::Scheme::Accent2,
            SchemeSlot::Accent(2) => color::Scheme::Accent3,
            SchemeSlot::Accent(3) => color::Scheme::Accent4,
            SchemeSlot::Accent(4) => color::Scheme::Accent5,
            SchemeSlot::Accent(_) => color::Scheme::Accent6,
            SchemeSlot::Hyperlink => color::Scheme::Hyperlink,
            SchemeSlot::FollowedHyperlink => color::Scheme::FollowedHyperlink,
        }),
    }
}

fn font(typeface: &str) -> Font {
    Font {
        typeface: typeface.to_owned(),
        ..Font::default()
    }
}

fn spacing(value: Spacing) -> dml::Spacing {
    match value {
        Spacing::Percent(percent) => dml::Spacing::Percent(percent.min(13_200_000)),
        Spacing::Points(points) => dml::Spacing::Points(points.min(158_400)),
    }
}

const fn numbering(scheme: Numbering) -> AutoNumber {
    match scheme {
        Numbering::ArabicPeriod => AutoNumber::ArabicPeriod,
        Numbering::ArabicParenRight => AutoNumber::ArabicParenRight,
        Numbering::RomanUpperPeriod => AutoNumber::RomanUpperPeriod,
        Numbering::RomanLowerPeriod => AutoNumber::RomanLowerPeriod,
        Numbering::AlphaUpperPeriod => AutoNumber::AlphaUpperPeriod,
        Numbering::AlphaLowerPeriod => AutoNumber::AlphaLowerPeriod,
        Numbering::AlphaLowerParenRight => AutoNumber::AlphaLowerParenRight,
    }
}

/// Paragraph properties as `DrawingML` paragraph properties.
pub(super) fn paragraph_properties(props: &ParaProps) -> dml::ParagraphProperties {
    let mut properties = dml::ParagraphProperties {
        level: (props.level > 0).then_some(props.level.min(8)),
        alignment: props.align.map(|align| match align {
            Align::Left => Alignment::Left,
            Align::Center => Alignment::Center,
            Align::Right => Alignment::Right,
            Align::Justify => Alignment::Justified,
            Align::Distributed => Alignment::Distributed,
        }),
        margin_left: props
            .margin_left
            .map(|value| i32::try_from(value.clamp(0, 51_206_400)).unwrap_or(0)),
        indent: props
            .indent
            .map(|value| i32::try_from(value.clamp(-51_206_400, 51_206_400)).unwrap_or(0)),
        right_to_left: props.right_to_left,
        line_spacing: props.line_spacing.map(spacing),
        space_before: props.space_before.map(spacing),
        space_after: props.space_after.map(spacing),
        ..dml::ParagraphProperties::default()
    };
    match &props.bullet {
        Bullet::Inherit => {},
        Bullet::None => properties.bullet = Some(DmlBullet::None),
        Bullet::Char {
            character,
            font: bullet_font,
            color: bullet_color,
            ..
        }
        | Bullet::CharPoints {
            character,
            font: bullet_font,
            color: bullet_color,
            ..
        } => {
            properties.bullet_color = bullet_color.map(|value| BulletColor::Color(color(value)));
            properties.bullet_size = match props.bullet {
                Bullet::CharPoints { size, .. } => {
                    TextSize::new(size.clamp(TextSize::MIN, TextSize::MAX))
                        .ok()
                        .map(BulletSize::Points)
                },
                Bullet::Char {
                    size: Some(percent),
                    ..
                } => Some(BulletSize::Percent(percent.clamp(25_000, 400_000))),
                _ => None,
            };
            properties.bullet_font = bullet_font
                .as_deref()
                .map(|typeface| BulletFont::Font(font(typeface)));
            properties.bullet = Some(DmlBullet::Character(character.to_string()));
        },
        Bullet::Number { scheme, start_at } => {
            properties.bullet = Some(DmlBullet::AutoNumber {
                scheme: numbering(*scheme),
                start_at: (*start_at > 1).then_some((*start_at).min(32_767)),
            });
        },
    }
    properties
}

/// Character properties as `DrawingML` run properties; `link` is the
/// hyperlink already related from the host part.
pub(super) fn run_properties(props: &RunProps, link: Option<Hyperlink>) -> dml::RunProperties {
    dml::RunProperties {
        bold: props.bold,
        italic: props.italic,
        underline: props.underline.map(|underline| {
            if underline {
                Underline::Single
            } else {
                Underline::None
            }
        }),
        strike: props
            .strike
            .map(|strike| if strike { Strike::Single } else { Strike::None }),
        size: props
            .size
            .and_then(|size| TextSize::new(size.clamp(100, 400_000)).ok()),
        baseline: props
            .baseline
            .map(|baseline| baseline.clamp(-100_000, 100_000)),
        fill: props.color.map(|value| TextFill::Solid(Some(color(value)))),
        latin: props.latin.as_deref().map(font),
        east_asian: props.east_asian.as_deref().map(font),
        complex_script: props.complex.as_deref().map(font),
        symbol: props.symbol.as_deref().map(font),
        hyperlink: link,
        ..dml::RunProperties::default()
    }
}

/// A click action, relating its target from `part`.
pub(super) fn hyperlink(link: &Link, part: &mut PartDraft) -> Hyperlink {
    let jump = |target: &str| {
        Hyperlink::new(
            Some(String::new()),
            Some(format!("ppaction://hlinkshowjump?jump={target}")),
            None,
        )
    };
    match link {
        Link::Url(url) => Hyperlink::new(Some(part.hyperlink(url)), None, None),
        Link::Slide(index) => Hyperlink::new(
            Some(part.relate(
                rt::SLIDE,
                format!("../slides/slide{}.xml", index + 1),
                false,
            )),
            Some("ppaction://hlinksldjump".to_owned()),
            None,
        ),
        Link::NextSlide => jump("nextslide"),
        Link::PreviousSlide => jump("previousslide"),
        Link::FirstSlide => jump("firstslide"),
        Link::LastSlide => jump("lastslide"),
        Link::EndShow => jump("endshow"),
    }
}

fn run(run: &Run, part: &mut PartDraft) -> dml::Run {
    let link = run.props.link.as_ref().map(|link| hyperlink(link, part));
    let mut properties = run_properties(&run.props, link);
    properties.language = Some("en-US".to_owned());
    let (kind, text) = if run.line_break {
        (RunKind::Break, "\n".to_owned())
    } else {
        let kind = match run.field {
            Some(FieldKind::SlideNumber) => {
                RunKind::Field(Field::new(part.field_id(), Some("slidenum".to_owned())))
            },
            Some(FieldKind::DateTime) => {
                RunKind::Field(Field::new(part.field_id(), Some("datetime1".to_owned())))
            },
            Some(FieldKind::DateTimeFormat(format)) => RunKind::Field(Field::new(
                part.field_id(),
                Some(format!("datetime{format}")),
            )),
            None => RunKind::Text,
        };
        (kind, run.text.clone())
    };
    dml::Run {
        kind,
        text,
        properties,
    }
}

/// A paragraph as a `DrawingML` paragraph.
pub(super) fn paragraph(paragraph: &Paragraph, part: &mut PartDraft) -> dml::Paragraph {
    let mut end = paragraph
        .end_props
        .as_ref()
        .map_or_else(dml::RunProperties::default, |props| {
            run_properties(props, None)
        });
    end.language = Some("en-US".to_owned());
    dml::Paragraph {
        properties: paragraph_properties(&paragraph.props),
        runs: paragraph
            .runs
            .iter()
            .map(|value| run(value, part))
            .collect(),
        end_properties: Some(Box::new(end)),
    }
}
