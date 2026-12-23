//! Resolved DOC run properties in schema order.

use super::super::{Doc, parts, spec};
use crate::node::Value;
use crate::value::{Color, Length};
use std::borrow::Cow;

pub(in crate::format::doc) fn run_fill(run: &litchi_doc::Run) -> Option<[u8; 3]> {
    use litchi_doc::parts::chp::{CharacterColor, CharacterShadingPattern};
    let shade = run.properties().shading?;
    match (shade.pattern, shade.background_color) {
        (CharacterShadingPattern::Clear, CharacterColor::Rgb(r, g, b)) => Some([r, g, b]),
        _ => None,
    }
}

/// Most runs carry only font, size, emphasis, color and underline. Stop
/// iteration there when the remaining optional CHPX properties are absent.
/// Indexed lookups past the slice also return None.
pub(super) fn run_props(run: &litchi_doc::Run) -> &'static [crate::node::spec::PropSpec] {
    let p = run.properties();
    if p.is_strikethrough.is_none()
        && p.is_all_caps.is_none()
        && p.is_small_caps.is_none()
        && p.vertical_position.is_normal()
        && p.style_index.is_none()
        && p.highlight.is_none()
        && p.is_vanish.is_none()
        && p.is_hidden.is_none()
        && p.is_double_strikethrough.is_none()
        && p.is_outline.is_none()
        && p.is_shadow.is_none()
        && p.is_emboss.is_none()
        && p.is_imprint.is_none()
        && p.shading.is_none()
        && p.char_spacing.is_none()
        && p.is_bidi.is_none()
        && p.is_bold_bidi.is_none()
        && p.is_italic_bidi.is_none()
        && p.is_no_proof.is_none()
        && p.font_size_bidi.is_none()
        && p.kerning.is_none()
        && p.position.half_points() == 0
        && p.font_index_other.is_none()
        && p.font_index_fe.is_none()
        && p.font_index_bidi.is_none()
    {
        &spec::RUN_PROPS[..7]
    } else {
        spec::RUN_PROPS
    }
}

pub(super) fn value<'a>(run: &'a litchi_doc::Run, doc: &'a Doc, index: usize) -> Option<Value<'a>> {
    match index {
        spec::RUN_SCRIPT.. => {
            use litchi_doc::body_text::ScriptFont;
            let p = run.properties();
            match index - spec::RUN_SCRIPT {
                0 => p.is_bidi.map(Value::Bool),
                1 => p.is_bold_bidi.map(Value::Bool),
                2 => p.is_italic_bidi.map(Value::Bool),
                3 => p.is_no_proof.map(Value::Bool),
                4 => p
                    .font_size_bidi
                    .filter(|n| (2..=3276).contains(n))
                    .map(|n| Value::Length(Length::from_half_points(i32::from(n)))),
                5 => p
                    .kerning
                    .filter(|&n| n <= 3276)
                    .map(|n| Value::Int(i64::from(n))),
                6 => (p.position.half_points() != 0).then(|| {
                    Value::Length(Length::from_half_points(i32::from(
                        p.position.half_points(),
                    )))
                }),
                i @ 7..=9 => {
                    let slot = [
                        ScriptFont::Latin,
                        ScriptFont::EastAsian,
                        ScriptFont::Complex,
                    ][i - 7];
                    let name = doc.reader().ok()?.font_name(slot.index(p)?).ok()??;
                    Some(Value::Text(Cow::Borrowed(name)))
                },
                11 => run_fill(run).map(|[r, g, b]| Value::Color(Color::rgb(r, g, b))),
                10 => p
                    .is_bidi
                    .map(|rtl| Value::Token(if rtl { "rtl" } else { "ltr" })),
                _ => None,
            }
        },
        1 => run.font_index().and_then(|ftc| {
            doc.reader()
                .ok()?
                .font_name(ftc)
                .ok()
                .flatten()
                .map(|name| Value::Text(Cow::Borrowed(name)))
        }),
        2 => run
            .font_size()
            .map(|size| Value::Length(Length::from_half_points(i32::from(size)))),
        3 => run.bold().map(Value::Bool),
        4 => run.italic().map(Value::Bool),
        5 => run
            .color()
            .map(|(red, green, blue)| Value::Color(Color::rgb(red, green, blue))),
        6 => run
            .underline()
            .map(|_| Value::Token(spec::underline_name(run.underline_style()))),
        7 => run.strikethrough().map(Value::Bool),
        8 => run.all_caps().map(Value::Bool),
        9 => run.small_caps().map(Value::Bool),
        10 => run.is_superscript().then_some(Value::Bool(true)),
        11 => run.is_subscript().then_some(Value::Bool(true)),
        12 => parts::run_style(doc, run),
        13 => run
            .properties()
            .highlight
            .map(|c| Value::Token(parts::highlight(c))),
        14 | 15 => run
            .properties()
            .is_vanish
            .or(run.properties().is_hidden)
            .map(Value::Bool),
        16 => run.properties().is_double_strikethrough.map(Value::Bool),
        17 => run.properties().is_outline.map(Value::Bool),
        18 => run.properties().is_shadow.map(Value::Bool),
        19 => run.properties().is_emboss.map(Value::Bool),
        20 => run.properties().is_imprint.map(Value::Bool),
        21 => run
            .properties()
            .char_spacing
            .map(|twips| Value::Length(Length::from_twips(i32::from(twips)))),
        _ => None,
    }
}
