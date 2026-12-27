//! Resolved DOC run properties in schema order.

use super::super::{Doc, parts, spec};
use crate::format::word::{EMPHASIS, FONT_HINT, SHADING_PATTERNS};
use crate::node::Value;
use crate::value::{Color, Length};
use litchi_doc::body_text::CharacterEffect;
use litchi_doc::parts::chp::{CharacterColor, CharacterScriptHint};
use std::borrow::Cow;

pub(in crate::format::doc) fn run_fill(run: &litchi_doc::Run) -> Option<[u8; 3]> {
    match run.properties().shading?.background_color {
        CharacterColor::Rgb(r, g, b) => Some([r, g, b]),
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
        && !run.vertical_position_specified()
        && p.style_index.is_none()
        && p.highlight.is_none()
        && p.is_vanish.is_none()
        && p.is_hidden.is_none()
        && p.is_double_strikethrough.is_none()
        && p.is_outline.is_none()
        && p.is_shadow.is_none()
        && p.is_emboss.is_none()
        && p.is_imprint.is_none()
        && p.underline_color.is_none()
        && run.emphasis().is_none()
        && run.snap_to_grid().is_none()
        && p.border.is_none()
        && p.script_hint.is_none()
        && p.char_scale.is_none()
        && p.language_id.is_none()
        && p.language_id_fe.is_none()
        && p.language_id_bidi.is_none()
        && p.shading.is_none()
        && p.char_spacing.is_none()
        && p.is_bidi.is_none()
        && p.is_bold_bidi.is_none()
        && p.is_italic_bidi.is_none()
        && p.is_no_proof.is_none()
        && p.font_size_bidi.is_none()
        && p.kerning.is_none()
        && p.position.half_points() == 0
        && p.font_index.is_none()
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
                12 | 24..=26 => shading(p.shading?, index - spec::RUN_SCRIPT),
                i @ 13..=14 => {
                    let slot = [p.font_index, p.font_index_other][i - 13]?;
                    Some(Value::Text(
                        doc.reader().ok()?.font_name(slot).ok()??.into(),
                    ))
                },
                15 => {
                    let i = match p.script_hint? {
                        CharacterScriptHint::Default => 0,
                        CharacterScriptHint::FarEast => 1,
                        CharacterScriptHint::ComplexScript => 2,
                        _ => return None,
                    };
                    Some(Value::Token(FONT_HINT.values()[i]))
                },
                16 => color(p.underline_color?),
                17 => p
                    .char_scale
                    .filter(|n| (1..=600).contains(n))
                    .map(|v| Value::Int(v.into())),
                i @ 18..=20 => {
                    let lid = [p.language_id, p.language_id_fe, p.language_id_bidi][i - 18]?;
                    Some(Value::Text(
                        litchi_core::language::language_tag(lid)?.into(),
                    ))
                },
                21 => Some(Value::Token(
                    EMPHASIS.values().get(usize::from(run.emphasis()?))?,
                )),
                22 => run.snap_to_grid().map(Value::Bool),
                23 => parts::border_value(p.border?.line()?),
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
        22 => (run.vertical_position_specified()
            || !run.properties().vertical_position.is_normal())
        .then(|| parts::vertical(run.properties().vertical_position)),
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

fn color(c: CharacterColor) -> Option<Value<'static>> {
    Some(Value::Color(match c {
        CharacterColor::Automatic => Color::AUTO,
        CharacterColor::Rgb(r, g, b) => Color::rgb(r, g, b),
        _ => return None,
    }))
}

fn shading(
    shade: litchi_doc::parts::chp::CharacterShading,
    index: usize,
) -> Option<Value<'static>> {
    if index == 25 {
        return color(shade.background_color);
    }
    if index == 26 {
        return color(shade.foreground_color);
    }
    let s = shade.shading()?;
    if index == 24 {
        let name = SHADING_PATTERNS.iter().find(|t| t.0 == s.pattern as i64)?.1;
        return Some(Value::Text(name.into()));
    }
    shading_value(s)
}

pub(in crate::format::doc) fn shading_value(
    s: litchi_doc::parts::pap::Shading,
) -> Option<Value<'static>> {
    let name = SHADING_PATTERNS.iter().find(|t| t.0 == s.pattern as i64)?.1;
    if s.pattern as u8 == 0 && s.foreground_color.is_none() {
        return Some(Value::Color(
            s.background_color
                .map_or(Color::AUTO, |(r, g, b)| Color::rgb(r, g, b)),
        ));
    }
    let hex = |c| match c {
        Some((r, g, b)) => format!("{r:02X}{g:02X}{b:02X}"),
        None => "auto".to_owned(),
    };
    Some(Value::Text(
        format!(
            "{name};{};{}",
            hex(s.background_color),
            hex(s.foreground_color)
        )
        .into(),
    ))
}

// The font list and shading string carry their individual channels.
// Skip the aliases before looking up fonts or printing colors.
impl super::Node<'_> {
    /// Which of two exclusive effects, both on, this run of `paragraph`
    /// shows, which one its styles show, and whether they switch both on.
    pub(crate) fn last_effect(
        &self,
        paragraph: Option<&Self>,
        pair: [CharacterEffect; 2],
    ) -> ([Option<CharacterEffect>; 2], bool) {
        let paragraph = paragraph.and_then(|p| p.native_paragraph().ok()?);
        let style = paragraph.and_then(|p| p.properties().style_index);
        match (self.doc.reader(), self.run()) {
            (Ok(doc), Some(run)) => doc.last_run_effect(run, style.or(Some(0)), pair),
            _ => ([None; 2], false),
        }
    }

    pub(crate) fn dump_run(
        &self,
        dropped: &mut Vec<&'static str>,
        effect: &mut Option<&'static str>,
    ) -> crate::node::Format<'_> {
        use super::{Format, NodeProps, Source};
        let Some(run) = self.run() else {
            return Format::empty();
        };
        let p = run.properties();
        let mut props = run_props(run);
        if let Some(b) = p.border {
            let line = b.line();
            if line.is_none_or(|line| {
                super::super::edit::decoration::border_issue(
                    litchi_doc::body_text::ParagraphValue::Border(0, line),
                )
                .is_some()
            }) {
                dropped.push("bdr");
                props = &props[..spec::RUN_SCRIPT + 23];
            } else if b.has_shadow || b.has_frame {
                effect.get_or_insert("bdr");
            }
        }
        if let Some(s) = p.shading
            && s.shading()
                .is_none_or(|shade| !SHADING_PATTERNS.iter().any(|t| t.0 == shade.pattern as i64))
        {
            dropped.push("shading");
        }
        Format::new(
            props,
            Source::Doc(NodeProps::Run {
                run,
                doc: self.doc,
                replay: true,
            }),
        )
    }
}

pub(super) fn uniform<'a>(
    paragraphs: &'a [litchi_doc::Paragraph],
    doc: &'a Doc,
    index: usize,
) -> Option<Value<'a>> {
    let slot = [1, 2, 3, 4, 5, 6, 7, 13][index];
    let mut runs = paragraphs
        .iter()
        .flat_map(|p| p.iter_runs())
        .filter(|r| r.text().ok() != Some("\u{2}"));
    let first = value(runs.next()?, doc, slot)?;
    runs.all(|r| value(r, doc, slot).as_ref() == Some(&first))
        .then_some(first)
}
