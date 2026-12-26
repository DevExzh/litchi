//! Select the paragraph properties needed for reads and replay.

use super::{Format, Node, NodeProps, Result, Source, spec};
use litchi_doc::parts::pap::{BorderStyle, ParagraphProperties};

type DumpWarnings<'a> = (&'a mut Vec<&'static str>, &'a mut Option<&'static str>);

const EDGES: usize = 53;
const TABS: usize = 63;

fn visible(p: &ParagraphProperties) -> usize {
    if p.space_before_lines.is_some()
        || p.space_after_lines.is_some()
        || p.indent_first_line_chars.is_some()
        || p.indent_left_chars.is_some()
        || p.indent_right_chars.is_some()
        || p.font_align.is_some()
        || p.text_box_tight_wrap.is_some()
    {
        return 75;
    }
    let b = &p.borders;
    if p.shading.is_none()
        && p.tab_stops.is_empty()
        && p.use_page_setup_settings.is_none()
        && p.adjust_right_indent.is_none()
        && b.top.is_none()
        && b.left.is_none()
        && b.bottom.is_none()
        && b.right.is_none()
        && b.between.is_none()
        && b.bar.is_none()
    {
        EDGES - 1 // The fill alias is absent as well.
    } else {
        66
    }
}

impl Node<'_> {
    pub(crate) fn list_binding(
        &self,
    ) -> Result<Option<litchi_doc::parts::numbering::ParagraphListBinding<'_>>> {
        Ok(self
            .native_paragraph()?
            .and_then(|p| self.doc.parsed().paragraph_list_binding(p)))
    }

    pub(super) fn paragraph_format(&self, dump: Option<DumpWarnings<'_>>) -> Result<Format<'_>> {
        let Some(paragraph) = self.native_paragraph()? else {
            return Ok(Format::empty());
        };
        let p = paragraph.properties();
        let len = visible(p);
        let reading = dump.is_none();
        let mut dump = dump;
        if p.line_spacing == Some(0)
            && let Some((dropped, _)) = dump.as_mut()
        {
            dropped.push("lineSpacing");
        }
        let mut omit = if len < EDGES {
            // The same mask that omits duplicate names on replay also
            // skips all eight empty border and colour getters on reads.
            Some(0)
        } else if let Some((dropped, effect)) = dump {
            let mut mask = 0u8;
            let b = &p.borders;
            for (i, line) in [b.top, b.left, b.bottom, b.right, b.between, b.bar]
                .into_iter()
                .enumerate()
            {
                let Some(line) = line else {
                    continue;
                };
                let key = spec::PARAGRAPH_PROPS[EDGES + i].name;
                if !(2..=96).contains(&line.width)
                    || matches!(line.style, BorderStyle::Inset | BorderStyle::Outset)
                {
                    mask |= 1 << i;
                    dropped.push(key);
                } else if line.shadow || line.frame {
                    effect.get_or_insert(key);
                }
            }
            if p.tab_stops.len() > 64 {
                mask |= OMIT_TABS;
                dropped.push(spec::PARAGRAPH_PROPS[TABS].name);
            }
            Some(mask)
        } else {
            None
        };
        if !reading {
            *omit.get_or_insert(0) |= DUMP;
        }
        let source = NodeProps::Paragraph {
            body: self.paragraph_position().is_some(),
            pending: 0,
            mark: None,
            paragraph,
            doc: self.doc,
            flags: None,
            omit,
        };
        let len = if reading && len < 67 && p.list_format_override.is_some() {
            67
        } else {
            len
        };
        Ok(Format::new(&spec::PARAGRAPH_PROPS[..len], Source::Doc(source)).without(&["text"]))
    }

    pub(crate) fn dump_paragraph(
        &self,
        dropped: &mut Vec<&'static str>,
        effect: &mut Option<&'static str>,
    ) -> Result<Format<'_>> {
        self.paragraph_format(Some((dropped, effect)))
    }
}

const DUMP: u8 = 1 << 7;

// Character and line units supersede the twip fallbacks. Separate ASCII
// and high ANSI font slots already cover the Latin alias on replay.
pub(super) fn alternate(p: &ParagraphProperties, index: usize, mask: Option<u8>) -> bool {
    if mask.unwrap_or_default() & DUMP == 0 {
        return false;
    }
    match index {
        2 => p.space_before_lines.is_some(),
        3 => p.space_after_lines.is_some(),
        4 => p.indent_left_chars.is_some(),
        5 => p.indent_right_chars.is_some(),
        6 => p.indent_first_line_chars.is_some(),
        23 => p.line_spacing == Some(0),
        97 => true,
        _ => false,
    }
}

const OMIT_TABS: u8 = 1 << 6;

// Replay only the pbdr spelling and separate shading channels. The numeric
// pattern also covers binary values without a WordprocessingML name.
pub(super) fn skip(index: usize, mask: u8) -> bool {
    match index {
        25..=32 | 52 | 59..=60 => true,
        53..=58 => mask & (1 << (index - EDGES)) != 0,
        TABS => mask & OMIT_TABS != 0,
        _ => false,
    }
}

impl<'a> NodeProps<'a> {
    // A condition on a paragraph key needs only the PAPX. Look up the
    // terminating CHPX on a direct mark query or after ordinary iteration.
    pub(crate) fn mark_value(&mut self, index: usize) -> Option<crate::node::Value<'a>> {
        if !(75..spec::PARAGRAPH_PROPS.len()).contains(&index) {
            return None;
        }
        let Self::Paragraph {
            body: true,
            mark: stored,
            doc,
            paragraph,
            omit,
            ..
        } = self
        else {
            return None;
        };
        if stored.is_none() {
            *stored = doc.parsed().paragraph_mark(paragraph);
        }
        if index == 97 && omit.unwrap_or_default() & DUMP != 0 {
            return None;
        }
        mark(doc, paragraph, (*stored)?, index - 75)
    }

    pub(crate) fn next_mark(
        &mut self,
        next: &mut usize,
    ) -> Option<(&'static crate::node::spec::PropSpec, crate::node::Value<'a>)> {
        let Self::Paragraph {
            body: true,
            mark: stored,
            doc,
            paragraph,
            pending,
            omit,
            ..
        } = self
        else {
            return None;
        };
        if *next <= 75 {
            *next = spec::PARAGRAPH_PROPS.len();
            *stored = doc.parsed().paragraph_mark(paragraph);
            let p = (*stored)?;
            // Skip absent fields without visiting the registry or resolving
            // fonts and toggles. Most marks have only a size or emphasis.
            let fields = [
                p.is_bold.is_some(),
                p.is_italic.is_some(),
                p.is_strikethrough.is_some(),
                p.font_size.is_some(),
                p.color.is_some(),
                p.underline != litchi_doc::parts::chp::UnderlineStyle::None,
                p.highlight.is_some(),
                p.is_bidi.is_some(),
                p.kerning.is_some(),
                p.is_bold_bidi.is_some(),
                p.is_italic_bidi.is_some(),
                p.font_size_bidi.is_some(),
                p.char_spacing.is_some(),
                p.font_index.is_some(),
                p.font_index_other.is_some(),
                p.font_index_fe.is_some(),
                p.font_index_bidi.is_some(),
                p.language_id.is_some(),
                p.language_id_fe.is_some(),
                p.language_id_bidi.is_some(),
                p.style_index.is_some(),
                p.script_hint.is_some(),
                p.font_index.is_some() && omit.unwrap_or_default() & DUMP == 0,
            ];
            *pending = fields
                .into_iter()
                .rev()
                .fold(0, |mask, v| mask << 1 | u32::from(v));
        }
        while *pending != 0 {
            let i = pending.trailing_zeros() as usize;
            *pending &= *pending - 1;
            if let Some(value) = mark(doc, paragraph, (*stored)?, i) {
                return Some((&spec::PARAGRAPH_PROPS[75 + i], value));
            }
        }
        None
    }
}

fn mark<'a>(
    doc: &'a super::Doc,
    paragraph: &litchi_doc::Paragraph,
    p: &litchi_doc::parts::chp::CharacterProperties,
    index: usize,
) -> Option<crate::node::Value<'a>> {
    use crate::{
        node::Value,
        value::{Color, Length},
    };
    let size = |n: u16| {
        (2..=3276)
            .contains(&n)
            .then(|| Value::Length(Length::from_half_points(n.into())))
    };
    let toggle = |get: fn(&litchi_doc::parts::chp::CharacterProperties) -> Option<bool>| {
        let direct = get(p)?;
        let effective = doc.parsed().paragraph_mark_toggles(paragraph);
        Some(Value::Bool(
            effective.as_ref().and_then(get).unwrap_or(direct),
        ))
    };
    Some(match index {
        0 => return toggle(|p| p.is_bold),
        1 => return toggle(|p| p.is_italic),
        2 => return toggle(|p| p.is_strikethrough),
        3 => return size(p.font_size?),
        4 => {
            let (r, g, b) = p.color?;
            Value::Color(Color::rgb(r, g, b))
        },
        5 if p.underline != litchi_doc::parts::chp::UnderlineStyle::None => {
            Value::Token(spec::underline_name(p.underline))
        },
        6 => Value::Token(super::super::parts::highlight(p.highlight?)),
        7 => return toggle(|p| p.is_bidi),
        8 => Value::Int(p.kerning.filter(|v| *v <= 3276)?.into()),
        9 => return toggle(|p| p.is_bold_bidi),
        10 => return toggle(|p| p.is_italic_bidi),
        11 => return size(p.font_size_bidi?),
        12 => Value::Length(Length::from_twips(p.char_spacing?.into())),
        13..=16 => Value::Text(
            doc.parsed()
                .font_name(
                    [
                        p.font_index,
                        p.font_index_other,
                        p.font_index_fe,
                        p.font_index_bidi,
                    ][index - 13]?,
                )
                .ok()??
                .into(),
        ),
        17..=19 => Value::Text(
            litchi_core::language::language_tag(
                [p.language_id, p.language_id_fe, p.language_id_bidi][index - 17]?,
            )?
            .into(),
        ),
        20 => Value::Text(doc.style_id(p.style_index?)?.into()),
        21 => {
            use litchi_doc::parts::chp::CharacterScriptHint as Hint;
            Value::Token(
                crate::format::word::FONT_HINT.values()[match p.script_hint? {
                    Hint::Default => 0,
                    Hint::FarEast => 1,
                    Hint::ComplexScript => 2,
                    _ => return None,
                }],
            )
        },
        22 if p.font_index == p.font_index_other => {
            Value::Text(doc.parsed().font_name(p.font_index?).ok()??.into())
        },
        _ => return None,
    })
}
