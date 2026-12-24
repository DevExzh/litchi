//! Paragraph and character assignments shared by named and automatic styles.
use super::{
    Coerced, Kind, ParagraphPropertyUpdate, Result, TextPropertyUpdate, bool_of, color_of,
    length_of, required, spec, text_of, typed, wrong,
};

/// Map each element's property block to the paragraph table.
pub(super) fn slot(kind: Kind, index: usize) -> Option<usize> {
    match (kind, index) {
        (Kind::Paragraph | Kind::Heading, 2..=26 | 28..=39) => Some(index),
        (Kind::Paragraph | Kind::Heading, 40..=41) => Some(11),
        (Kind::Run, 2..=13) => Some(index + 10),
        (Kind::Cell, 20) => Some(2),
        (Kind::Cell, 21..=28) => Some(index - 9),
        _ => None,
    }
}

#[inline(never)]
pub(super) fn set(
    slot: usize,
    value: Option<Coerced>,
    text: &mut TextPropertyUpdate,
    paragraph: &mut ParagraphPropertyUpdate,
) -> Result<()> {
    let key = spec::PARAGRAPH_PROPS[slot].name;
    match slot {
        2 => paragraph.align = Some(typed(&required(text_of(value, key)?, key)?, key)?),
        3..=7 | 16 => {
            let field = match slot {
                3 => &mut paragraph.space_before,
                4 => &mut paragraph.space_after,
                5 => &mut paragraph.indent,
                6 => &mut paragraph.right_indent,
                7 => &mut paragraph.first_line_indent,
                _ => &mut text.size,
            };
            *field = Some(length_of(value, key)?);
        },
        8 => paragraph.line_height = Some(typed(&required(text_of(value, key)?, key)?, key)?),
        11 => paragraph.shading = Some(color_of(value, key)?.into()),
        28..=39 => super::edges::set(paragraph, slot, key, value)?,
        17 => text.color = Some(color_of(value, key)?),
        18 => text.font = Some(required(text_of(value, key)?, key)?),
        19 => text.highlight = Some(color_of(value, key)?.into()),
        _ => {
            let field = match slot {
                9 => &mut paragraph.keep_next,
                10 => &mut paragraph.page_break_before,
                12 => &mut text.bold,
                13 => &mut text.italic,
                14 => &mut text.underline,
                15 => &mut text.strike,
                20 => &mut text.superscript,
                21 => &mut text.subscript,
                22 => &mut text.caps,
                23 => &mut text.small_caps,
                24 => &mut paragraph.keep_lines,
                25 => &mut paragraph.widow_control,
                26 => &mut paragraph.contextual_spacing,
                _ => return Err(wrong(key)),
            };
            *field = Some(bool_of(value, key)?);
        },
    }
    Ok(())
}
