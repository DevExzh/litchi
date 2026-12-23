//! Paragraph and character assignments shared by named and automatic styles.
use super::{
    Coerced, Kind, ParagraphPropertyUpdate, Result, TextPropertyUpdate, bool_of, color_of,
    length_of, required, spec, text_of, typed, wrong,
};

/// Map each element's property block to the paragraph table.
pub(super) fn slot(kind: Kind, index: usize) -> Option<usize> {
    match (kind, index) {
        (Kind::Paragraph | Kind::Heading, 2..=25) => Some(index),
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
                _ => return Err(wrong(key)),
            };
            *field = Some(bool_of(value, key)?);
        },
    }
    Ok(())
}

pub(super) fn script_slot(kind: Kind, index: usize) -> Option<usize> {
    let base = match kind {
        Kind::Run => 14,
        Kind::Paragraph | Kind::Heading if index < spec::PARAGRAPH_PROPS.len() => 26,
        _ => return None,
    };
    index.checked_sub(base)
}

pub(super) fn script(
    offset: usize,
    supplied: &str,
    value: &super::PropValue<'_>,
    text: &mut TextPropertyUpdate,
) -> Result<()> {
    let property = &spec::RUN_PROPS[14 + offset];
    let key = property.name;
    let value =
        super::coerce(value, property.ty, key).map_err(|e| e.with_property_wire(supplied))?;
    let unsupported = || {
        super::refusal(
            super::Code::UnsupportedProperty,
            "the value cannot be represented by this ODT character property",
        )
        .with_property_wire(supplied)
    };
    let font = |value| {
        let name = required(text_of(value, key)?, key)?;
        if name.trim().is_empty() {
            return Err(wrong(key));
        }
        if name.len() > 256 {
            return Err(unsupported());
        }
        Ok(name)
    };
    if offset == 0 {
        text.font = Some(font(value)?);
        return Ok(());
    }
    let scripts = text.scripts.get_or_insert_with(Box::default);
    match offset {
        1 | 2 => scripts.fonts[offset - 1] = Some(font(value)?),
        3 => scripts.bold = Some(bool_of(value, key)?),
        4 => scripts.italic = Some(bool_of(value, key)?),
        5 => scripts.size = Some(length_of(value, key)?),
        6..=8 => {
            let tag = required(text_of(value, key)?, key)?;
            if !litchi_odt::body::ScriptUpdate::valid_language(&tag) {
                return Err(unsupported());
            }
            scripts.languages[offset - 6] = Some(tag);
        },
        9 => scripts.letter_spacing = Some(length_of(value, key)?),
        _ => return Err(wrong(key)),
    }
    Ok(())
}

/// Compare the entire call against the original style before dropping an edit.
pub(super) fn unchanged(
    node: &super::Node<'_>,
    props: &super::Props<'_>,
    staged: &super::Staged,
) -> Result<bool> {
    if staged.text_properties.is_empty() || staged.operations() != 1 || staged.cell_text {
        return Ok(false);
    }
    let mut source = super::super::props::Props::of(node)?;
    let mut groups = super::super::props::Groups::default();
    let specs = spec::SPEC.elements[node.element_kind() as usize].props;
    for (key, value) in props.iter() {
        let Some((index, spec)) = specs
            .iter()
            .enumerate()
            .find(|(_, spec)| spec.name.eq_ignore_ascii_case(key.as_str()))
        else {
            return Ok(false);
        };
        if spec.name == "font" && super::find_prop(props, "font.latin").is_some() {
            continue;
        }
        let Some(current) = source.get(index, &mut groups) else {
            return Ok(false);
        };
        if !value.with_coerced(spec.ty, |v| {
            use crate::value::{LengthStyle, Scalar};
            Ok(match (v, current.as_scalar()) {
                (Some(Scalar::Length(new)), Scalar::Length(old)) if new.emu() % 127 == 0 => {
                    new.display(LengthStyle::Points) == old.display(LengthStyle::Points)
                },
                (v, old) => v == Some(old),
            })
        })? {
            return Ok(false);
        }
    }
    Ok(!groups
        .text
        .as_ref()
        .is_some_and(|t| t.has_conflicting_attributes(&staged.text_properties)))
}
