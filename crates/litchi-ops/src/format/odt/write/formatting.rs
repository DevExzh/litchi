//! Paragraph and character assignments shared by named and automatic styles.
use super::{
    Coerced, Kind, ParagraphPropertyUpdate, Result, TextPropertyUpdate, bool_of, color_of,
    length_of, required, spec, text_of, typed, wrong,
};

/// Map each element's property block to the paragraph table.
pub(super) fn slot(kind: Kind, index: usize) -> Option<usize> {
    match (kind, index) {
        (Kind::Paragraph | Kind::Heading, 2..=26 | 28..=39 | 46 | 47) => Some(index),
        (Kind::Paragraph | Kind::Heading, 40..=41) => Some(11),
        (Kind::Run, 2..=13) => Some(index + 10),
        (Kind::Footnote | Kind::Endnote, 3..=10) => [
            Some(18),
            Some(16),
            Some(12),
            Some(13),
            Some(17),
            Some(14),
            None,
            Some(2),
        ][index - 3],
        (Kind::Hyperlink, 6..=11) => Some([17, 18, 16, 14, 12, 13][index - 6]),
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
        46 | 47 => {
            paragraph.set_hard_break(slot == 47, required(text_of(value, key)?, key)? == "column")
        },
        8 => paragraph.line_height = Some(typed(&required(text_of(value, key)?, key)?, key)?),
        11 => paragraph.shading = Some(color_of(value, key)?.into()),
        28..=39 => super::edges::set(paragraph, slot, key, value)?,
        17 => text.color = Some(color_of(value, key)?),
        18 => text.font = Some(required(text_of(value, key)?, key)?),
        14 if matches!(value, Some(Coerced::Token(_))) => {
            text.underline = Some(matches!(value, Some(Coerced::Token("single"))));
        },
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

const FIRST: usize = 14;

/// Keep the original assignments for script and effect keys. Applying them
/// after the plain keys preserves last-wins on the original run properties
/// and lets explicit script values override them in either input order.
#[derive(Default)]
pub(super) struct CharacterAssignments {
    positions: [Option<usize>; spec::RUN_PROPS.len() - FIRST],
}

impl CharacterAssignments {
    pub(super) fn collect(
        &mut self,
        kind: Kind,
        index: usize,
        props: &super::Props<'_>,
        position: usize,
    ) -> Result<bool> {
        let offset = match kind {
            Kind::Run if index >= FIRST => index - FIRST,
            Kind::Footnote | Kind::Endnote if (11..=16).contains(&index) => {
                [2, 1, 0, 3, 4, 5][index - 11]
            },
            Kind::Paragraph | Kind::Heading
                if (spec::PARAGRAPH_CHARACTER..spec::PARAGRAPH_PROPS.len()).contains(&index) =>
            {
                index - spec::PARAGRAPH_CHARACTER
            },
            _ => return Ok(false),
        };
        if let Some(previous) = self.positions[offset] {
            let (key, value) = &props.as_slice()[position];
            let earlier = &props.as_slice()[previous].1;
            let ty = spec::RUN_PROPS[FIRST + offset].ty;
            let same = earlier
                .with_coerced(ty, |a| value.with_coerced(ty, |b| Ok(a == b)))
                .map_err(|e| e.with_property_wire(key.as_str()))?;
            if !same {
                return Err(conflict(key.as_str()));
            }
        } else {
            self.positions[offset] = Some(position);
        }
        Ok(true)
    }

    pub(super) fn apply(
        &self,
        props: &super::Props<'_>,
        text: &mut TextPropertyUpdate,
    ) -> Result<()> {
        for (offset, position) in self.positions.iter().enumerate() {
            let Some(position) = position else { continue };
            let (key, value) = &props.as_slice()[*position];
            let name = key.as_str();
            character(offset, name, value, text).map_err(|e| e.with_property_wire(name))?;
        }
        Ok(())
    }
}

fn conflict(name: &str) -> super::Error {
    super::refusal(
        super::Code::UnsupportedProperty,
        "conflicting ODT text properties",
    )
    .with_property_wire(name)
}

fn character(
    offset: usize,
    supplied: &str,
    value: &super::PropValue<'_>,
    text: &mut TextPropertyUpdate,
) -> Result<()> {
    let property = &spec::RUN_PROPS[FIRST + offset];
    let key = property.name;
    if offset == 20 && value.as_text().is_some_and(|s| s.contains(';')) {
        return Err(super::refusal(
            super::Code::UnsupportedProperty,
            "ODT character shading requires a solid color",
        )
        .with_property_wire(supplied));
    }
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
    if offset >= 10 {
        use litchi_odt::body::Emphasis;
        let effects = &mut text.effects;
        match offset {
            10 => {
                let double = bool_of(value, key)?;
                if double && text.strike == Some(false) {
                    return Err(conflict(supplied));
                }
                effects.double_strike = Some(double);
            },
            11 => effects.hidden = Some(bool_of(value, key)?),
            12 => effects.outline = Some(bool_of(value, key)?),
            13 => effects.shadow = Some(bool_of(value, key)?),
            14 | 15 => {
                let flag = Some(bool_of(value, key)?);
                if offset == 14 {
                    effects.emboss = flag;
                } else {
                    effects.imprint = flag;
                }
                if effects.emboss == Some(true) && effects.imprint == Some(true) {
                    return Err(conflict(supplied));
                }
            },
            16 => {
                let position = required(text_of(value, key)?, key)?;
                let raised = position == "superscript";
                let lowered = position == "subscript";
                if text.superscript.is_some_and(|v| v != raised)
                    || text.subscript.is_some_and(|v| v != lowered)
                {
                    return Err(conflict(supplied));
                }
                text.superscript = Some(raised);
                text.subscript = Some(lowered);
            },
            17 | 19 | 20 => {
                let color = color_of(value, key).map_err(|_| unsupported())?;
                if offset == 17 {
                    effects.underline_color = Some(color);
                } else if text
                    .highlight
                    .replace(color.into())
                    .is_some_and(|old| old != color.into())
                {
                    return Err(conflict(supplied));
                }
            },
            18 => {
                effects.emphasis = Some(match required(text_of(value, key)?, key)?.as_str() {
                    "none" => Emphasis::None,
                    "dot" => Emphasis::Dot,
                    "comma" => Emphasis::Accent,
                    "circle" => Emphasis::Circle,
                    "underDot" => Emphasis::UnderDot,
                    _ => return Err(wrong(key)),
                })
            },
            _ => return Err(wrong(key)),
        }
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
                // Office also accepts locale spellings such as en_US.
                if tag.contains(['_', ' '])
                    && litchi_odt::body::ScriptUpdate::valid_language(&tag.replace(['_', ' '], "-"))
                {
                    return Err(unsupported());
                }
                return Err(super::refusal(
                    super::Code::InvalidValue,
                    "expected a language tag such as en-US",
                ));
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
    let mut seen = 0u128;
    for (key, value) in props.as_slice().iter().rev() {
        let Some((index, spec)) = specs
            .iter()
            .enumerate()
            .find(|(_, spec)| spec.name.eq_ignore_ascii_case(key.as_str()))
        else {
            return Ok(false);
        };
        if seen & (1 << index) != 0 {
            continue;
        }
        seen |= 1 << index;
        if spec.name == "font" && super::find_prop(props, "font.latin").is_some() {
            continue;
        }
        let Some(current) = source.get(index, &mut groups) else {
            return Ok(false);
        };
        if !super::paragraph::equal(value, spec.ty, &current)? {
            return Ok(false);
        }
    }
    Ok(!groups
        .text
        .as_ref()
        .is_some_and(|t| t.has_conflicting_attributes(&staged.text_properties)))
}
