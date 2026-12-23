//! Parse DOC character and paragraph assignments before resolving targets.
use super::run::{self, Format, run_effect, run_script, size, underline};
use super::{
    Assignment, boolean, color, conflict, decoration, invalid, layout_twips, paragraph_value,
    style_value,
};
use crate::error::{Code, Error, Result};
use crate::props::{PropValue, Props};
use crate::value::ValueType;
use litchi_core::{FileFormat, VerticalPosition};
use litchi_doc::body_text::{CharacterValue, ParagraphValue, ScriptFont};

impl Assignment {
    pub(super) fn parse(props: &Props<'_>, replay: bool) -> Result<Self> {
        use super::super::spec::{RUN_PROPS, RUN_SCRIPT};
        let mut assignment = Self::default();
        let mut seen = [None; RUN_PROPS.len() - RUN_SCRIPT];
        for (key, value) in props.iter() {
            let name = key.as_str();
            if name.eq_ignore_ascii_case("text") {
                assignment.text = Some(
                    value
                        .as_text()
                        .ok_or_else(|| invalid("DOC text requires a text property value", "text"))?
                        .to_owned(),
                );
            } else if name.eq_ignore_ascii_case("bold") {
                assignment
                    .formats
                    .push(Format::Bold(boolean(value, "bold")?));
            } else if name.eq_ignore_ascii_case("italic") {
                assignment
                    .formats
                    .push(Format::Italic(boolean(value, "italic")?));
            } else if name.eq_ignore_ascii_case("underline") {
                if assignment
                    .formats
                    .iter()
                    .any(|v| matches!(v, Format::Underline(_)))
                {
                    return Err(run::unsupported(name, "repeated DOC underline assignment"));
                }
                assignment
                    .formats
                    .push(Format::Underline(underline(value)?));
            } else if name.eq_ignore_ascii_case("charSpacing") {
                assignment
                    .formats
                    .push(Format::Spacing(layout_twips(value, "charSpacing", true)?));
            } else if ["superscript", "subscript", "vertAlign"]
                .iter()
                .any(|k| name.eq_ignore_ascii_case(k))
            {
                use VerticalPosition as V;
                if assignment
                    .formats
                    .iter()
                    .any(|f| matches!(f, Format::Script(..)))
                {
                    return Err(invalid("specify only one vertical alignment", "vertAlign"));
                }
                let (position, enabled) = if name.eq_ignore_ascii_case("superscript") {
                    (V::Superscript, boolean(value, "superscript")?)
                } else if name.eq_ignore_ascii_case("subscript") {
                    (V::Subscript, boolean(value, "subscript")?)
                } else {
                    let token = super::super::marks_write::token(
                        value,
                        ValueType::Token(&super::super::spec::VERT_ALIGN),
                        "vertAlign",
                    )?;
                    (
                        match token {
                            "superscript" => V::Superscript,
                            "subscript" => V::Subscript,
                            _ => V::Normal,
                        },
                        true,
                    )
                };
                assignment.formats.push(Format::Script(position, enabled));
            } else if name.eq_ignore_ascii_case("size") {
                assignment.formats.push(Format::Size(size(value)?));
            } else if name.eq_ignore_ascii_case("color") {
                assignment.formats.push(Format::Color(color(value)?));
            } else if let Some((index, format)) =
                run_script(name, value).map_err(|e| e.with_property_wire(name))?
            {
                // Compare parsed values so equivalent spellings share one edit.
                let slot = match index {
                    10 => 0,  // direction and rtl
                    12 => 11, // shading and fill
                    _ => index,
                };
                let key = RUN_PROPS[RUN_SCRIPT + index].name;
                if let Some((previous, position)) = seen[slot] {
                    if index >= 11 || previous == key {
                        return Err(run::unsupported(
                            name,
                            &format!("conflicting DOC assignments to `{previous}` and `{key}`"),
                        ));
                    }
                    if assignment.formats[position] != format {
                        return Err(conflict(previous, key));
                    }
                    continue;
                }
                seen[slot] = Some((key, assignment.formats.len()));
                assignment.formats.push(format);
            } else if name.eq_ignore_ascii_case("tabs") {
                decoration::tabs(name, value, &mut assignment.layout)?;
            } else if let Some(layout) = paragraph_value(name, value)? {
                assignment.layout.push(layout);
            } else if ["style", "styleId", "styleName"]
                .iter()
                .any(|key| name.eq_ignore_ascii_case(key))
            {
                assignment.styles.push(style_value(value, "style")?);
            } else if name.eq_ignore_ascii_case("rStyle") {
                assignment.run_style = Some(style_value(value, "rStyle")?);
            } else if name.eq_ignore_ascii_case("font") {
                if replay && let PropValue::List(names) = value {
                    let names: &[String; 5] = names.as_ref().try_into().map_err(|_length| {
                        invalid("DOC replay requires five font slots", "font")
                    })?;
                    if names.iter().all(String::is_empty) {
                        return Err(invalid(
                            "DOC replay needs at least one assigned font slot",
                            "font",
                        ));
                    }
                    assignment
                        .formats
                        .push(Format::FontSlots(Box::new(names.clone())));
                    continue;
                }
                let font = value
                    .as_text()
                    .filter(|font| !font.is_empty())
                    .ok_or_else(|| invalid("DOC font requires a non-empty font name", "font"))?;
                assignment.formats.push(Format::Font(font.to_owned()));
            } else if name.eq_ignore_ascii_case("hidden") {
                if props.get(crate::Key::wire("vanish")).is_some()
                    || assignment.formats.iter().any(|v| {
                        matches!(
                            v,
                            Format::Effect(litchi_doc::body_text::CharacterEffect::Vanish, _)
                        )
                    })
                {
                    return Err(run::unsupported(
                        name,
                        "hidden and vanish address the same DOC toggle",
                    ));
                }
                assignment.formats.push(Format::Effect(
                    litchi_doc::body_text::CharacterEffect::Vanish,
                    boolean(value, "hidden")?,
                ));
            } else if name.eq_ignore_ascii_case("specVanish") {
                boolean(value, "specVanish")?;
                return Err(run::unsupported(
                    name,
                    "a DOC style separator requires a line break",
                ));
            } else if let Some(effect) = run_effect(name, value)? {
                assignment.formats.push(effect);
            } else {
                return Err(Error::new(
                    Code::UnsupportedCapability,
                    "the requested DOC property is not writable",
                )
                .with_property_wire(name.to_owned())
                .with_format(FileFormat::Doc));
            }
        }
        if let Some((_, index)) = seen[7]
            && let Format::ScriptFont(ScriptFont::Latin, latin) = &assignment.formats[index]
            && assignment
                .formats
                .iter()
                .any(|f| matches!(f,Format::Font(name) if name!=latin))
        {
            return Err(conflict("font", "font.latin"));
        }
        for i in [13, 14] {
            if let Some((key, _)) = seen[i]
                && (seen[7].is_some() || props.get(crate::Key::wire("font")).is_some())
            {
                let name = props
                    .iter()
                    .find(|(k, _)| k.eq_ignore_ascii_case(key))
                    .map_or(key, |(k, _)| k.as_str());
                return Err(run::unsupported(
                    name,
                    "a specific font slot overlaps the Latin font assignment",
                ));
            }
        }
        if assignment.formats.iter().any(Format::is_effect) {
            // Turn off an incompatible effect before enabling another.
            assignment
                .formats
                .sort_by_key(|format| !matches!(format, Format::Effect(_, false)));
        }
        Ok(assignment)
    }

    // Paragraph direction and background belong to the PAPX. The same
    // keys on runs change only their character properties.
    pub(super) fn paragraph_overrides(&mut self) {
        self.formats.retain(|format| {
            if let Format::Character(CharacterValue::Shading(shade)) = format {
                self.layout.push(ParagraphValue::Shading(*shade));
                false
            } else if let Format::Character(CharacterValue::SnapToGrid(on)) = format {
                self.layout.push(ParagraphValue::SnapToGrid(*on));
                false
            } else if let Format::Fill(rgb) = format {
                self.layout
                    .push(ParagraphValue::Background(Some((*rgb).into())));
                false
            } else if let Format::RightToLeft(rtl) = format {
                self.layout.push(ParagraphValue::Flag(
                    litchi_doc::parts::pap::ParagraphFlag::RightToLeft,
                    *rtl,
                ));
                false
            } else {
                true
            }
        });
    }
}
