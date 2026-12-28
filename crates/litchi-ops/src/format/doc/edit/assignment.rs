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

impl crate::NewNode<'_> {
    /// Check only values independent of a body append's final position.
    pub(crate) fn check_doc_append(&self) -> Result<()> {
        if !matches!(self.placement(), None | Some(crate::Placement::End)) {
            return Ok(());
        }
        let props = self.props();
        if props.iter().any(|(k, _)| !k.eq_ignore_ascii_case("text")) {
            // Mark formatting needs the document's styles and fonts.
            if props
                .iter()
                .any(|(key, _)| super::mark::named(key.as_str()))
            {
                return Ok(());
            }
            Assignment::check_add_keys(props)
                .and_then(|()| Assignment::parse(props, false).map(drop))
        } else {
            super::add_text(props).map(|_| ())
        }
        .map_err(|error| run::target_error(props, error))
    }
}

impl Assignment {
    pub(super) fn check_add_keys(props: &Props<'_>) -> Result<()> {
        for (key, _) in props.iter() {
            if !super::mark::named(key.as_str())
                && !super::super::spec::PARAGRAPH_PROPS
                    .iter()
                    .any(|p| p.access.add && key.eq_ignore_ascii_case(p.name))
            {
                return Err(Error::new(
                    Code::UnsupportedCapability,
                    "unsupported DOC paragraph addition property",
                )
                .with_property_wire(key.as_str().to_owned())
                .with_format(FileFormat::Doc));
            }
        }
        decoration::check_keys(props)
    }

    pub(super) fn format_initial_text(
        &self,
        edit: &mut super::BodyEdit,
        slot: super::Slot,
        props: &Props<'_>,
    ) -> Result<()> {
        if !self.formats.is_empty() {
            // The text can follow the break of the section before it.
            let end = edit
                .body_paragraph_range(slot)
                .map(|range| range.len())
                .map_err(|_| invalid("DOC text is too long", "text"))?;
            let span = slot.span(0, end);
            for format in &self.formats {
                format
                    .stage(edit, span, false)
                    .map_err(|e| format.named_error(e, props))?;
            }
        }
        Ok(())
    }

    pub(super) fn resolve_text_styles(
        &mut self,
        doc: &super::Doc,
        props: &Props<'_>,
    ) -> Result<Option<u16>> {
        self.resolve_styles(doc).map_err(|error| {
            if error.property_wire() == Some("rStyle") && error.code() == Code::NotFound {
                run::refused(props, "rStyle", error.message())
            } else {
                error
            }
        })
    }

    pub(super) fn parse(props: &Props<'_>, replay: bool) -> Result<Self> {
        let mut assignment = Self::default();
        // Remember the original spelling for diagnostics. Each format
        // occupies at most one slot, even for many repeated assignments.
        let mut names = [""; super::super::spec::RUN_PROPS.len()];
        for (key, value) in props.iter() {
            let name = key.as_str();
            let format = if name.eq_ignore_ascii_case("text") {
                let text = value
                    .as_text()
                    .ok_or_else(|| invalid("DOC text requires a text property value", "text"))?;
                if assignment.text.as_deref().is_some_and(|old| old != text) {
                    return Err(conflict("text", name));
                }
                assignment.text = Some(text.to_owned());
                continue;
            } else if name.eq_ignore_ascii_case("bold") {
                Format::Bold(boolean(value, "bold")?)
            } else if name.eq_ignore_ascii_case("italic") {
                Format::Italic(boolean(value, "italic")?)
            } else if name.eq_ignore_ascii_case("underline") {
                Format::Underline(underline(value).map_err(|e| e.with_property_wire(name))?)
            } else if name.eq_ignore_ascii_case("charSpacing") {
                Format::Spacing(layout_twips(value, "charSpacing", true)?)
            } else if ["superscript", "subscript", "vertAlign"]
                .iter()
                .any(|k| name.eq_ignore_ascii_case(k))
            {
                use VerticalPosition as V;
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
                Format::Script(position, enabled)
            } else if name.eq_ignore_ascii_case("size") {
                Format::Size(size(value)?)
            } else if name.eq_ignore_ascii_case("color") {
                Format::Color(color(value)?)
            } else if let Some(format) =
                run_script(name, value).map_err(|e| e.with_property_wire(name))?
            {
                format
            } else if name.eq_ignore_ascii_case("tabs") {
                decoration::tabs(name, value, &mut assignment.layout)?;
                continue;
            } else if super::lists::collect(&mut assignment.layout, name, value)? {
                continue;
            } else if let Some(layout) = paragraph_value(name, value)? {
                assignment.layout.push(layout);
                continue;
            } else if ["style", "styleId", "styleName"]
                .iter()
                .any(|key| name.eq_ignore_ascii_case(key))
            {
                assignment.styles.push(style_value(value, "style")?);
                continue;
            } else if name.eq_ignore_ascii_case("rStyle") {
                let style = style_value(value, "rStyle")?;
                if assignment
                    .run_style
                    .as_ref()
                    .is_some_and(|old| old != &style)
                {
                    return Err(conflict("rStyle", name));
                }
                assignment.run_style = Some(style);
                continue;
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
                    Format::FontSlots(Box::new(names.clone()))
                } else {
                    let font =
                        value
                            .as_text()
                            .filter(|font| !font.is_empty())
                            .ok_or_else(|| {
                                invalid("DOC font requires a non-empty font name", "font")
                            })?;
                    Format::Font(font.to_owned())
                }
            } else if name.eq_ignore_ascii_case("hidden") {
                Format::Effect(
                    litchi_doc::body_text::CharacterEffect::Vanish,
                    boolean(value, "hidden")?,
                )
            } else if name.eq_ignore_ascii_case("specVanish") {
                boolean(value, "specVanish")?;
                return Err(run::unsupported(
                    name,
                    "a DOC style separator requires a line break",
                ));
            } else if let Some(effect) =
                run_effect(name, value).map_err(|e| e.with_property_wire(name))?
            {
                effect
            } else {
                return Err(Error::new(
                    Code::UnsupportedCapability,
                    "the requested DOC property is not writable",
                )
                .with_property_wire(name.to_owned())
                .with_format(FileFormat::Doc));
            };
            let mut duplicate = false;
            for (i, previous) in assignment.formats.iter_mut().enumerate() {
                if previous.same_property(&format) {
                    if !previous.agrees(&format) {
                        return Err(conflict(names[i], name));
                    }
                    duplicate = true;
                    break;
                }
                // The combined Latin assignment overlaps both individual
                // slots. Check both before dropping redundant assignments.
                if let (Some(a), Some(b)) = (previous.latin_face(), format.latin_face())
                    && !matches!(
                        (&*previous, &format),
                        (Format::Ascii(_), Format::HighAnsi(_))
                            | (Format::HighAnsi(_), Format::Ascii(_))
                    )
                    && a != b
                {
                    return Err(conflict(names[i], name));
                }
            }
            if !duplicate {
                names[assignment.formats.len()] = name;
                assignment.formats.push(format);
            }
        }
        if assignment.formats.len() > 1 {
            let latin = assignment
                .formats
                .iter()
                .any(|f| matches!(f, Format::ScriptFont(ScriptFont::Latin, _)));
            let bare = assignment
                .formats
                .iter()
                .any(|f| matches!(f, Format::Font(_)));
            assignment.formats.retain(|f| match f {
                Format::Ascii(_) => !latin && !bare,
                Format::Font(_) | Format::HighAnsi(_) => !latin,
                _ => true,
            });
        }
        if assignment.formats.iter().any(Format::is_effect) {
            // Turn off an incompatible effect before enabling another.
            litchi_core::private::sort_by_key(&mut assignment.formats, |format| {
                !matches!(format, Format::Effect(_, false))
            });
        }
        decoration::spacing(&mut assignment.layout, props)?;
        Ok(assignment)
    }

    // Paragraph direction and background belong to the PAPX. The same
    // keys on runs change only their character properties.
    pub(super) fn paragraph_overrides(&mut self) {
        self.formats.retain(|format| {
            if let Format::Character(CharacterValue::Shading(shade)) = format {
                self.layout
                    .push(ParagraphValue::Background(shade.background_color));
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

impl Format {
    fn latin_face(&self) -> Option<&str> {
        match self {
            Self::Ascii(name)
            | Self::HighAnsi(name)
            | Self::Font(name)
            | Self::ScriptFont(ScriptFont::Latin, name) => Some(name),
            _ => None,
        }
    }

    pub(super) fn same_property(&self, other: &Self) -> bool {
        match (self, other) {
            (Self::Effect(a, _), Self::Effect(b, _)) => a == b,
            (Self::Character(a), Self::Character(b)) => a.property() == b.property(),
            (Self::ScriptFont(a, _), Self::ScriptFont(b, _)) => a == b,
            (Self::Fill(_), Self::Character(CharacterValue::Shading(_)))
            | (Self::Character(CharacterValue::Shading(_)), Self::Fill(_))
            | (Self::FontSlots(_), Self::Font(_))
            | (Self::Font(_), Self::FontSlots(_)) => true,
            _ => std::mem::discriminant(self) == std::mem::discriminant(other),
        }
    }

    // A plain shading colour and its fill alias change the background
    // once, preserving a pre-existing pattern in either input order.
    fn agrees(&mut self, other: &Self) -> bool {
        let (rgb, shade) = match (&*self, other) {
            (Self::Fill(rgb), Self::Character(CharacterValue::Shading(shade)))
            | (Self::Character(CharacterValue::Shading(shade)), Self::Fill(rgb)) => (*rgb, *shade),
            _ => return self == other,
        };
        if shade
            != (litchi_doc::parts::pap::Shading {
                background_color: Some(rgb.into()),
                ..Default::default()
            })
        {
            return false;
        }
        *self = Self::Fill(rgb);
        true
    }
}
