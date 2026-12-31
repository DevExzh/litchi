//! Notes direction and proofing language apply to the complete notes body.
use super::{
    Code, Error, NOTES_WRITE_TABLE, Operation, Position, Ppt, Props, Result, SemanticLimits,
    admit_text_prop, elements, fonts::NewFonts, presentation, text,
};
use litchi_ppt::{package::edit, text_edit::TextLanguage, text_run::ParagraphTextDirection};

#[derive(Debug, Clone, Copy)]
pub(super) struct Style {
    direction: Option<ParagraphTextDirection>,
    language: Option<TextLanguage>,
}

impl Style {
    pub(super) fn present(self) -> bool {
        self.direction.is_some() || self.language.is_some()
    }

    pub(super) fn missing_text(self, props: &Props<'_>) -> Error {
        let key = if self.direction.is_some() {
            "direction"
        } else {
            "lang"
        };
        self.error(
            Error::new(
                Code::UnsupportedCapability,
                "give the notes their text before formatting them",
            ),
            key,
            props,
        )
    }

    pub(super) fn error(self, error: Error, key: &str, props: &Props<'_>) -> Error {
        if !self.present() || key == "text" {
            return error;
        }
        text::authored_key(presentation::named_error(error, key), props)
    }

    pub(super) fn apply(
        self,
        edit: &mut edit::Edit,
        position: Position,
        key: &mut &'static str,
    ) -> std::result::Result<(), edit::Error> {
        if self.present() {
            *key = if self.direction.is_some() {
                "direction"
            } else {
                "lang"
            };
            edit.set_notes_format(position, self.direction, self.language)?;
        }
        Ok(())
    }
}

pub(super) fn parse(
    file: &Ppt,
    props: &Props<'_>,
    limits: &SemanticLimits,
) -> Result<(Option<String>, Style)> {
    let mut formatting = Props::new();
    let mut body = Props::new();
    for (key, value) in props.iter() {
        if key.eq_ignore_ascii_case("lang") || key.eq_ignore_ascii_case("direction") {
            formatting.push(key.reborrow(), value.reborrow());
        } else if key.eq_ignore_ascii_case("dir") {
            formatting.push(crate::Key::wire("direction"), value.reborrow());
        } else {
            body.push(key.reborrow(), value.reborrow());
        }
    }
    let text = if body.is_empty() && !formatting.is_empty() {
        None
    } else {
        Some(admit_text_prop(&body, &NOTES_WRITE_TABLE, limits)?)
    };
    let (_, style, language) = elements::body_values(
        file,
        &[],
        Operation::Set,
        &formatting,
        limits,
        &mut NewFonts::default(),
    )
    .map_err(|error| text::authored_key(error, props))?;
    Ok((
        text,
        Style {
            direction: style.paragraph.direction,
            language,
        },
    ))
}

impl Ppt {
    /// Only removal can address the other end of a shared
    /// reference. The usual read and text-edit paths remain strict.
    pub(in crate::format::ppt) fn target_notes(
        &self,
        index: usize,
        removing: bool,
    ) -> Result<Option<std::sync::Arc<str>>> {
        let error = match super::super::nav::slide_notes(self, index) {
            Err(error) if removing => error,
            result => return result,
        };
        let slides = self.reader()?.slides()?;
        let id = |slide: &litchi_ppt::Slide<'_>| {
            let atom = slide
                .record()
                .find_child(litchi_ppt::RecordType::SlideAtom)?;
            Some(u32::from_le_bytes(atom.data.get(16..20)?.try_into().ok()?))
        };
        let Some(key) = slides.get(index).and_then(id).filter(|k| *k != 0) else {
            return Err(error);
        };
        for (i, other) in slides.iter().enumerate() {
            if i != index
                && id(other) == Some(key)
                && let Some(page) = other.speaker_notes()?
            {
                return Ok(Some(page.text()?.into()));
            }
        }
        Err(error)
    }
}
