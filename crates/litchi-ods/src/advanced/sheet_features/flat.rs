//! Flat edits may replace a complete rule or one validation message. Check
//! only that fragment against the markup the package writer can reproduce.

use super::{
    Format, Result, TABLE, Validation, ValidationSpec, cf, children, format_spans, scan,
    validations,
};
use quick_xml::{Reader, events::Event};

impl crate::flat::Workbook {
    /// Whether replacing a conditional format would discard producer markup.
    ///
    /// # Errors
    /// Returns an error for an unreadable worksheet catalog.
    pub fn format_has_extensions(&self, sheet: &str, index: usize, held: &Format) -> Result<bool> {
        let xml = self.projection_xml();
        let spans = scan(&xml)?;
        let (_, _, formats) = format_spans(&xml, &spans, sheet)?;
        // With only style maps the editor creates the Calc rules itself.
        if formats.is_empty() {
            return Ok(false);
        }
        let i = *formats
            .get(index)
            .ok_or_else(|| super::invalid_error("missing conditional format"))?;
        let mut model = String::new();
        cf::write_format(&mut model, held, None, &[]);
        Ok(!represented(&xml[spans[i].start..spans[i].end], &model))
    }

    /// Check for markup outside the editable subset of the help and error messages.
    ///
    /// # Errors
    /// Returns an error for a missing or ambiguous validation.
    pub fn validation_message_extensions(
        &self,
        held: &Validation,
        before: &ValidationSpec,
    ) -> Result<(bool, bool)> {
        let xml = self.projection_xml();
        let spans = scan(&xml)?;
        let i = validations::definition(&xml, &spans, &held.name)?;
        let (help, error) = super::messages(before);
        let extra = |name, model: &str| {
            children(&spans, i, TABLE, name)
                .iter()
                .any(|&j| !represented(&xml[spans[j].start..spans[j].end], model))
        };
        Ok((extra("help-message", &help), extra("error-message", &error)))
    }
}

// Compare the original with the serialization of its own decoded value.
// Attribute order, indentation and empty-element spelling are immaterial.
fn represented(source: &str, model: &str) -> bool {
    let mut original = Reader::from_str(source);
    let mut rendered = Reader::from_str(model);
    for reader in [&mut original, &mut rendered] {
        reader.config_mut().trim_text(true);
        reader.config_mut().expand_empty_elements = true;
    }
    loop {
        match (original.read_event(), rendered.read_event()) {
            (Ok(Event::Start(old)), Ok(Event::Start(new))) if old.name() == new.name() => {
                for attr in old.attributes().with_checks(false) {
                    let Ok(attr) = attr else { return false };
                    let Ok(Some(output)) = new.try_get_attribute(attr.key) else {
                        return false;
                    };
                    let version = quick_xml::XmlVersion::Explicit1_0;
                    let (Ok(value), Ok(written)) = (
                        attr.decoded_and_normalized_value(version, old.decoder()),
                        output.decoded_and_normalized_value(version, new.decoder()),
                    ) else {
                        return false;
                    };
                    if value != written
                        && !(attr.key.local_name().as_ref() == b"display"
                            && matches!((&*value, &*written), ("0", "false") | ("1", "true")))
                    {
                        return false;
                    }
                }
            },
            (Ok(Event::End(_)), Ok(Event::End(_))) => {},
            (Ok(Event::Text(a)), Ok(Event::Text(b))) if *a == *b => {},
            (Ok(Event::GeneralRef(a)), Ok(Event::GeneralRef(b))) if *a == *b => {},
            (Ok(Event::Eof), Ok(Event::Eof)) => return true,
            _ => return false,
        }
    }
}
