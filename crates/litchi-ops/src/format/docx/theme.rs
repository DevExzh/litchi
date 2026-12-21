//! Root properties of the main document's DrawingML theme.

use std::borrow::Cow;
use std::sync::{Arc, OnceLock};

use litchi_drawingml::color::Rgb;
use litchi_drawingml::theme::{Color, FontSet, Slot, Theme, codec};

use super::spec::{DOCUMENT_PROPS, DOCUMENT_REGISTRY};
use super::{Docx, DocxOwner};
use crate::node::Value;
use crate::registry::Operation;
use crate::value::{Base, Scalar};
use crate::{Code, Error, Props, Result};

type Named = (Theme, Option<String>);

/// Only a request for a theme key needs the related part. Like application
/// properties, an unreadable optional theme is omitted from the root view.
#[derive(Default)]
pub(super) struct Read(OnceLock<Option<Box<Named>>>);

impl Read {
    pub(super) fn value(&self, file: &Docx, index: usize) -> Option<Value<'static>> {
        let key = DOCUMENT_PROPS.get(index)?.name.strip_prefix("theme.")?;
        let (theme, format) = self
            .0
            .get_or_init(|| {
                let xml = file.theme_xml().ok()??;
                codec::read_with_format_scheme(&xml, codec::Limits::DEFAULT)
                    .ok()
                    .map(Box::new)
            })
            .as_deref()?;
        if let Some(slot) = key.strip_prefix("color.").and_then(Slot::from_token) {
            // ECMA-376 Part 1 §20.1.2.3. Without a live system palette,
            // sysClr supplies the last computed RGB in lastClr.
            let rgb = theme.colors.color(slot)?.effective_rgb()?;
            return Some(Value::Color(crate::value::Color::rgb(
                rgb.red(),
                rgb.green(),
                rgb.blue(),
            )));
        }
        let text = match key {
            "name" => &theme.name,
            "colorScheme" => theme.colors.name(),
            "fontScheme" => theme.fonts.name(),
            "formatScheme" => format.as_deref()?,
            "font.major.latin" => &theme.fonts.major().latin,
            "font.major.eastAsia" => &theme.fonts.major().east_asian,
            "font.minor.latin" => &theme.fonts.minor().latin,
            "font.minor.eastAsia" => &theme.fonts.minor().east_asian,
            _ => return None,
        };
        (!text.is_empty()).then(|| Value::Text(Cow::Owned(text.to_owned())))
    }
}

impl Docx {
    fn theme_xml(&self) -> Result<Option<Arc<Vec<u8>>>> {
        Ok(match self.owner() {
            DocxOwner::Eager(p) => p.theme_xml()?,
            DocxOwner::Source(p) => p.theme_xml()?,
        })
    }
}

pub(super) fn requested(props: &Props<'_>) -> bool {
    props.iter().any(|(key, _)| {
        key.as_str()
            .get(..6)
            .is_some_and(|p| p.eq_ignore_ascii_case("theme."))
    })
}

impl Docx {
    pub(super) fn set_theme(
        &self,
        props: &Props<'_>,
        budget: usize,
    ) -> Result<super::write::Commit> {
        self.edit_policy()?;
        let before = self
            .theme_xml()?
            .ok_or_else(|| Error::new(Code::PathNotFound, "the document has no theme"))?;
        let theme = codec::read_for_edit(&before, codec::Limits::DEFAULT)
            .map_err(litchi_docx::Error::from)?;
        let mut colors = theme.colors.clone();
        let mut major = theme.fonts.major().clone();
        let mut minor = theme.fonts.minor().clone();
        let mut rest = Props::new();
        let mut seen = [false; DOCUMENT_PROPS.len()];
        for (key, value) in props.iter() {
            let Some((index, entry)) = DOCUMENT_REGISTRY
                .lookup(key.as_str())
                .filter(|(_, entry)| entry.spec.name.starts_with("theme."))
            else {
                rest.push(key.reborrow(), value.reborrow());
                continue;
            };
            let name = entry.spec.name;
            if std::mem::replace(&mut seen[index], true) {
                return Err(Error::new(
                    Code::InvalidArgument,
                    "a theme property was assigned more than once",
                )
                .with_property_wire(name));
            }
            if let Some(rgb) = entry.prepare(Operation::Set, value, |(), scalar| match scalar {
                Some(Scalar::Color(color)) => {
                    let Base::Rgb(rgb) = color.base() else {
                        return Err(invalid_rgb());
                    };
                    if rgb.alpha() != 255 || !color.transforms().is_empty() {
                        return Err(invalid_rgb());
                    }
                    Ok(Some(Rgb::new(rgb.red(), rgb.green(), rgb.blue())))
                },
                Some(Scalar::Text(text)) => {
                    let target = match name {
                        "theme.font.major.latin" => &mut major.latin,
                        "theme.font.minor.latin" => &mut minor.latin,
                        "theme.font.major.eastAsia" => &mut major.east_asian,
                        "theme.font.minor.eastAsia" => &mut minor.east_asian,
                        _ => unreachable!("registered theme typeface"),
                    };
                    text.clone_into(target);
                    Ok(None)
                },
                _ => unreachable!("registered theme property type"),
            })? {
                let slot = name
                    .strip_prefix("theme.color.")
                    .and_then(Slot::from_token)
                    .expect("registered theme color slot");
                colors = colors.with(slot, Color::Rgb(rgb));
            }
        }
        let fonts = FontSet::new(theme.fonts.name(), major, minor);
        let file = if rest.is_empty() {
            self.clone()
        } else {
            self.set_metadata_file(&rest)?
        };
        let package = file.property_package()?;
        let main = package.opc_package().main_document_part()?.blob_arc();
        let (next, updated) = if theme.colors == colors && theme.fonts == fonts {
            (file, Arc::clone(&main))
        } else {
            let edited = package.with_theme_schemes(&colors, &fonts)?;
            let updated = edited.opc_package().main_document_part()?.blob_arc();
            (file.adopt_eager_package(edited), updated)
        };
        let after = next
            .theme_xml()?
            .ok_or_else(|| Error::new(Code::InternalError, "the updated theme is missing"))?;
        super::write::Commit::from_theme(next, main, updated, before, after, budget)
    }
}

fn invalid_rgb() -> Error {
    Error::new(
        Code::InvalidValue,
        "a theme color requires an opaque RGB value",
    )
}
