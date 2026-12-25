//! Speaker-notes text through the native eager edit.
//!
//! `/slide[N]/notes` replaces an existing notes page's text; a slide's
//! `notes` property also creates the page when the slide has none. Source
//! owners are promoted to an eager package for the edit, since notes pages
//! are separate parts the source-backed slide edit does not stage.
use super::text::TextValues;
use super::{
    Commit, Editable, Pptx, Proof, allocation, bound, error, native_error, native_snapshot_budget,
    opened_edit_options, validate_text,
};
use crate::format::pptx::Nav;
use crate::format::pptx::node::Item;
use crate::format::pptx::spec::NOTES_WRITE_TABLE;
use crate::registry::Operation;
use crate::target::TargetArg;
use crate::transaction::{LimitKind, SemanticLimits};
use crate::{Code, PropValue, Props, Result};
use std::sync::Arc;

/// Whether a mutation addresses speaker notes: a `notes` path, or a slide
/// path whose only property is `notes`.
pub(super) fn accepts(target: &TargetArg<'_>, props: &Props<'_>) -> bool {
    let Some(last) = target.path().and_then(|path| path.path().steps().last()) else {
        return false;
    };
    last.name().eq_ignore_ascii_case("notes")
        || (last.name().eq_ignore_ascii_case("slide")
            && props
                .iter()
                .any(|(key, _)| key.as_str().eq_ignore_ascii_case("notes")))
}

/// The text of a notes page, if a call assigns one, and the format of its
/// paragraphs and runs.
#[derive(Default)]
pub(in crate::format::pptx) struct NotesValues {
    text: Option<String>,
    format: TextValues,
}

impl NotesValues {
    /// The assignments of a `set` or `add` whose text is named `key`. Only
    /// notes themselves take a format, not a slide's `notes`.
    pub(in crate::format::pptx) fn admit(
        props: &Props<'_>,
        key: &'static str,
        operation: Operation,
        limits: &SemanticLimits,
    ) -> Result<Self> {
        let mut values = Self::default();
        let mut seen = 0_u8;
        for (name, value) in props.iter() {
            if key == "text" && !name.as_str().eq_ignore_ascii_case(key) {
                let (index, entry) = NOTES_WRITE_TABLE.resolve(name.as_str()).map_err(|error| {
                    error
                        .with_format(litchi_core::FileFormat::Pptx)
                        .with_property_wire(name.as_str().to_owned())
                })?;
                if seen & 1 << index != 0 {
                    return Err(error(
                        Code::InvalidArgument,
                        "a notes property was assigned more than once",
                    )
                    .with_property_wire(name.as_str().to_owned()));
                }
                seen |= 1 << index;
                entry
                    .prepare(operation, value, |setter, value| {
                        values.format.stage(setter, value, limits)
                    })
                    .map_err(|e| super::property_error(e, name.as_str()))?;
                continue;
            }
            admit_text(&mut values.text, name.as_str(), value, key, limits)?;
        }
        if values.text.is_none() && values.format.is_empty() {
            if matches!(operation, Operation::Set) {
                return Err(error(
                    Code::InvalidArgument,
                    "no notes property was assigned",
                ));
            }
            values.text = Some(String::new());
        }
        Ok(values)
    }

    /// Stage the assignments for the notes of `slide`. Returns whether they
    /// changed anything.
    pub(in crate::format::pptx) fn stage(
        &self,
        edit: &mut litchi_pptx::opened::Edit,
        slide: u32,
        props: &Props<'_>,
    ) -> Result<bool> {
        let mut changed = false;
        if let Some(text) = &self.text {
            changed = edit
                .set_notes_text(slide as usize, text)
                .map_err(|e| notes_error(e, props))?;
        }
        if !self.format.is_empty() {
            changed |= edit
                .set_notes_text_format(slide as usize, self.format.properties())
                .map_err(|e| format_error(e, props))?;
        }
        Ok(changed)
    }
}

fn admit_text(
    text: &mut Option<String>,
    name: &str,
    value: &PropValue<'_>,
    key: &'static str,
    limits: &SemanticLimits,
) -> Result<()> {
    if !name.eq_ignore_ascii_case(key) {
        return Err(error(
            Code::UnsupportedProperty,
            "speaker notes accept only their text in this call",
        )
        .with_property_wire(name.to_owned()));
    }
    if text.is_some() {
        return Err(error(
            Code::InvalidArgument,
            "notes text was assigned more than once",
        )
        .with_property_wire(key));
    }
    let value = match value {
        PropValue::Null => "",
        PropValue::Text(value) => value.as_ref(),
        _ => {
            return Err(
                error(Code::InvalidValue, "notes text must be text").with_property_wire(key)
            );
        },
    };
    bound(
        LimitKind::StagedBytes,
        value.len(),
        limits.max_staged_bytes(),
    )?;
    validate_text(value)?;
    let mut owned = String::new();
    owned.try_reserve_exact(value.len()).map_err(allocation)?;
    owned.push_str(value);
    *text = Some(owned);
    Ok(())
}

/// Notes without text or without a page have nothing to format: name the
/// format, so that warning mode can go on without it.
fn format_error(source: litchi_pptx::Error, props: &Props<'_>) -> crate::Error {
    let missing = source
        .refusal()
        .is_some_and(|r| r.kind() == litchi_core::edit::RefusalKind::UnsupportedTarget);
    let mut keys = props.iter().map(|(key, _)| key.as_str());
    match keys.find(|key| missing && !key.eq_ignore_ascii_case("text")) {
        Some(key) => error(
            Code::UnsupportedProperty,
            "the slide has no notes with text to format",
        )
        .with_property_wire(key.to_owned()),
        None => native_error(source),
    }
}

fn notes_error(source: litchi_pptx::Error, props: &Props<'_>) -> crate::Error {
    let error = native_error(source);
    if error.code() == Code::InvalidValue
        && let Some((key, _)) = props.iter().next()
    {
        return error.with_property_wire(key.as_str());
    }
    error
}

impl Pptx {
    pub(super) fn set_notes(
        &self,
        target: TargetArg<'_>,
        props: &Props<'_>,
        limits: &SemanticLimits,
    ) -> Result<Commit> {
        let Some(path) = target.path() else {
            return Err(error(
                Code::UnsupportedCapability,
                "notes writes take one slide or notes path",
            ));
        };
        let node = crate::path::resolve::get(&Nav::new(self), path)?;
        let (slide, values) = match node.item() {
            Item::Notes(notes) => (
                notes.slide,
                NotesValues::admit(props, "text", Operation::Set, limits)?,
            ),
            Item::Slide(slide) => (
                slide.position,
                NotesValues::admit(props, "notes", Operation::Set, limits)?,
            ),
            _ => {
                return Err(error(
                    Code::UnsupportedCapability,
                    "notes writes take one slide or notes path",
                ));
            },
        };
        let source = self.editable_owner_for_write()?;
        let base = match &source {
            Editable::Eager(package) => Arc::clone(package),
            Editable::Source(package) => {
                let bytes = package.to_bytes()?;
                super::super::eager_package_from_source(bytes, self.0.ooxml_limits)?
            },
        };
        let mut edit = base
            .edit_with_options(opened_edit_options(native_snapshot_budget(limits)))
            .map_err(native_error)?;
        let changed = values.stage(&mut edit, slide, props)?;
        let (target, patch) = edit.commit()?.into_parts();
        let changed = changed && !patch.is_noop();
        let target = Arc::new(target);
        let after = if changed {
            self.adopt_eager(Arc::clone(&target))
        } else {
            self.clone()
        };
        Ok(Commit::new(
            after,
            source,
            Editable::Eager(target),
            Proof::Eager(patch),
            1,
        ))
    }
}
