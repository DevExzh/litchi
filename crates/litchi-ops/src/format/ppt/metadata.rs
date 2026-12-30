//! PPT metadata: initial metadata at creation and the `/metadata` set path.

use litchi_core::{FileFormat, Metadata};
use litchi_ppt::{Package, SlideSizeType};
use std::mem::size_of;

use super::Ppt;
use super::write::{SidePatch, StepPatch, WriteCommit};
use crate::Props;
use crate::error::{Error, Result};
use crate::format::ole_metadata;
use crate::node::properties;
use crate::transaction::{Error as TransactionError, LimitKind, SemanticLimits};

/// Build the minimal presentation with creation-time metadata.
pub(super) fn create(metadata: &Metadata) -> Result<Package> {
    let mut builder = litchi_ppt::Builder::new();
    builder
        .set_metadata(metadata.clone())
        .map_err(|error| match &error {
            litchi_ppt::WriteError::Metadata(inner) => {
                ole_metadata::metadata_error(inner, FileFormat::Ppt)
            },
            _ => Error::from(litchi_ppt::Error::Authoring(error)),
        })?;
    Ok(builder.build()?)
}

fn native_edit_error(error: litchi_ppt::package::edit::Error) -> Error {
    Error::from(error).with_format(FileFormat::Ppt)
}

impl Ppt {
    /// Apply `props` to the presentation properties through one native metadata
    /// transaction.
    pub(super) fn set_metadata(
        &self,
        props: &Props<'_>,
        limits: &SemanticLimits,
    ) -> Result<WriteCommit> {
        if props.len() > limits.max_operations() {
            return Err(TransactionError::Limit {
                kind: LimitKind::Operations,
                observed: props.len(),
                maximum: limits.max_operations(),
            }
            .into());
        }
        self.preflight_snapshot_bytes(
            limits.max_snapshot_bytes(),
            size_of::<litchi_ppt::package::metadata::Edit>(),
        )?;
        let package = self.editable_package_for_write()?;
        let mut edit = package.edit_metadata()?;
        let operations = ole_metadata::apply(edit.properties_mut()?, props, FileFormat::Ppt)?;
        let commit = edit.commit()?;
        let changed = commit.diagnostics().changed();
        let (package, patch) = commit.into_parts();
        if changed && self.signature() == super::Signature::Signed {
            return Err(super::signature::refusal(FileFormat::Ppt));
        }
        let staged_snapshot_bytes =
            ole_metadata::snapshot_bytes(patch.before_bytes(), patch.after_bytes());
        let (package, patch, snapshot_bytes) =
            if !changed && self.signature() == super::Signature::Signed {
                // Re-root a signed no-op on the original signed package; the
                // writable probe above intentionally edits an unsigned copy.
                // The property-set editor refuses a signed container before
                // it can prove a no-op, so the identity comes from an empty
                // native edit, as it does for a signed slide no-op.
                let original = self.original_package_for_noop()?;
                self.preflight_snapshot_bytes(limits.max_snapshot_bytes(), 0)?;
                let (package, patch) = original
                    .edit()
                    .map_err(native_edit_error)?
                    .commit()
                    .map_err(native_edit_error)?
                    .into_parts();
                let canonical_snapshot_bytes = patch
                    .before()
                    .len()
                    .saturating_add(patch.after().len())
                    .saturating_add(size_of::<litchi_ppt::Patch>());
                (
                    package,
                    StepPatch::Primary(patch),
                    staged_snapshot_bytes.max(canonical_snapshot_bytes),
                )
            } else {
                (
                    package,
                    StepPatch::Metadata(SidePatch::Metadata(patch)),
                    staged_snapshot_bytes,
                )
            };
        if snapshot_bytes > limits.max_snapshot_bytes() {
            return Err(TransactionError::Limit {
                kind: LimitKind::SnapshotBytes,
                observed: snapshot_bytes,
                maximum: limits.max_snapshot_bytes(),
            }
            .into());
        }
        self.check_source_for_write()?;
        Ok(WriteCommit {
            before: self.clone(),
            after: if changed {
                self.with_package(package)?
            } else {
                self.clone()
            },
            patch,
            operations,
            snapshot_bytes,
        })
    }
}

use crate::node::Value;
use crate::value::Scalar;
use std::borrow::Cow;

impl Ppt {
    pub(super) fn set_root_metadata(
        &self,
        props: &Props<'_>,
        limits: &SemanticLimits,
    ) -> Result<WriteCommit> {
        use super::spec::{DimensionSetter, PRESENTATION_TABLE};
        let mut mapped = Props::new();
        let mut seen = 0u64;
        for (key, value) in props.iter() {
            let (index, entry) = PRESENTATION_TABLE
                .resolve(key.as_str())
                .map_err(|e| e.with_format(FileFormat::Ppt))?;
            if seen & (1 << index) != 0 {
                return Err(Error::new(
                    crate::Code::InvalidArgument,
                    "duplicate presentation property",
                )
                .with_format(FileFormat::Ppt));
            }
            seen |= 1 << index;
            // The OLE keyword owner validates lists before joining them.
            // Preserve the item boundaries until it has done so.
            if entry.spec.name == "keywords" && matches!(value, crate::PropValue::List(_)) {
                mapped.push(crate::Key::wire(entry.spec.name), value.reborrow());
                continue;
            }
            entry
                .prepare(crate::registry::Operation::Set, value, |setter, _| {
                    if !matches!(setter, DimensionSetter::Metadata) {
                        return Err(super::write::unsupported_target(
                            "set metadata and slide preferences in separate operations",
                        ));
                    }
                    Ok(())
                })
                .map_err(|e| e.with_format(FileFormat::Ppt))?;
            let name = if entry.spec.name == "extended.application" {
                "application"
            } else {
                entry.spec.name
            };
            mapped.push(crate::Key::wire(name), value.reborrow());
        }
        self.set_metadata(&mapped, limits)
    }
}

// [MS-PPT] 2.13.26 has only one screen type. Use the dimensions to
// distinguish screen presets. Sizes follow OfficeCLI, rounded to 1/576 inch.
pub(super) static PRESETS: &[(SlideSizeType, i32, i32)] = &[
    (SlideSizeType::Screen, 5760, 4320),
    (SlideSizeType::LetterPaper, 6336, 4896),
    (SlideSizeType::A4Paper, 6735, 4762),
    (SlideSizeType::Photo35mm, 6480, 4320),
    (SlideSizeType::Overhead, 5760, 4320),
    (SlideSizeType::Banner, 4608, 576),
    (SlideSizeType::Custom, 0, 0),
    (SlideSizeType::Screen, 7680, 4320),
    (SlideSizeType::Screen, 7680, 4800),
];

impl Ppt {
    /// The properties that give a new deck this slide size, if it differs.
    pub(crate) fn replay_size(&self) -> Result<Option<Props<'static>>> {
        let Some(atom) = self.reader()?.document_atom().ok().flatten() else {
            return Ok(None);
        };
        let (width, height) = (atom.slide_size.width, atom.slide_size.height);
        let preset = PRESETS
            .iter()
            .position(|&preset| preset == (atom.slide_size_type, width, height));
        let mut props = Props::new();
        match preset {
            Some(0) => return Ok(None),
            Some(index) => props.push(
                crate::Key::wire("slideSize"),
                super::spec::SLIDE_SIZE.values()[index],
            ),
            None if (width, height) == (PRESETS[0].1, PRESETS[0].2) => return Ok(None),
            None => {
                for (key, value) in [("slideWidth", width), ("slideHeight", height)] {
                    props.push(
                        crate::Key::wire(key),
                        super::node::shown(super::node::length(value)),
                    );
                }
            },
        }
        Ok(Some(props))
    }

    /// The presentation node, theme path and theme query share one projection.
    pub(super) fn theme(&self) -> Result<Option<&std::sync::Arc<litchi_ppt::theme::Theme>>> {
        let reader = self.reader()?;
        self.0
            .theme
            .get_or_init(|| {
                Ok(reader
                    .uniform_theme()
                    .map_err(litchi_ppt::package::edit::Error::from)?
                    .map(std::sync::Arc::new))
            })
            .as_ref()
            .map(Option::as_ref)
            .map_err(Clone::clone)
    }

    /// A damaged optional theme must not hide the document properties.
    pub(super) fn theme_property(&self, index: usize) -> Option<Value<'_>> {
        let theme = self.theme().ok()??;
        if let Some(color) = theme.colors.get(index) {
            return color.map(|[r, g, b]| Value::Color(crate::value::Color::rgb(r, g, b)));
        }
        let face = [
            &theme.major.latin,
            &theme.minor.latin,
            &theme.major.east_asian,
            &theme.minor.east_asian,
        ]
        .get(index - theme.colors.len())?
        .as_deref()?;
        Some(Value::Text(Cow::Borrowed(face)))
    }
}

fn print_values(print: litchi_ppt::PrintOptions) -> [(&'static str, Value<'static>); 5] {
    [
        (
            "print.what",
            Value::Token(super::spec::PRINT_TARGET.values()[print.target as usize]),
        ),
        (
            "print.colorMode",
            Value::Token(super::spec::PRINT_COLOR.values()[print.color_mode as usize]),
        ),
        ("print.hiddenSlides", Value::Bool(print.print_hidden_slides)),
        ("print.frameSlides", Value::Bool(print.frame_slides)),
        (
            "print.scaleToFitPaper",
            Value::Bool(print.scale_to_fit_paper),
        ),
    ]
}

pub(crate) fn replay_print(doc: &litchi_ppt::Record) -> Result<Option<Props<'static>>> {
    let Some(print) = litchi_ppt::PrintOptions::parse(doc)? else {
        return Ok(None);
    };
    let mut props = Props::new();
    for (name, value) in print_values(print) {
        props.push(crate::Key::wire(name), super::node::shown(value));
    }
    Ok(Some(props))
}

pub(super) fn root_values(file: &Ppt) -> Result<Vec<(&'static str, Value<'static>)>> {
    let mut out = Vec::new();
    if let Some(meta) = file.metadata()? {
        let keywords = (!meta.keywords.is_empty()).then(|| meta.keywords.join(", "));
        for (key, v) in [
            ("title", meta.title),
            ("author", meta.author),
            ("subject", meta.subject),
            ("keywords", keywords),
            ("description", meta.description),
            ("category", meta.category),
            ("revisionNumber", meta.revision),
            ("lastModifiedBy", meta.last_modified_by),
            ("created", meta.created.map(|x| x.to_string())),
            ("modified", meta.modified.map(|x| x.to_string())),
            ("extended.application", meta.application),
            ("extended.manager", meta.manager),
            ("extended.company", meta.company),
            ("extended.template", meta.template),
        ] {
            if let Some(s) = v {
                out.push((key, Value::Text(Cow::Owned(s))));
            }
        }
    }
    if file.powerpoint95().is_some() {
        return Ok(out);
    }
    let reader = file.reader()?;
    if let Ok(Some(atom)) = reader.document_atom() {
        let kind = atom.slide_size_type;
        let size = atom.slide_size;
        let preset = if kind == SlideSizeType::Screen {
            PRESETS
                .iter()
                .position(|&(ty, w, h)| ty == kind && size.width * h == size.height * w)
                .unwrap_or(usize::from(SlideSizeType::Custom.as_u16()))
        } else {
            usize::from(kind.as_u16())
        };
        out.push((
            "slideSize",
            Value::Token(super::spec::SLIDE_SIZE.values()[preset]),
        ));
        out.push(("notesWidth", super::node::length(atom.notes_size.width)));
        out.push(("notesHeight", super::node::length(atom.notes_size.height)));
        out.push((
            "firstSlideNum",
            Value::Int(i64::from(atom.first_slide_number)),
        ));
        out.push(("rtl", Value::Bool(atom.right_to_left)));
        out.push((
            "direction",
            Value::Token(if atom.right_to_left { "rtl" } else { "ltr" }),
        ));
    }
    let document = reader.live_document_ref()?;
    if let Ok(Some(print)) = litchi_ppt::PrintOptions::parse(document) {
        out.extend(print_values(print));
    }
    if let Ok(Some(album)) = litchi_ppt::PhotoAlbumChange::parse(document, &reader.source_limits())
    {
        out.push(("photoAlbum.enabled", Value::Bool(true)));
        if let Some(flag) = album.use_grayscale {
            out.push(("photoAlbum.useGrayscale", Value::Bool(flag)));
        }
        if let Some(flag) = album.has_captions {
            out.push(("photoAlbum.hasCaptions", Value::Bool(flag)));
        }
        if let Some(layout) = album.layout {
            out.push((
                "photoAlbum.layout",
                Value::Token(super::spec::ALBUM_LAYOUT.values()[layout as usize]),
            ));
        }
        if let Some(frame) = album.frame_shape {
            out.push((
                "photoAlbum.frameShape",
                Value::Token(super::spec::ALBUM_FRAME.values()[frame as usize]),
            ));
        }
    }
    if let Ok(Some(show)) = litchi_ppt::SlideShowSettings::parse(document) {
        out.push(("show.animation", Value::Bool(!show.flags.will_skip_builds)));
        out.push((
            "show.narration",
            Value::Bool(!show.flags.will_skip_narration),
        ));
        out.push(("show.loop", Value::Bool(show.flags.loop_continuously)));
        out.push(("show.useTimings", Value::Bool(show.flags.auto_advance)));
    }
    Ok(out)
}

pub(super) fn preference(
    file: &Ppt,
    prefs: &mut litchi_ppt::slide_order::Preferences,
    key: &str,
    value: Option<Scalar<'_>>,
) -> Result<()> {
    use super::write::unsupported_target;
    use litchi_ppt::{PrintColorMode as C, PrintTarget as T};
    let invalid = || Error::new(crate::Code::InvalidValue, "invalid presentation setting");
    let v = value.ok_or_else(invalid)?;
    let flag = || {
        if let Scalar::Bool(b) = v {
            Ok(b)
        } else {
            Err(invalid())
        }
    };
    let doc = file.reader()?.live_document_ref()?;
    match key {
        "firstSlideNum" => {
            if let Scalar::Int(n) = v {
                prefs.first_slide_number = Some(u16::try_from(n).map_err(|_| invalid())?);
            } else {
                return Err(invalid());
            }
        },
        "rtl" | "direction" => {
            if prefs.right_to_left.is_some() {
                return Err(invalid());
            }
            prefs.right_to_left = Some(if key == "rtl" {
                flag()?
            } else {
                matches!(v, Scalar::Token("rtl"))
            });
        },
        k if k.starts_with("print.") => {
            if prefs.print.is_none() {
                prefs.print = Some(litchi_ppt::PrintOptions::parse(doc)?.unwrap_or(
                    litchi_ppt::PrintOptions {
                        target: T::Slides,
                        color_mode: C::Color,
                        print_hidden_slides: true,
                        scale_to_fit_paper: true,
                        frame_slides: false,
                    },
                ));
            }
            let p = prefs.print.as_mut().ok_or_else(invalid)?;
            match (key, v) {
                ("print.what", Scalar::Token(token)) => {
                    p.target = match token {
                        "slides" => T::Slides,
                        "buildSlides" => T::BuildSlides,
                        "handouts2" => T::Handouts2,
                        "handouts3" => T::Handouts3,
                        "handouts6" => T::Handouts6,
                        "notes" => T::Notes,
                        "outline" => T::Outline,
                        "handouts4" => T::Handouts4,
                        "handouts9" => T::Handouts9,
                        "handouts1" => T::Handouts1,
                        _ => return Err(invalid()),
                    }
                },
                ("print.colorMode", Scalar::Token(token)) => {
                    p.color_mode = match token {
                        "color" => C::Color,
                        "grayscale" => C::Grayscale,
                        "blackAndWhite" => C::BlackAndWhite,
                        _ => return Err(invalid()),
                    }
                },
                ("print.frameSlides", _) => p.frame_slides = flag()?,
                ("print.scaleToFitPaper", _) => p.scale_to_fit_paper = flag()?,
                ("print.hiddenSlides", _) => p.print_hidden_slides = flag()?,
                _ => return Err(invalid()),
            }
        },
        _ => {
            if prefs.show.is_none() {
                prefs.show = Some(
                    litchi_ppt::SlideShowSettings::parse(doc)?
                        .ok_or_else(|| {
                            unsupported_target("the presentation has no slide show settings atom")
                        })?
                        .flags,
                );
            }
            let s = prefs.show.as_mut().ok_or_else(invalid)?;
            match key {
                "show.animation" => s.will_skip_builds = !flag()?,
                "show.narration" => s.will_skip_narration = !flag()?,
                "show.loop" => s.loop_continuously = flag()?,
                "show.useTimings" => s.auto_advance = flag()?,
                _ => return Err(invalid()),
            }
        },
    }
    Ok(())
}

/// The theme is the last group in the root table. Comparing a print or
/// canvas assignment should never have to decode embedded ZIP packages.
pub(super) fn comparison_keys(keys: &Props<'_>) -> &'static [crate::node::spec::PropSpec] {
    let table = super::spec::Kind::Presentation.spec().props;
    if keys.iter().any(|(k, _)| {
        k.as_str()
            .get(..6)
            .is_some_and(|s| s.eq_ignore_ascii_case("theme."))
    }) {
        table
    } else {
        &table[..super::spec::ROOT_THEME_START]
    }
}

impl Ppt {
    pub(crate) fn read_properties(
        &self,
        data: &mut Metadata,
        custom: &mut properties::Custom,
    ) -> Result<()> {
        if let super::PptOwner::Eager(package) | super::PptOwner::Source(package) = &self.0.owner {
            self.check_source()?;
            properties::ole(data, custom, package.shared_ole_file())?;
            self.check_source()?;
        }
        Ok(())
    }
}
#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn a_non_theme_lookup_does_not_initialize_the_theme() {
        let package = Package::from_bytes(include_bytes!(
            "../../../../../test-data/poi/test-data/slideshow/45543.ppt"
        ))
        .unwrap();
        let file = Ppt::from_package(package).unwrap();
        let root = super::super::Node::root(&file);
        assert!(root.format_member().unwrap().get(0).is_some());
        let keys = Props::new();
        let _ = root.project_values(Some(&keys)).unwrap().count();
        assert!(file.0.theme.get().is_none());
        assert!(
            root.format_member()
                .unwrap()
                .get(super::super::spec::ROOT_THEME_START)
                .is_some()
        );
        assert!(file.0.theme.get().is_some());
    }
}
