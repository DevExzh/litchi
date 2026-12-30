//! DOC property sets at `/metadata` and printer removal at `/metadata/print`.

use litchi_core::{FileFormat, Metadata};
use std::mem::size_of;

use super::{Doc, StepPatch, WriteCommit};
use litchi_ole_common::property_set::SummaryProperties;
pub(super) mod defaults;
mod group;
use crate::Props;
use crate::error::{Code, Error, Result};
use crate::format::ole_metadata;
use crate::node::properties;
use crate::transaction::{Error as TransactionError, LimitKind, SemanticLimits};
pub(crate) use group::Settings;
pub(super) use group::orient;

/// Author creation-time metadata on the leaf builder.
pub(super) fn author(builder: &mut litchi_doc::Builder, metadata: &Metadata) -> Result<()> {
    builder
        .set_metadata(metadata.clone())
        .map_err(|error| match &error {
            litchi_doc::writer::WriteError::Metadata(inner) => {
                ole_metadata::metadata_error(inner, FileFormat::Doc)
            },
            _ => Error::from(error),
        })
}

pub(super) enum Change<'a> {
    Properties(&'a Props<'a>),
    Staged(Box<SummaryProperties>),
    RemovePrint,
}

impl Doc {
    fn metadata_edit(
        &self,
        limits: &SemanticLimits,
    ) -> Result<litchi_doc::package::metadata::Edit> {
        self.preflight_snapshot_bytes(
            limits.max_snapshot_bytes(),
            size_of::<litchi_doc::package::metadata::Edit>(),
        )?;
        let Some(package) = self.editable_package_for_write()? else {
            return Err(Error::new(
                Code::UnsupportedCapability,
                "the DOC document was opened without retaining its source for editing",
            )
            .with_format(FileFormat::Doc)
            .with_suggestion("reopen the document without `OpenOptions::retain_source(false)`"));
        };
        // Metadata can be the first edit in a dump. Preserve the same
        // replacement limits as a primary edit on this package.
        Ok(package.edit_metadata_with_options(super::edit_options(
            super::body_transaction_limits_with_source(
                *limits,
                package.source_len() as usize,
                limits.max_snapshot_bytes(),
            ),
        ))?)
    }

    pub(super) fn edit_metadata(
        &self,
        change: Change<'_>,
        limits: &SemanticLimits,
    ) -> Result<WriteCommit> {
        let operations = match change {
            Change::Properties(props) => props.len(),
            Change::RemovePrint | Change::Staged(_) => 1,
        };
        if operations > limits.max_operations() {
            return Err(TransactionError::Limit {
                kind: LimitKind::Operations,
                observed: operations,
                maximum: limits.max_operations(),
            }
            .into());
        }
        let mut edit = self.metadata_edit(limits)?;
        match change {
            Change::Properties(props) => {
                ole_metadata::apply(edit.properties_mut()?, props, FileFormat::Doc)?;
            },
            Change::Staged(properties) => *edit.properties_mut()? = *properties,
            Change::RemovePrint => edit.remove_print_metadata()?,
        }
        let commit = edit.commit()?;
        let changed = commit.diagnostics().changed();
        let (package, patch) = commit.into_parts();
        if changed && self.signature() == super::Signature::Signed {
            return Err(super::signature::refusal(FileFormat::Doc));
        }
        let staged_snapshot_bytes =
            ole_metadata::snapshot_bytes(patch.before_bytes(), patch.after_bytes());
        let (package, patch, snapshot_bytes) =
            if !changed && self.signature() == super::Signature::Signed {
                // The writable probe is an unsigned private package. Rebuild
                // an identity patch over the retained signed owner so replay
                // and the facade have the same physical base. The property-set
                // editor refuses a signed container before it can prove a
                // no-op, so the identity comes from an empty body edit, as it
                // does for a signed body no-op.
                let original = self.original_package_for_noop()?;
                self.preflight_snapshot_bytes(limits.max_snapshot_bytes(), 0)?;
                let (package, patch) = original.edit()?.commit()?.into_parts();
                let canonical_snapshot_bytes = super::patch_snapshot_bytes(&patch);
                (
                    package,
                    StepPatch::Primary(patch),
                    staged_snapshot_bytes.max(canonical_snapshot_bytes),
                )
            } else {
                (package, StepPatch::Metadata(patch), staged_snapshot_bytes)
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
                self.with_package(package)
            } else {
                self.clone()
            },
            patch,
            operations,
            snapshot_bytes,
        })
    }
}

use super::marks_write::section::{layout_error, refused, repeated, state_error};
use super::spec::DOCUMENT_PROPS;
use litchi_doc::section::LayoutField as F;
pub(super) static PREFERENCES: &[F] = &[
    F::TrackRevisions,
    F::GutterAtTop,
    F::BookFoldPrinting,
    F::EmbedFonts,
    F::EmbedSystemFonts,
    F::SaveSubsetFonts,
    F::DisplayBackgroundShape,
    F::RemovePersonalInformation,
    F::RemoveDateAndTime,
    F::PrintFormsData,
    F::CharSpacingControl,
];
use crate::node::Value;
use std::borrow::Cow;

/// Borrow the values cached at open. An unreadable optional property
/// stream must not prevent inspecting the document body.
#[inline(never)]
pub(super) fn value(doc: &Doc, index: usize) -> Option<Value<'_>> {
    if index == 63 {
        return Some(Value::Text(Cow::Borrowed("11")));
    }
    if index >= 64 {
        return None;
    }
    if index >= 59 {
        return super::parts::default_value(doc, index - 46);
    }
    if index >= 48 {
        let n = doc.parsed().layout_value(*PREFERENCES.get(index - 48)?)?;
        return Some(match index {
            58 => Value::Token(
                [
                    "doNotCompress",
                    "compressPunctuation",
                    "compressPunctuationAndJapaneseKana",
                ]
                .get(usize::from(n))?,
            ),
            _ => Value::Bool(n != 0),
        });
    }
    if index >= 38 {
        return None;
    }
    if index >= 25 {
        return super::parts::default_value(doc, index - 25);
    }
    if index >= 22 {
        let grid = &doc.parsed().sections().last()?.page_grid;
        return Some(match index {
            22 => Value::Token(match grid.mode {
                litchi_doc::section::PageGridMode::Disabled => "default",
                litchi_doc::section::PageGridMode::LinesOnly => "lines",
                litchi_doc::section::PageGridMode::CharactersAndLines => "linesAndChars",
                litchi_doc::section::PageGridMode::EnforceCharacterGrid => "snapToChars",
            }),
            23 => Value::Int(grid.line_pitch_twips?.into()),
            _ => Value::Int(grid.character_pitch_adjustment.into()),
        });
    }
    if index >= 18 {
        use litchi_doc::section::LayoutField as F;
        let field = [
            F::MirrorMargins,
            F::AutoHyphenation,
            F::FacingPages,
            F::TabStop,
        ][index - 18];
        let n = doc.parsed().layout_value(field)?;
        return Some(if field == F::TabStop {
            Value::Text(n.to_string().into())
        } else {
            Value::Bool(n != 0)
        });
    }
    let m = doc.0.metadata.as_ref().ok()?;
    let field = match index {
        0 => &m.title,
        1 => &m.author,
        2 => &m.subject,
        3 => return (!m.keywords.is_empty()).then_some(Value::List(Cow::Borrowed(&m.keywords))),
        4 => &m.description,
        5 => &m.last_modified_by,
        6 => &m.category,
        7 => &m.revision,
        8 => return Some(Value::Text(m.created?.to_string().into())),
        9 => return Some(Value::Text(m.modified?.to_string().into())),
        10 => &m.application,
        11 => &m.manager,
        12 => &m.company,
        13 => &m.template,
        14 => return Some(Value::Int(m.page_count?.into())),
        15 => return Some(Value::Int(m.word_count?.into())),
        16 => return Some(Value::Int(m.character_count?.into())),
        17 => return Some(Value::Int(m.editing_time_minutes?.into())),
        _ => return None,
    };
    Some(Value::Text(Cow::Borrowed(field.as_deref()?)))
}

/// Preserve the wire type, including the metadata keyword list.
#[inline(never)]
pub(super) fn replay_value(value: Value<'_>) -> crate::PropValue<'static> {
    use crate::PropValue as P;
    match value {
        Value::Int(n) => P::Int(n),
        Value::Bool(b) => P::Bool(b),
        Value::Text(text) => P::from(text.into_owned()),
        Value::Token(token) => P::from(token),
        Value::List(strings) => P::from(strings.into_owned()),
        _ => P::from(value.to_string()),
    }
}

/// Read cached document settings by the same indices as the node view.
/// A new document supplies the producer and the default layout.
pub(crate) fn replay_document(doc: &Doc) -> (Props<'static>, bool) {
    use crate::Key;
    let mut target = SummaryProperties::new();
    let mut props = Props::new();
    let mut skipped = false;
    let mut default_face = false;
    for (i, spec) in DOCUMENT_PROPS.iter().enumerate() {
        if !spec.access.set || i >= 63 {
            continue;
        }
        if i == 21 {
            match doc
                .parsed()
                .layout_value(litchi_doc::section::LayoutField::TabStop)
            {
                // A new document has 720. Earlier versions stored 0, which
                // gives tabs no width in Word.
                None | Some(0 | 720) => continue,
                Some(1..=32767) => {},
                _ => {
                    skipped = true;
                    continue;
                },
            }
        }
        let Some(v) = value(doc, i) else { continue };
        // The empty template already uses Times New Roman. Keep script
        // overrides when a different base face will set all four slots.
        if let (25..=28, Value::Text(face)) = (i, &v) {
            if face.trim().is_empty() {
                skipped = true;
                continue;
            }
            if !default_face && face == "Times New Roman" {
                continue;
            }
            default_face |= i == 25;
        }
        if i == 37
            && let Value::Text(s) = &v
            && defaults::spacing(&crate::PropValue::from(s.as_ref()), spec.name).is_err()
        {
            skipped = true;
            continue;
        }
        match (i, &v) {
            (10, Value::Text(app)) if app == litchi_core::producer::NAME => continue,
            (52, Value::Bool(true)) | (58, Value::Token("doNotCompress")) => continue,
            (58, Value::Token("compressPunctuationAndJapaneseKana")) => {
                skipped = true;
                continue;
            },
            (54 | 56, Value::Bool(on)) => {
                skipped |= *on;
                continue;
            },
            (48..=51 | 53 | 55 | 57, Value::Bool(false)) => continue,
            (18..=20, Value::Bool(false))
            | (22, Value::Token("default"))
            | (23..=24, Value::Int(0)) => continue,
            _ => {},
        }
        let wire = replay_value(v);
        if i < 18 {
            let name = if i == 10 { "application" } else { spec.name };
            let assignment = Props::new().with(Key::wire(name), wire.reborrow());
            if ole_metadata::apply(&mut target, &assignment, FileFormat::Doc).is_err() {
                skipped = true;
                continue;
            }
        }
        props.push(Key::wire(spec.name), wire);
    }
    (props, skipped)
}

impl Doc {
    pub(super) fn set_document(
        &self,
        target: &crate::TargetArg<'_>,
        props: &Props<'_>,
        limits: &SemanticLimits,
    ) -> Result<Option<WriteCommit>> {
        if ole_metadata::is_target(target) {
            return self
                .edit_metadata(Change::Properties(props), limits)
                .map(Some);
        }
        if !target
            .path()
            .is_some_and(|p| p.path().is_absolute() && p.path().steps().is_empty())
        {
            return Ok(None);
        }
        let root = Root::parse(props)?;
        let Some(key) = root.layout_key else {
            return self.root_metadata(props, &root.mapped, limits).map(Some);
        };
        let mut group = Settings::new(self, *limits);
        group.stage_document(&root, props)?;
        let layout = group.commit().map_err(|e| state_error(e, key))?;
        let mapped = root.mapped;
        if mapped.is_empty() {
            return Ok(Some(layout));
        }

        // No intermediate version escapes the operation. Bound the two
        // staged patches together, then retain just the original and final
        // images. A signed no-op can have a primary patch for both steps.
        let remaining = limits
            .max_snapshot_bytes()
            .saturating_sub(layout.snapshot_bytes);
        let result =
            layout
                .after
                .root_metadata(props, &mapped, &limits.with_snapshot_budget(remaining))?;
        combine(layout, result).map(Some)
    }

    #[inline(never)]
    fn root_metadata(
        &self,
        props: &Props<'_>,
        mapped: &Props<'_>,
        limits: &SemanticLimits,
    ) -> Result<WriteCommit> {
        self.edit_metadata(Change::Properties(mapped), limits)
            .map_err(|e| {
                let Some((first, _)) = mapped.iter().next() else {
                    return e;
                };
                let name = e.property_wire().unwrap_or(first.as_str());
                let name = if name == "application" {
                    "extended.application"
                } else {
                    name
                };
                let Some((key, value)) = props
                    .iter()
                    .find(|(k, _)| k.as_str().eq_ignore_ascii_case(name))
                else {
                    return e;
                };
                if e.code() == Code::InvalidValue
                    && let Some(text) = value.as_text()
                {
                    if matches!(name, "created" | "modified")
                        && litchi_core::metadata::Timestamp::parse_exact(text).is_some()
                    {
                        return refused(
                            key.as_str(),
                            "the timestamp cannot be represented exactly as a DOC file time",
                        );
                    }
                    if !text.contains('\0')
                        && !matches!(name, "created" | "modified" | "revisionNumber")
                    {
                        return refused(
                            key.as_str(),
                            "the DOC property set cannot store this text",
                        );
                    }
                }
                state_error(e, key.as_str())
            })
    }
}

use litchi_doc::{body_text::SectionValue as V, package::edit::DocumentSettings};

pub(super) fn setting_name(name: &str) -> &str {
    if name.eq_ignore_ascii_case("trackChanges") {
        "trackRevisions"
    } else {
        name
    }
}

struct Root<'a> {
    recalc: Option<&'a str>,
    defaults: Props<'a>,
    settings: DocumentSettings,
    grid: Vec<V>,
    mapped: Props<'a>,
    layout_key: Option<&'a str>,
    grid_key: Option<&'a str>,
}

impl<'a> Root<'a> {
    fn parse(props: &'a Props<'_>) -> Result<Self> {
        use super::marks_write::{boolean, int, invalid, token, unsigned_twips};
        use litchi_doc::section::PageGridMode as Grid;
        let mut settings = DocumentSettings::default();
        let mut recalc = None;
        let mut defaults = Props::new();
        let mut page = Props::new();
        let mut grid = Vec::new();
        let mut first = [None; DOCUMENT_PROPS.len()];
        let mut mapped = Props::new();
        let mut layout_key = None;
        let mut grid_key = None;
        for (key, v) in props.iter() {
            let name = key.as_str();
            let resolved = setting_name(name);
            if name.eq_ignore_ascii_case("updateFields")
                || name.eq_ignore_ascii_case("updateFieldsOnOpen")
            {
                boolean(v, name)?;
                return Err(refused(
                    name,
                    "DOC has no document-wide update-fields-on-open flag",
                ));
            }
            let Some((index, spec)) = DOCUMENT_PROPS
                .iter()
                .enumerate()
                .find(|(_, p)| p.access.set && p.name.eq_ignore_ascii_case(resolved))
            else {
                return Err(refused(name, "unknown or read-only DOC document property"));
            };
            if index >= 63 {
                if first[index].replace(v).is_some() {
                    return Err(invalid("repeated document preference", name));
                }
                if index == 63 {
                    match v.to_string().trim() {
                        "11" => {},
                        "12" | "14" | "15" => {
                            return Err(refused(
                                name,
                                "DOC supports only Word 2003 compatibility mode (11)",
                            ));
                        },
                        _ => {
                            return Err(invalid(
                                "compatibility mode must be 11, 12, 14 or 15",
                                name,
                            ));
                        },
                    }
                } else {
                    token(v, spec.ty, name)?;
                    recalc = Some(name);
                }
                layout_key.get_or_insert(name);
                continue;
            }
            if (25..38).contains(&index) || index >= 59 {
                defaults.push(key.reborrow(), v.reborrow());
                layout_key.get_or_insert(name);
                continue;
            }
            if (38..48).contains(&index) {
                if first[index].replace(v).is_some() {
                    return Err(invalid("repeated page layout property", name));
                }
                page.push(key.reborrow(), v.reborrow());
                grid_key.get_or_insert(name);
                layout_key.get_or_insert(name);
                continue;
            }
            if index >= 48 {
                if first[index].replace(v).is_some() {
                    return Err(invalid("repeated document preference", name));
                }
                layout_key.get_or_insert(name);
                match index {
                    48 => settings.track_revisions = Some(boolean(v, name)?),
                    49 => settings.gutter_at_top = Some(boolean(v, name)?),
                    50 => settings.book_fold_printing = Some(boolean(v, name)?),
                    51 => settings.embed_fonts = Some(boolean(v, name)?),
                    52 => settings.embed_system_fonts = Some(boolean(v, name)?),
                    53 => settings.save_subset_fonts = Some(boolean(v, name)?),
                    54 => settings.display_background_shape = Some(boolean(v, name)?),
                    55 => settings.remove_personal_information = Some(boolean(v, name)?),
                    56 => settings.remove_date_and_time = Some(boolean(v, name)?),
                    57 => settings.print_forms_data = Some(boolean(v, name)?),

                    _ => {
                        settings.char_spacing_control = Some(match token(v, spec.ty, name)? {
                            "doNotCompress" => 0,
                            "compressPunctuation" => 1,
                            _ => 2,
                        })
                    },
                }
                continue;
            }
            if repeated(&mut first[index], name, v, spec.ty)? {
                continue;
            }
            if index >= 18 {
                layout_key.get_or_insert(name);
            }
            if index >= 22 {
                grid_key.get_or_insert(name);
            }
            let key = name;
            match index {
                18 => settings.mirror_margins = Some(boolean(v, key)?),
                19 => settings.auto_hyphenation = Some(boolean(v, key)?),
                20 => settings.facing_pages = Some(boolean(v, key)?),
                21 => {
                    let interval = v
                        .to_string()
                        .parse::<u16>()
                        .ok()
                        .or_else(|| unsigned_twips(v, key).ok())
                        .filter(|&n| n <= 32767)
                        .ok_or_else(|| {
                            invalid("the DOC tab interval must be 0 through 32767 twips", key)
                        })?;
                    settings.default_tab_stop = Some(interval);
                },
                22 => grid.push(V::GridMode(match token(v, spec.ty, key)? {
                    "lines" => Grid::LinesOnly,
                    "linesAndChars" => Grid::CharactersAndLines,
                    "snapToChars" => Grid::EnforceCharacterGrid,
                    _ => Grid::Disabled,
                })),
                23 | 24 => {
                    let (min, max, message) = if index == 23 {
                        (
                            1,
                            31680,
                            "the DOC grid line pitch must be 1 through 31680 twips",
                        )
                    } else {
                        (
                            -670925,
                            6488064,
                            "the DOC grid character spacing must be -670925 through 6488064",
                        )
                    };
                    // DOCX permits a positive signed integer for the pitch
                    // and any signed integer for character spacing.
                    let n = int(v, key)
                        .ok()
                        .and_then(|n| i32::try_from(n).ok())
                        .filter(|&n| index != 23 || n > 0)
                        .ok_or_else(|| invalid(message, key))?;
                    if !(min..=max).contains(&n) {
                        return Err(refused(key, message));
                    }
                    grid.push(if index == 23 {
                        V::GridLinePitch(n as u16)
                    } else {
                        V::GridCharSpace(n)
                    });
                },
                _ => mapped.push(
                    crate::Key::wire(if index == 10 {
                        "application"
                    } else {
                        spec.name
                    }),
                    v.reborrow(),
                ),
            }
        }

        if !page.is_empty() {
            grid.extend(super::marks_write::section_values(
                &page,
                Default::default(),
                None,
                None,
            )?);
        }
        Ok(Self {
            recalc,
            defaults,
            settings,
            grid,
            mapped,
            layout_key,
            grid_key,
        })
    }
}

fn combine(layout: WriteCommit, mut result: WriteCommit) -> Result<WriteCommit> {
    if let (StepPatch::Primary(first), StepPatch::Metadata(last)) = (&layout.patch, result.patch) {
        let patch = last.after_document_edit(first)?;
        result.snapshot_bytes =
            ole_metadata::snapshot_bytes(patch.before_bytes(), patch.after_bytes());
        result.patch = StepPatch::Metadata(patch);
        result.before = layout.before;
        result.operations = layout.operations;
        Ok(result)
    } else {
        Ok(layout)
    }
}

impl Doc {
    pub(crate) fn read_properties(
        &self,
        data: &mut Metadata,
        custom: &mut properties::Custom,
    ) -> Result<()> {
        if let super::DocSource::Retained(package) = &self.0.source {
            properties::ole(data, custom, &package.shared_source())?;
            self.check_source()?;
        }
        Ok(())
    }
}
