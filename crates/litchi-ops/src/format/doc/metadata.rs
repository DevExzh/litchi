//! DOC property sets at `/metadata` and printer removal at `/metadata/print`.

use litchi_core::{FileFormat, Metadata};
use std::mem::size_of;

use super::{Doc, StepPatch, WriteCommit};
use crate::Props;
use crate::error::{Code, Error, Result};
use crate::format::ole_metadata;
use crate::transaction::{Error as TransactionError, LimitKind, SemanticLimits};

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
    RemovePrint,
}

impl Doc {
    pub(super) fn edit_metadata(
        &self,
        change: Change<'_>,
        limits: &SemanticLimits,
    ) -> Result<WriteCommit> {
        let operations = match change {
            Change::Properties(props) => props.len(),
            Change::RemovePrint => 1,
        };
        if operations > limits.max_operations() {
            return Err(TransactionError::Limit {
                kind: LimitKind::Operations,
                observed: operations,
                maximum: limits.max_operations(),
            }
            .into());
        }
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
        let mut edit = package.edit_metadata()?;
        match change {
            Change::Properties(props) => {
                ole_metadata::apply(edit.properties_mut()?, props, FileFormat::Doc)?;
            },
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

use super::marks_write::section::{layout_error, refused, state_error};
use super::spec::DOCUMENT_PROPS;
use crate::node::Value;
use std::borrow::Cow;

/// Borrow the values cached at open. An unreadable optional property
/// stream must not prevent inspecting the document body.
pub(super) fn value(doc: &Doc, index: usize) -> Option<Value<'_>> {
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
        use super::marks_write::{boolean, int, token, unsigned_twips};
        use litchi_doc::{body_text::SectionValue as V, section::PageGridMode as Grid};
        let mut settings = litchi_doc::package::edit::DocumentSettings::default();
        let mut grid = Vec::new();
        let mut seen = 0u32;
        let mut mapped = Props::new();
        let mut layout_key = None;
        let mut grid_key = None;
        for (key, v) in props.iter() {
            let name = key.as_str();
            let Some((index, spec)) = DOCUMENT_PROPS
                .iter()
                .enumerate()
                .find(|(_, p)| p.access.set && p.name.eq_ignore_ascii_case(name))
            else {
                return Err(Error::new(
                    Code::UnsupportedProperty,
                    "unknown or read-only DOC document property",
                )
                .with_property_wire(name.to_owned())
                .with_format(FileFormat::Doc));
            };
            if seen & (1 << index) != 0 {
                return Err(Error::new(
                    Code::UnsupportedProperty,
                    "duplicate DOC document property",
                )
                .with_property_wire(name.to_owned())
                .with_format(FileFormat::Doc));
            }
            seen |= 1 << index;
            if index >= 18 {
                layout_key.get_or_insert(name);
            }
            if index >= 22 {
                grid_key.get_or_insert(name);
            }
            let key = name;
            let bad = || {
                Error::new(Code::InvalidValue, "invalid DOC setting")
                    .with_property_wire(key)
                    .with_format(FileFormat::Doc)
            };
            match index {
                18 => settings.mirror_margins = Some(boolean(v, key)?),
                19 => settings.auto_hyphenation = Some(boolean(v, key)?),
                20 => settings.facing_pages = Some(boolean(v, key)?),
                21 => {
                    let interval = match v.to_string().parse::<u16>() {
                        Ok(n) => n,
                        Err(_) => unsigned_twips(v, key)?,
                    };
                    if interval > 32767 {
                        return Err(bad());
                    }
                    settings.default_tab_stop = Some(interval);
                },
                22 => grid.push(V::GridMode(match token(v, spec.ty, key)? {
                    "lines" => Grid::LinesOnly,
                    "linesAndChars" => Grid::CharactersAndLines,
                    "snapToChars" => Grid::EnforceCharacterGrid,
                    _ => Grid::Disabled,
                })),
                23 => {
                    let pitch = int(v, key)?;
                    if !(1..=31680).contains(&pitch) {
                        return Err(bad());
                    }
                    grid.push(V::GridLinePitch(pitch as u16));
                },
                24 => {
                    let space = int(v, key)?;
                    if !(-670925..=6488064).contains(&space) {
                        return Err(bad());
                    }
                    grid.push(V::GridCharSpace(space as i32));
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
        let Some(key) = layout_key else {
            return self.root_metadata(props, &mapped, limits).map(Some);
        };
        let mut edit = self.native_edit(limits).map_err(|e| state_error(e, key))?;
        if settings != Default::default() {
            edit.set_document_settings(settings)
                .map_err(|e| layout_error(e, props, key))?;
        }
        if let Some(name) = grid_key {
            let position = self
                .parsed()
                .sections()
                .len()
                .checked_sub(1)
                .ok_or_else(|| refused(name, "the DOC has no final section"))?;
            edit.set_section_values(litchi_core::Position::new(position), &grid)
                .map_err(|e| layout_error(e, props, name))?;
        }
        let layout = self
            .publish(edit, props.len(), limits)
            .map_err(|e| state_error(e, key))?;
        if mapped.is_empty() {
            return Ok(Some(layout));
        }

        // No intermediate version escapes the operation. Bound the two
        // staged patches together, then retain just the original and final
        // images. A signed no-op can have a primary patch for both steps.
        let remaining = limits
            .max_snapshot_bytes()
            .saturating_sub(layout.snapshot_bytes);
        let mut result =
            layout
                .after
                .root_metadata(props, &mapped, &limits.with_snapshot_budget(remaining))?;
        if let (StepPatch::Primary(first), StepPatch::Metadata(last)) =
            (&layout.patch, result.patch)
        {
            let patch = last.after_document_edit(first)?;
            result.snapshot_bytes =
                ole_metadata::snapshot_bytes(patch.before_bytes(), patch.after_bytes());
            result.patch = StepPatch::Metadata(patch);
            result.before = layout.before;
            result.operations = props.len();
            Ok(Some(result))
        } else {
            Ok(Some(layout))
        }
    }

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
