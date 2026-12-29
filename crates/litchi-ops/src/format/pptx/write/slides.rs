//! Slide metadata dispatch through the existing native transaction family.
use super::{
    Commit, Editable, Pptx, Proof, allocation, bound, error, native_error, native_snapshot_budget,
    opened_edit_options, source_edit_options, validate_text,
};
use crate::format::pptx::Nav;
use crate::format::pptx::node::Item;
use crate::format::pptx::spec::{Kind, SLIDE_WRITE_TABLE, SlideProperty};
use crate::registry::Operation;
use crate::target::TargetArg;
use crate::transaction::{LimitKind, SemanticLimits};
use crate::value::Scalar;
use crate::{Code, Props, Result};
use litchi_core::Position;
use std::collections::HashSet;
use std::sync::Arc;

pub(super) fn accepts(target: &TargetArg<'_>, props: &Props<'_>) -> bool {
    super::request::target_kind(target) == Some(Kind::Slide)
        || props.iter().any(|(key, _)| {
            key.as_str().eq_ignore_ascii_case("name") || key.as_str().eq_ignore_ascii_case("hidden")
        })
}

impl Pptx {
    pub(super) fn set_slide_properties(
        &self,
        target: TargetArg<'_>,
        props: &Props<'_>,
        limits: &SemanticLimits,
    ) -> Result<Commit> {
        let mut background = None;
        let mut advance = super::super::advance::Advance::default();
        let mut name = None;
        let mut hidden = None;
        // The layout retargets the slide's layout relationship.
        let mut layout = None;
        let mut layout_key = "layout";
        // `Some(None)` removes the slide's direct transition.
        let mut transition: Option<Option<litchi_pptx::transition::Transition>> = None;
        let mut properties = [false; super::super::spec::SLIDE_WRITE_COUNT];
        for (key, value) in props.iter() {
            let (index, entry) = SLIDE_WRITE_TABLE
                .resolve(key.as_str())
                .map_err(|error| error.with_property_wire(key.as_str().to_owned()))?;
            if std::mem::replace(&mut properties[index], true) {
                return Err(error(
                    Code::InvalidArgument,
                    "a slide property was assigned more than once",
                )
                .with_property_wire(entry.spec.name));
            }
            if entry.spec.name == "advanceTime"
                && value
                    .as_text()
                    .is_some_and(|s| s.trim().eq_ignore_ascii_case("none"))
            {
                advance.assign(SlideProperty::AdvanceTime, None);
                continue;
            }
            let prepared = entry.prepare(Operation::Set, value, |setter, value| {
                match setter {
                    SlideProperty::Name => {
                        let value = match value {
                            Some(Scalar::Text(value)) => value,
                            None => "",
                            _ => unreachable!("slide name coercion"),
                        };
                        bound(
                            LimitKind::StagedBytes,
                            value.len(),
                            limits.max_staged_bytes(),
                        )?;
                        validate_text(value).map_err(|error| error.with_property_wire("name"))?;
                        let mut owned = String::new();
                        owned.try_reserve_exact(value.len()).map_err(allocation)?;
                        owned.push_str(value);
                        name = Some(owned);
                    },
                    SlideProperty::Hidden => {
                        let Some(Scalar::Bool(value)) = value else {
                            unreachable!("slide visibility coercion")
                        };
                        hidden = Some(value);
                    },
                    SlideProperty::Background => super::super::background::assign(
                        &mut background,
                        entry.spec.name,
                        value,
                        limits,
                    )?,
                    SlideProperty::AdvanceClick | SlideProperty::AdvanceTime => {
                        advance.assign(setter, value)
                    },
                    SlideProperty::Transition => {
                        transition = Some(super::transition::assignment(value)?);
                    },
                    SlideProperty::Layout => {
                        let Some(Scalar::Text(value)) = value else {
                            unreachable!("slide layout coercion")
                        };
                        bound(
                            LimitKind::StagedBytes,
                            value.len(),
                            limits.max_staged_bytes(),
                        )?;
                        let mut owned = String::new();
                        owned.try_reserve_exact(value.len()).map_err(allocation)?;
                        owned.push_str(value);
                        layout = Some(owned);
                        layout_key = key.as_str();
                    },
                    SlideProperty::Notes => {
                        return Err(error(
                            Code::UnsupportedProperty,
                            "notes can only be written on a slide path",
                        )
                        .with_property_wire("notes"));
                    },
                    SlideProperty::Title | SlideProperty::Text => {
                        unreachable!("the title and text shorthand is add only")
                    },
                }
                Ok(())
            });
            prepared.map_err(|e| e.with_property_wire(key.as_str()))?;
        }
        if advance.assigned() && matches!(transition, Some(None)) {
            return Err(error(
                Code::InvalidValue,
                "cannot clear the transition and assign its timing together",
            ));
        }
        let mut targets = Vec::new();
        let mut seen = HashSet::new();
        let charge = name
            .as_ref()
            .map_or(0, String::len)
            .saturating_add(size_of::<usize>() + size_of::<Option<bool>>())
            .saturating_add(if transition.is_some() || advance.assigned() {
                size_of::<litchi_pptx::transition::Transition>()
            } else {
                0
            })
            .saturating_add(layout.as_ref().map_or(0, String::len));
        let metadata = name.is_some() || hidden.is_some();
        let mut append = |node: crate::format::pptx::Node<'_>| -> Result<()> {
            let Item::Slide(slide) = node.item() else {
                return Err(error(
                    Code::UnsupportedCapability,
                    "slide properties require slide targets",
                ));
            };
            if seen.contains(&slide.position) {
                return Ok(());
            }
            let count = targets.len().saturating_add(1);
            bound(
                LimitKind::ExpandedTargets,
                count,
                limits.max_expanded_targets(),
            )?;
            bound(
                LimitKind::StagedBytes,
                count.saturating_mul(charge),
                limits.max_staged_bytes(),
            )?;
            targets.try_reserve(1).map_err(allocation)?;
            seen.try_reserve(1).map_err(allocation)?;
            let value = if advance.assigned() {
                let effect = match &transition {
                    Some(value) => value.clone(),
                    None => slide.facts(self)?.transition.clone(),
                };
                Some(advance.apply(effect))
            } else {
                transition.clone()
            };
            targets.push((Position::new(slide.position as usize), value));
            seen.insert(slide.position);
            Ok(())
        };
        let nav = Nav::new(self);
        if let Some(path) = target.path() {
            append(crate::path::resolve::get(&nav, path)?)?;
        } else if let Some(query) = target.query() {
            let walk = crate::query::run(nav, query)?;
            if !walk.plan().diagnostics().is_empty() {
                return Err(error(
                    Code::InvalidSelector,
                    "mutation selector contains an unsupported predicate",
                ));
            }
            for node in walk {
                append(node?)?;
            }
        } else {
            return Err(error(Code::InvalidArgument, "mutation target is empty"));
        }
        if targets.is_empty() {
            return Err(error(
                Code::ZeroMatches,
                "mutation selector matched no element",
            ));
        }
        let source = self.editable_owner_for_write()?;
        // A layout change edits the slide's relationships, which the
        // source-backed slide edit does not stage: a source owner is promoted.
        let promoted = match &source {
            Editable::Source(_) if layout.is_some() || background.is_some() => {
                Some(Editable::Eager(self.eager_base(&source)?))
            },
            _ => None,
        };
        let owner = promoted.as_ref().unwrap_or(&source);
        let native_limit = native_snapshot_budget(limits);
        let transition_error = |e| advance.edit_error(e, transition.is_some());
        let (target, proof, changed) = match owner {
            Editable::Source(package) => {
                let mut edit = package
                    .edit_with_options(source_edit_options(native_limit))
                    .map_err(native_error)?;
                for (position, value) in &targets {
                    if metadata {
                        edit.set_slide_properties(*position, name.as_deref(), hidden)?;
                    }
                    if let Some(value) = value {
                        edit.set_slide_transition(*position, value.as_ref())
                            .map_err(transition_error)?;
                    }
                }
                let (target, patch) = edit.commit()?.into_parts();
                let changed = !patch.is_noop();
                (Editable::Source(target), Proof::Source(patch), changed)
            },
            Editable::Eager(package) => {
                let mut edit = package
                    .edit_with_options(opened_edit_options(native_limit))
                    .map_err(native_error)?;
                for (position, value) in &targets {
                    if metadata {
                        edit.set_slide_properties(*position, name.as_deref(), hidden)?;
                    }
                    if let Some(value) = value {
                        edit.set_slide_transition(*position, value.as_ref())
                            .map_err(transition_error)?;
                    }
                    if let Some(layout) = &layout {
                        edit.set_slide_layout(*position, layout)
                            .map_err(|e| self.layout_error(e, layout_key))?;
                    }
                }
                if let Some(bg) = &background {
                    let positions = targets.iter().map(|(pos, _)| *pos).collect::<Vec<_>>();
                    edit.set_slide_backgrounds(&positions, bg)
                        .map_err(|e| super::super::background::edit_error(bg, e))?;
                }
                let (target, patch) = if layout.is_some() || background.is_some() {
                    edit.commit()
                } else {
                    self.commit_splice(edit)
                }?
                .into_parts();
                let changed = !patch.is_noop();
                (
                    Editable::Eager(Arc::new(target)),
                    Proof::Eager(patch),
                    changed,
                )
            },
        };
        let after = if changed {
            match &target {
                Editable::Source(package) => self.adopt_source(package.clone())?,
                Editable::Eager(package) => self.adopt_eager(Arc::clone(package)),
            }
        } else {
            self.clone()
        };
        Ok(Commit::new(after, source, target, proof, targets.len()))
    }
}
