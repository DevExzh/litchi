//! Add from a path in the current presentation. Resolve the old position
//! before any insertion, then assign properties only on the new identity.
use super::node::Item;
use super::spec::{Kind, SLIDE_WRITE_COUNT, SLIDE_WRITE_TABLE, SlideProperty};
use super::stacking::numbered;
use super::structure::{bound, error};
use super::write::Commit;
use super::{Nav, Pptx, steps};
use crate::batch::BatchItem;
use crate::path::navigate::ElementKind as _;
use crate::path::resolve::get;
use crate::registry::Operation;
use crate::transaction::{LimitKind, SemanticLimits};
use crate::value::Scalar;
use crate::{Code, IntoTarget, Key, NewNode, PathArg, Placement, Props, Result};
use litchi_core::selector::{Path, Predicate};

fn slide_path(index: usize) -> Path<'static> {
    Path::from_steps([numbered("slide", index)])
}

impl Pptx {
    fn copy_slides(
        &self,
        position: usize,
        copies: &[usize],
        props: &mut Props<'_>,
        limits: &SemanticLimits,
    ) -> Result<Commit> {
        let source = self.editable_owner_for_write()?;
        let mut edit = self.native_edit(&source, limits)?;
        edit.duplicate_slides(position, copies)?;
        // Placeholder text uses the same add shorthand as a new slide.
        let mut seen = [false; SLIDE_WRITE_COUNT];
        let mut rest = Props::new();
        for (key, value) in std::mem::take(props) {
            let name = key.as_str();
            let (index, entry) = SLIDE_WRITE_TABLE
                .resolve(name)
                .map_err(|e| e.with_property_wire(name))?;
            if std::mem::replace(&mut seen[index], true) {
                return Err(error(
                    Code::InvalidArgument,
                    "a slide property was assigned more than once",
                )
                .with_property_wire(name));
            }
            let operation = match entry.spec.name {
                "title" | "text" => Operation::Add,
                "notes" => Operation::Set,
                _ => {
                    rest.push(key, value);
                    continue;
                },
            };
            entry
                .prepare(operation, &value, |field, value| {
                    let text = match value {
                        Some(Scalar::Text(s)) => s,
                        None => "",
                        _ => unreachable!("slide text coercion"),
                    };
                    bound(
                        LimitKind::StagedBytes,
                        text.len(),
                        limits.max_staged_bytes(),
                    )?;
                    match field {
                        SlideProperty::Title => {
                            edit.put_placeholder_text(
                                position,
                                litchi_pptx::PlaceholderKind::Title,
                                None,
                                text,
                            )?;
                        },
                        SlideProperty::Text => {
                            edit.put_placeholder_text(
                                position,
                                litchi_pptx::PlaceholderKind::Body,
                                Some(1),
                                text,
                            )?;
                        },
                        SlideProperty::Notes => {
                            edit.set_notes_text(position, text)?;
                        },
                        _ => unreachable!("text fields only"),
                    }
                    Ok(())
                })
                .map_err(|e| e.with_property_wire(name))?;
        }
        *props = rest;
        self.commit_native(source, edit)
    }

    pub(super) fn copy_element(
        &self,
        parent: PathArg<'_>,
        node: &NewNode<'_>,
        from: &str,
        limits: &SemanticLimits,
    ) -> Result<(Commit, Path<'static>)> {
        bound(LimitKind::ExpandedTargets, 1, limits.max_expanded_targets())?;
        let nav = Nav::new(self);
        let path = PathArg::parse(from)?;
        let selected = get(&nav, &path)?;
        let destination = get(&nav, &parent)?;
        let mut props = Props::from_props(node.props())?;
        let (mut commit, mut path, drawing) = match (selected.item(), destination.item()) {
            (Item::Slide(slide), Item::Presentation) => {
                let position = self.slide_placement(node.placement())?;
                (
                    self.copy_slides(position, &[slide.position as usize], &mut props, limits)?,
                    slide_path(position),
                    None,
                )
            },
            (Item::Tree(tree), Item::Slide(slide))
                if super::stacking::supported(tree.kind)
                    && tree.handle.parent().is_none()
                    && tree.slide_position().is_some() =>
            {
                if !matches!(node.placement(), None | Some(Placement::End)) {
                    return Err(error(
                        Code::UnsupportedCapability,
                        "use zorder to position a copied PPTX drawing",
                    ));
                }
                let from = tree.slide_position().expect("slide drawing") as usize;
                let to = slide.position as usize;
                let source = self.editable_owner_for_write()?;
                let mut edit = self.native_edit(&source, limits)?;
                let id = edit.duplicate_drawing(from, tree.handle.position().get(), to)?;
                let commit = self.commit_native(source, edit)?;
                // PowerPoint offsets a paste on the same slide by 12 points.
                if from == to
                    && let Some(bounds) = tree.handle.view().bounds()
                {
                    for (key, coordinate) in [("x", bounds.x()), ("y", bounds.y())] {
                        if !props.iter().any(|(k, _)| k.eq_ignore_ascii_case(key)) {
                            props.push(
                                Key::wire(key),
                                format!("{}emu", coordinate.saturating_add(152_400)),
                            );
                        }
                    }
                }
                let path = commit.after.copied_drawing(to, tree.kind, id)?;
                (commit, path, Some((to, tree.kind, id)))
            },
            _ => {
                return Err(error(
                    Code::UnsupportedType,
                    "copy a PPTX slide under / or a top-level drawing under a slide",
                ));
            },
        };
        if !props.is_empty() {
            let budget = limits
                .max_snapshot_bytes()
                .saturating_sub(commit.snapshot_bytes());
            let next = commit.after.set_with_limits(
                (&path).into_target()?,
                &props,
                &limits.with_snapshot_budget(budget),
            )?;
            if !next.proof.is_noop() {
                commit = commit.then(next);
                if let Some((to, kind, id)) = drawing {
                    path = commit.after.copied_drawing(to, kind, id)?;
                }
            }
        }
        Ok((commit, path))
    }

    fn copied_drawing(&self, slide: usize, kind: Kind, id: u32) -> Result<Path<'static>> {
        let missing = || {
            error(
                Code::UnsupportedCapability,
                "the copied drawing has no address on this slide",
            )
        };
        let scene = self.slide_scene(slide)?.ok_or_else(missing)?;
        let n = scene
            .roots()
            .filter(|h| steps::tree_kind(h) == Some(kind))
            .position(|h| h.view().id() == Some(id))
            .ok_or_else(missing)?;
        Ok(Path::from_steps([
            numbered("slide", slide),
            numbered(kind.name(), n),
        ]))
    }

    pub(super) fn append_copies(
        &self,
        items: &[BatchItem<'_>],
        limits: &SemanticLimits,
    ) -> Option<(Commit, Vec<Option<Box<Path<'static>>>>)> {
        let count = self.slides_in_catalog().ok()?;
        let mut copies = Vec::with_capacity(items.len());
        let mut paths = Vec::with_capacity(items.len());
        for item in items {
            let path = PathArg::parse(item.from.as_deref()?).ok()?;
            let [slide] = path.path().steps() else {
                return None;
            };
            let [Predicate::Index(n)] = slide.predicates() else {
                return None;
            };
            if !path.path().is_absolute() || slide.name() != "slide" {
                return None;
            }
            let index = n.get();
            copies.push(if index < count {
                index
            } else {
                *copies.get(index - count)?
            });
            paths.push(Some(Box::new(slide_path(count + paths.len()))));
        }
        self.check_source_for_write().ok()?;
        let commit = self
            .copy_slides(count, &copies, &mut Props::new(), limits)
            .ok()?;
        self.check_source().ok()?;
        Some((commit, paths))
    }
}
