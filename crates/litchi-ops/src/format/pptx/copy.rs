//! Add from a path in the current presentation. Resolve the old position
//! before any insertion, then assign properties only on the new identity.
use super::node::Item;
use super::spec::{Kind, SHAPE_WRITE_TABLE, SLIDE_WRITE_COUNT, SLIDE_WRITE_TABLE, SlideProperty};
use super::stacking::numbered;
use super::structure::{bound, error};
use super::write::{Commit, Proof};
use super::{Editable, PptxOwner};
use super::{Nav, Pptx, steps};
use crate::batch::BatchItem;
use crate::path::navigate::ElementKind as _;
use crate::path::resolve::get;
use crate::registry::Operation;
use crate::transaction::{LimitKind, SemanticLimits};
use crate::value::Scalar;
use crate::{Code, IntoTarget, NewNode, PathArg, Placement, Props, Result};
use litchi_core::selector::{Path, Predicate};

fn slide_path(index: usize) -> Path<'static> {
    Path::from_steps([numbered("slide", index)])
}

impl Pptx {
    fn selected_copy(
        &self,
        source: &Editable,
        from: usize,
        to: usize,
        drawing: Option<(usize, [Option<i64>; 4])>,
        limits: &SemanticLimits,
    ) -> Option<(Commit, u32)> {
        let Editable::Source(package) = source else {
            return None;
        };
        // The complete native editor handles overlays and OPC structures
        // that cannot be published by a source topology plan.
        let (target, id, bytes) = package
            .copy_selected(from, to, drawing, limits.max_snapshot_bytes())
            .ok()??;
        let after = self.adopt_owner(PptxOwner::Source(target), false);
        let target = after.editable_owner().ok()?;
        Some((
            Commit::new(after, source.clone(), target, Proof::Copied(bytes), 1),
            id,
        ))
    }

    fn copy_slides(
        &self,
        position: usize,
        copies: &[usize],
        props: &mut Props<'_>,
        limits: &SemanticLimits,
    ) -> Result<Commit> {
        let source = self.editable_owner_for_write()?;
        if let [from] = copies
            && props.is_empty()
            && let Some((copy, _)) = self.selected_copy(&source, *from, position, None, limits)
        {
            return Ok(copy);
        }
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
                let mut axes = [None; 4];
                let mut names = [None; 4];
                let mut rest = Props::new();
                for (key, value) in node.props().iter() {
                    let Some((_, entry)) = SHAPE_WRITE_TABLE.lookup(key.as_str()) else {
                        rest.push(key.reborrow(), value.reborrow());
                        continue;
                    };
                    let axis = match entry.spec.name {
                        "x" => 0,
                        "y" => 1,
                        "width" if tree.kind == Kind::Shape => 2,
                        "height" if tree.kind == Kind::Shape => 3,
                        _ => {
                            rest.push(key.reborrow(), value.reborrow());
                            continue;
                        },
                    };
                    if names[axis].replace(key.as_str()).is_some() {
                        return Err(error(
                            Code::InvalidArgument,
                            "a drawing coordinate was assigned more than once",
                        )
                        .with_property_wire(key.as_str()));
                    }
                    axes[axis] = entry
                        .prepare(Operation::Set, value, |_, scalar| {
                            let Some(Scalar::Length(length)) = scalar else {
                                unreachable!("geometry coercion")
                            };
                            Ok(Some(length.emu()))
                        })
                        .map_err(|e| e.with_property_wire(key.as_str()))?;
                }
                props = rest;
                let (commit, id) = if let Some(copy) = self.selected_copy(
                    &source,
                    from,
                    to,
                    Some((tree.handle.position().get(), axes)),
                    limits,
                ) {
                    copy
                } else {
                    let mut edit = self.native_edit(&source, limits)?;
                    let id = edit
                        .duplicate_drawing_at(from, tree.handle.position().get(), to, axes)
                        .map_err(|e| {
                            if let Some(r) = e.refusal()
                                && let Some(axis) = ["x", "y", "width", "height"]
                                    .iter()
                                    .position(|&key| r.operation() == key)
                                && let Some(key) = names[axis]
                            {
                                return error(Code::UnsupportedProperty, r.reason())
                                    .with_property_wire(key);
                            }
                            super::write::native_error(e)
                        })?;
                    (self.commit_native(source, edit)?, id)
                };
                let path = commit.after.copied_drawing(to, tree.kind, id)?;
                (commit, path, Some((to, tree.kind, id)))
            },
            (Item::Tree(_) | Item::Equation(_), Item::Slide(_)) => {
                return Err(crate::Error::new(
                    Code::UnsupportedType,
                    format!(
                        "PPTX cannot copy this {} independently",
                        selected.type_name()
                    ),
                ));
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
        let paired = items.get(1)?.from.is_none();
        let position = items[0].index.map_or(count, |i| i as usize);
        if position > count || paired && items[0].index.is_some() {
            return None;
        }
        let mut copies = Vec::new();
        let mut names = Vec::new();
        let mut edits = Vec::new();
        let mut paths = Vec::with_capacity(items.len());
        for group in items.chunks(if paired { 2 } else { 1 }) {
            let item = &group[0];
            if item.index != items[0].index {
                return None;
            }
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
            let k = copies.len();
            let at = if item.index.is_some() {
                position
            } else {
                count + k
            };
            let start = position;
            let index = if n.get() < start {
                n.get()
            } else if n.get() >= start + k {
                n.get() - k
            } else {
                // Earlier copies may already have been edited. Let ordinary
                // dispatch observe those revisions instead of guessing.
                if paired || names.iter().any(Option::is_some) {
                    return None;
                }
                let copied = n.get() - start;
                *copies.get(if item.index.is_some() {
                    k - 1 - copied
                } else {
                    copied
                })?
            };
            if index >= count {
                return None;
            }
            let name = match item.props.as_ref().and_then(|p| p.iter().next()) {
                Some((_, value)) => {
                    let text = value.as_text()?;
                    super::write::validate_text(text).ok()?;
                    Some(text)
                },
                None => None,
            };
            names.push(name);
            copies.push(index);
            paths.push(Some(Box::new(slide_path(at))));
            if paired {
                let crate::batch::BatchOp::Set { target, props } =
                    crate::batch::BatchOp::try_from(group.get(1)?).ok()?
                else {
                    return None;
                };
                let target = target.path()?.path();
                let [slide, shape] = target.steps() else {
                    return None;
                };
                if !target.is_absolute()
                    || slide.name() != "slide"
                    || shape.name() != "shape"
                    || !matches!(slide.predicates(),[Predicate::Index(n)] if n.get()==at)
                {
                    return None;
                }
                let [Predicate::Index(n)] = shape.predicates() else {
                    return None;
                };
                let scene = self.slide_scene(index).ok()??;
                let handle = scene
                    .roots()
                    .filter(|h| steps::tree_kind(h) == Some(Kind::Shape))
                    .nth(n.get())?;
                let (_, value) = props.iter().next()?;
                let text = value.as_text()?;
                if text.contains(['\n', '\r', '\t', '\u{b}'])
                    || handle
                        .view()
                        .text()
                        .is_none_or(|old| old.is_empty() || old == text)
                {
                    return None;
                }
                super::write::validate_text(text).ok()?;
                edits.push((
                    handle.position().get(),
                    group[1].props.as_ref()?.iter().next()?.1.as_text()?,
                ));
                paths.push(None);
            }
        }
        if items[0].index.is_some() {
            names.reverse();
        }
        self.check_source().ok()?;
        let source = self.editable_owner().ok()?;
        let mut edit = self.native_edit(&source, limits).ok()?;
        edit.duplicate_slide_batch(position, &copies, items[0].index.is_some())
            .ok()?;
        for (i, name) in names.into_iter().enumerate() {
            if let Some(name) = name {
                edit.set_slide_name(position + i, name).ok()?;
            }
        }
        if !edits.is_empty() && !edit.replace_copy_texts(position, &edits).ok()? {
            return None;
        }
        let mut commit = self.commit_native(source, edit).ok()?;
        commit.operations = paths.len();
        self.check_source().ok()?;
        Some((commit, paths))
    }
}
