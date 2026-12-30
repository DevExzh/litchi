//! Stacking positions count all sibling drawings. Paths count one kind.
use super::node::{Item, TreeContainer, TreeItem, is_content};
use super::spec::Kind;
use super::steps::{siblings, tree_kind};
use super::structure::error;
use super::write::{Commit, Proof, native_snapshot_budget, opened_edit_options};
use super::{Editable, Nav, Pptx};
use crate::path::PathArg;
use crate::path::navigate::ElementKind as _;
use crate::target::TargetArg;
use crate::transaction::SemanticLimits;
use crate::{Code, NewNode, Placement, PropValue, Props, Result};
use litchi_core::Position;
use litchi_core::selector::{Path, Predicate, Step};

pub(super) const fn supported(kind: Kind) -> bool {
    matches!(
        kind,
        Kind::Shape | Kind::Group | Kind::Picture | Kind::Chart | Kind::Connector | Kind::Table
    )
}

pub(crate) fn key(name: &str) -> bool {
    ["zorder", "z-order", "order"]
        .iter()
        .any(|s| name.eq_ignore_ascii_case(s))
}

fn remaining<'a>(props: &'a Props<'_>) -> Props<'a> {
    props
        .iter()
        .filter(|(k, _)| !key(k.as_str()))
        .map(|(k, v)| (k.reborrow(), v.reborrow()))
        .collect()
}

fn destination(value: &PropValue<'_>, current: usize, count: usize) -> Result<usize> {
    let invalid = || {
        error(
            Code::InvalidValue,
            "use a one-based drawing position, front, back, forward or backward",
        )
        .with_property_wire("zorder")
    };
    let n = match value {
        PropValue::Text(text) => {
            let s = text.trim();
            if s.eq_ignore_ascii_case("front") || s.eq_ignore_ascii_case("top") {
                return Ok(count - 1);
            }
            if s.eq_ignore_ascii_case("back") || s.eq_ignore_ascii_case("bottom") {
                return Ok(0);
            }
            if s.eq_ignore_ascii_case("forward") {
                return Ok((current + 1).min(count - 1));
            }
            if s.eq_ignore_ascii_case("backward") {
                return Ok(current.saturating_sub(1));
            }
            s.parse().map_err(|_| invalid())?
        },
        PropValue::Int(n) => usize::try_from(*n).map_err(|_| invalid())?,
        _ => return Err(invalid()),
    };
    n.checked_sub(1).filter(|&n| n < count).ok_or_else(invalid)
}

/// `name[ordinal]`, counted from zero here.
pub(super) fn numbered(name: &'static str, ordinal: usize) -> Step<'static> {
    Step::new(name).with(Predicate::Index(Position::new(ordinal)))
}

pub(super) fn push(path: &mut Path<'static>, step: Step<'static>) -> Result<()> {
    path.push(step)
        .map_err(|_| error(Code::OutOfRange, "the path of the drawing is too deep"))
}

#[derive(Clone, Copy)]
enum Order<'a> {
    Property(&'a PropValue<'a>),
    Position(usize),
    // Relative placement is immediate, even beside unnumbered ink.
    Sibling(usize),
}

fn arrange(
    original: &Pptx,
    first: Option<Commit>,
    tree: &TreeItem,
    order: Order<'_>,
    limits: &SemanticLimits,
) -> Result<(Commit, usize)> {
    let from = tree.handle.position();
    // Named extremes pass ink as well, without changing the public
    // numbering of the addressable drawings.
    let extreme = matches!(order, Order::Property(value) if value.as_text().is_some_and(|s| {
        ["top", "bottom", "front", "back"]
            .iter()
            .any(|v| v.eq_ignore_ascii_case(s.trim()))
    }));
    let included = |h: &litchi_pptx::shape::owned::Handle| {
        matches!(order, Order::Sibling(_))
            || is_content(h)
            || (extreme && matches!(h.view(), litchi_pptx::shape::Shape::Content(_)))
    };
    let mut drawings = siblings(&tree.handle).filter(included);
    let current = drawings
        .position(|s| s.position() == from)
        .ok_or_else(|| error(Code::InvalidPath, "drawing is missing from its parent"))?;
    let count = current + 1 + drawings.count();
    let dest = match order {
        Order::Property(value) => destination(value, current, count)?,
        Order::Sibling(index) => index,
        Order::Position(index) if index < count => index,
        Order::Position(_) => {
            return Err(error(
                Code::OutOfRange,
                "drawing index exceeds the number of drawings on the slide",
            )
            .with_suggestion(
                "use an index from zero through the drawing count, or omit it to append",
            ));
        },
    };
    if dest == current
        && let Some(commit) = first
    {
        return Ok((commit, tree.ordinal as usize));
    }
    let mut drawings = siblings(&tree.handle).filter(included);
    let ordinal = drawings
        .by_ref()
        .take(dest)
        .filter(|h| tree_kind(h) == Some(tree.kind))
        .count();
    let anchor = drawings
        .next()
        .ok_or_else(|| error(Code::InvalidPath, "drawing position is missing"))?;
    // A drawing that moves up leaves its old place and passes the anchor.
    let ordinal = if dest > current {
        ordinal + usize::from(tree_kind(&anchor) == Some(tree.kind)) - 1
    } else {
        ordinal
    };
    let to = anchor.position();
    let file = first.as_ref().map_or(original, |c| &c.after);
    let source = file.editable_owner_for_write()?;
    let budget = limits
        .max_snapshot_bytes()
        .saturating_sub(first.as_ref().map_or(0, Commit::snapshot_bytes));
    let refused = |e: litchi_pptx::Error| {
        if e.refusal().is_some() || matches!(e, litchi_pptx::Error::Invalid(_)) {
            match order {
                Order::Property(_) => error(
                    Code::UnsupportedProperty,
                    "the slide cannot move this drawing independently",
                )
                .with_property_wire("zorder"),
                Order::Position(_) | Order::Sibling(_) => error(
                    Code::UnsupportedCapability,
                    "the slide cannot separate the drawings at this position",
                )
                .with_suggestion("choose another position or omit placement to append"),
            }
        } else {
            crate::Error::from(e)
        }
    };
    let mut deferred = None;
    if let Editable::Source(package) = &source
        && let Some(slide) = tree.container.slide()
    {
        let mut native = package.edit_with_options(super::write::source_edit_options(budget))?;
        if native
            .try_move_drawing(Position::new(slide as usize), from, to)
            .map_err(refused)?
        {
            deferred = Some(native.commit()?.into_parts());
        }
    }
    let next = if let Some((target, patch)) = deferred {
        let after = file.adopt_source(target.clone())?;
        Commit::new(
            after,
            source,
            Editable::Source(target),
            Proof::Source(patch),
            1,
        )
    } else {
        let base = super::smartart::eager(&source, file.0.ooxml_limits)?;
        let mut native = base.edit_with_options(opened_edit_options(native_snapshot_budget(
            &limits.with_snapshot_budget(budget),
        )))?;
        let index = tree.container.select(&mut native)?;
        native.move_drawing(index, from, to).map_err(refused)?;
        file.commit_native(source, native)?
    };
    let commit = match first {
        Some(c) => Commit::new(
            next.after,
            c.source,
            next.target,
            Proof::Combined(vec![c.proof, next.proof].into_boxed_slice()),
            1,
        ),
        None => next,
    };
    Ok((commit, ordinal))
}

fn owner(item: &Item) -> Option<(TreeContainer, Option<Position>)> {
    match item {
        Item::Tree(t) if t.kind == Kind::Group => Some((t.container, Some(t.handle.position()))),
        _ => TreeContainer::drawing_parent(item)
            .ok()
            .map(|container| (container, None)),
    }
}

impl Pptx {
    pub(super) fn set_order(
        &self,
        target: &TargetArg<'_>,
        props: &Props<'_>,
        limits: &SemanticLimits,
        request: &super::write::request::Request,
    ) -> Result<Option<Commit>> {
        let Some((_, order)) = props.iter().find(|(k, _)| key(k.as_str())) else {
            return Ok(None);
        };
        let Some(path) = target.path() else {
            return Err(error(
                Code::UnsupportedProperty,
                "zorder requires a single drawing path",
            )
            .with_property_wire("zorder"));
        };
        let node = crate::path::resolve::get(&Nav::new(self), path)?;
        let Item::Tree(tree) = node.item() else {
            return Ok(None);
        };
        if !supported(tree.kind) {
            return Ok(None);
        }
        let rest = remaining(props);
        let first = if rest.is_empty() {
            None
        } else {
            Some(self.set_admitted(target.clone(), rest, limits, request)?)
        };
        arrange(self, first, tree, Order::Property(order), limits).map(|(c, _)| Some(c))
    }

    // Resolve against the original siblings. An absent anchor must never
    // start matching because the requested drawing has just been appended.
    fn drawing_position(
        &self,
        parent: &PathArg<'_>,
        placement: &Placement<'_>,
    ) -> Result<Option<Order<'static>>> {
        let nav = Nav::new(self);
        let resolved = crate::path::resolve::get(&nav, parent)?;
        let Some(parent) = owner(resolved.item()) else {
            return Err(error(
                Code::UnsupportedType,
                "drawing placement requires a slide, group, master or layout",
            ));
        };
        let order = match placement {
            Placement::Start => Order::Sibling(0),
            Placement::End => return Ok(None),
            Placement::Position(position) => Order::Position(position.get()),
            Placement::Before(path) | Placement::After(path) => {
                let anchor = crate::path::resolve::get(&nav, path)?;
                let invalid = || {
                    error(
                        Code::UnsupportedType,
                        "placement requires a drawing with the same parent",
                    )
                };
                let Item::Tree(tree) = anchor.item() else {
                    return Err(invalid());
                };
                if (tree.container, tree.handle.parent().map(|h| h.position())) != parent {
                    return Err(invalid());
                }
                let at = siblings(&tree.handle)
                    .position(|h| h.position() == tree.handle.position())
                    .ok_or_else(invalid)?;
                Order::Sibling(at + usize::from(matches!(placement, Placement::After(_))))
            },
            Placement::Into(path, position) => {
                if owner(crate::path::resolve::get(&nav, path)?.item()) != Some(parent) {
                    return Err(error(
                        Code::UnsupportedType,
                        "placement must name the drawing parent",
                    ));
                }
                return Ok(position.map(|p| Order::Position(p.get())));
            },
        };
        Ok(Some(order))
    }

    fn add_member(
        &self,
        parent: PathArg<'_>,
        node: &NewNode<'_>,
        kind: Kind,
        order: Option<Order<'_>>,
        limits: &SemanticLimits,
    ) -> Result<(Commit, Path<'static>)> {
        let resolved = crate::path::resolve::get(&Nav::new(self), &parent)?;
        let Item::Tree(group) = resolved.item() else {
            return Err(error(Code::UnsupportedType, "expected a group"));
        };
        let children = || group.handle.children();
        let count = children().filter(is_content).count();
        let index = match order {
            None => children().count(),
            Some(Order::Sibling(n)) => n,
            Some(order) => {
                let n = match order {
                    Order::Property(value) => destination(value, count, count + 1)?,
                    Order::Position(n) if n <= count => n,
                    _ => {
                        return Err(error(
                            Code::OutOfRange,
                            "drawing index exceeds the group's child count",
                        ));
                    },
                };
                children()
                    .enumerate()
                    .filter(|(_, h)| is_content(h))
                    .nth(n)
                    .map_or_else(|| children().count(), |(i, _)| i)
            },
        };
        let ordinal = children()
            .take(index)
            .filter(|h| tree_kind(h) == Some(kind))
            .count();
        let mut path = parent.path().clone().into_owned();
        push(&mut path, numbered(kind.name(), ordinal))?;
        // Reuse the ordinary writer for the drawing and its relationships.
        // The temporary append and the group splice publish as one edit.
        let root = group.container.path()?;
        let added = NewNode::wire(node.kind_name()).with_props(remaining(node.props()))?;
        let (first, appended) = if kind == Kind::Connector {
            self.add_connector((&root).into(), &added, limits, Some(&group.handle))?
        } else {
            self.add_inner((&root).into(), added, limits)?
        };
        let file = &first.after;
        let inserted = crate::path::resolve::get(&Nav::new(file), &PathArg::from(&appended))?;
        let id = inserted
            .shape()
            .and_then(|h| h.view().id())
            .ok_or_else(|| error(Code::InternalError, "the new drawing has no ID"))?;
        let source = file.editable_owner_for_write()?;
        let limits = limits.with_snapshot_budget(
            limits
                .max_snapshot_bytes()
                .saturating_sub(first.snapshot_bytes()),
        );
        let mut edit = file.native_edit(&source, &limits)?;
        let slide = group.container.select(&mut edit)?;
        edit.nest_drawing(slide, group.handle.position(), id, index)
            .map_err(|e| match e {
                litchi_pptx::Error::Refused(r) => litchi_pptx::Error::Refused(
                    litchi_core::edit::Refusal::new(r.kind(), "add_drawing", r.reason()),
                ),
                other => other,
            })?;
        let next = file.commit_native(source, edit)?;
        let result = crate::path::resolve::get(&Nav::new(&next.after), &PathArg::from(&path))?;
        if result.shape().and_then(|h| h.view().id()) != Some(id) {
            return Err(error(
                Code::UnsupportedCapability,
                "the group cannot address the new drawing",
            ));
        }
        drop(result);
        drop(inserted);
        Ok((first.then(next), path))
    }

    pub(super) fn add_ordered(
        &self,
        parent: PathArg<'_>,
        node: NewNode<'_>,
        limits: &SemanticLimits,
    ) -> Result<(Commit, Path<'static>)> {
        let mut orders = node
            .props()
            .as_slice()
            .iter()
            .filter(|(k, _)| key(k.as_str()));
        let order = orders.next();
        // Batch adds supply End when no placement was specified.
        let placement = node.placement().unwrap_or(&Placement::End);
        let placed = !matches!(placement, Placement::End);
        let grouped = parent
            .path()
            .last()
            .is_some_and(|step| step.name().eq_ignore_ascii_case("group"));
        if order.is_none() && !placed && !grouped {
            return self.add_inner(parent, node, limits);
        }
        let kind = Kind::VOCABULARY
            .canonical(node.kind_name())
            .and_then(Kind::from_name);
        if !kind.is_some_and(supported) || (kind == Some(Kind::Group) && order.is_none()) {
            return self.add_inner(parent, node, limits);
        }
        if let Some((duplicate, _)) = orders.next().or(order.filter(|_| placed)) {
            return Err(error(
                Code::InvalidArgument,
                "drawing placement was assigned twice",
            )
            .with_property_wire(duplicate.as_str()));
        }
        if grouped && let Some(kind) = kind.filter(|k| *k != Kind::Group) {
            let order = match order {
                Some((_, value)) => Some(Order::Property(value)),
                None => self.drawing_position(&parent, placement)?,
            };
            return self
                .add_member(parent, &node, kind, order, limits)
                .map_err(|e| super::write::request::spelled(node.props(), e));
        }
        let (order, added) = if let Some((_, value)) = order {
            (
                Order::Property(value),
                NewNode::wire(node.kind_name()).with_props(remaining(node.props()))?,
            )
        } else {
            let added = NewNode::wire(node.kind_name()).with_props(node.props())?;
            let Some(order) = self.drawing_position(&parent, placement)? else {
                return self.add_inner(parent, added, limits);
            };
            (order, added)
        };
        let (first, path) = self.add_inner(parent, added, limits)?;
        let item = crate::path::resolve::get(&Nav::new(&first.after), &PathArg::from(&path))?;
        let Item::Tree(tree) = item.item() else {
            return Err(error(Code::InternalError, "expected a new drawing"));
        };
        let tree = tree.clone();
        drop(item);
        let (commit, ordinal) = arrange(self, Some(first), &tree, order, limits)
            .map_err(|e| super::write::request::spelled(node.props(), e))?;
        let mut moved = Path::root();
        let steps = path.steps();
        for step in &steps[..steps.len() - 1] {
            push(&mut moved, step.clone())?;
        }
        push(&mut moved, numbered(tree.kind.name(), ordinal))?;
        Ok((commit, moved))
    }
}
