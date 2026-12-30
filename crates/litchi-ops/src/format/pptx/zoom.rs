//! Slide zooms and 3D models share an addressable fallback with the picture and group
//! axes. Query them explicitly, as for equations, preserving picture ordinals.
use super::model3d;
use super::{
    Nav, Node, Pptx,
    node::{Item, TreeItem},
    spec::Kind,
    structure::{bound, error},
    write::Commit,
};
use crate::{
    Code, NewNode, Placement, Props, Result,
    node::{Value, spec::PropSpec},
    path::PathArg,
    registry::{Access, Alias, Constraint, Entry, Operation, Table},
    target::TargetArg,
    transaction::{LimitKind, SemanticLimits},
    value::{LengthSpec, Scalar, ValueType},
};
use litchi_core::{
    Position,
    selector::{Path, Predicate, Step},
};
use litchi_pptx::shape::owned::Handle;
use litchi_pptx::shape::zoom::{Change, Frame};
use std::{borrow::Cow, collections::BTreeSet};

fn frame(h: &Handle, kind: Kind) -> Option<&Frame> {
    if kind == Kind::Model3d {
        Some(h.model3d()?.0)
    } else {
        h.zoom()
    }
}

#[derive(Default)]
struct Frames {
    zooms: Vec<Change>,
    models: Vec<litchi_pptx::model3d::Change>,
}

impl Frames {
    fn add(
        &mut self,
        kind: Kind,
        props: &Props<'_>,
        limits: &SemanticLimits,
        size: (i64, i64),
        left: &mut usize,
    ) -> Result<()> {
        if kind == Kind::Model3d {
            self.models.push(model3d::addition(props, left, size)?);
        } else {
            let c = addition(props, limits, size)?;
            let bytes = size_of::<Change>() + c.name.as_ref().map_or(0, String::len);
            *left = left.saturating_sub(bytes);
            self.zooms.push(c);
        }
        Ok(())
    }
    fn stage(
        &self,
        kind: Kind,
        edit: &mut litchi_pptx::opened::Edit,
        slide: usize,
        ids: &BTreeSet<u32>,
    ) -> litchi_pptx::Result<()> {
        if kind == Kind::Model3d {
            edit.edit_model_frames(slide, ids, &self.models)
        } else if ids.is_empty() {
            edit.append_slide_zooms(slide, &self.zooms)
        } else {
            edit.edit_slide_zooms(slide, ids, self.zooms.first())
        }
    }
}

const fn key(name: &'static str, ty: ValueType, index: usize) -> Entry<usize> {
    Entry {
        spec: PropSpec::new(name, ty),
        access: Access::SetAndAdd(index),
        constraint: match index {
            0 | 7 => Constraint::Int {
                min: if index == 0 { 1 } else { 0 },
                max: i32::MAX as i64,
            },
            _ => super::spec::bounds_constraint(name, 1),
        },
        clear: false,
    }
}

pub(crate) static TABLE: Table<usize, 9, 1> = Table::new(
    [
        key("target", ValueType::Int, 0),
        key("x", ValueType::Length(LengthSpec::POSITION), 1),
        key("y", ValueType::Length(LengthSpec::POSITION), 2),
        key("width", ValueType::Length(LengthSpec::EXTENT), 3),
        key("height", ValueType::Length(LengthSpec::EXTENT), 4),
        key("name", ValueType::Text, 5),
        key("returnToParent", ValueType::Bool, 6),
        key("transitionDur", ValueType::Int, 7),
        Entry::read(PropSpec::new("type", ValueType::Text)),
    ],
    [Alias {
        name: "slide",
        entry: 0,
    }],
);
pub(crate) static KEYS: &[PropSpec] = &TABLE.readable();

pub(super) fn items(file: &Pptx, slide: u32, kind: Kind) -> Result<Vec<Item>> {
    let Some(scene) = file.slide_scene(slide as usize)? else {
        return Ok(vec![]);
    };
    Ok(scene
        .roots()
        .filter(|h| frame(h, kind).is_some())
        .enumerate()
        .map(|(i, h)| Item::Tree(TreeItem::new(slide, kind, h, i as u32)))
        .collect())
}

impl Pptx {
    fn zoom_target(&self, frame: &Frame) -> Result<Option<usize>> {
        let Some(id) = frame.target else {
            return Ok(None);
        };
        if self.0.zoom_targets.get().is_none() {
            let mut slides = self.slide_catalog()?;
            litchi_core::private::sort_by_key(&mut slides, |s| s.slide_id());
            let _ = self.0.zoom_targets.set(slides);
        }
        Ok(self.0.zoom_targets.get().and_then(|slides| {
            let index = slides.binary_search_by_key(&id, |s| s.slide_id()).ok()?;
            Some(slides[index].position() + 1)
        }))
    }
}

pub(super) struct Values<'a>(&'a Frame, Option<usize>);
impl<'a> Values<'a> {
    pub(super) fn read(file: &Pptx, tree: &'a TreeItem) -> Result<Self> {
        let frame = tree
            .handle
            .zoom()
            .ok_or_else(|| error(Code::CorruptFile, "missing zoom frame"))?;
        Ok(Self(frame, file.zoom_target(frame)?))
    }
    pub(super) fn value(&self, i: usize) -> Option<Value<'a>> {
        let f = self.0;
        Some(match i {
            0 => Value::Int(self.1? as i64),
            1..=4 => super::node::length(f.bounds[i - 1]),
            5 => Value::Text(Cow::Borrowed(&f.name)),
            6 => Value::Bool(f.return_to_parent?),
            7 => Value::Int(i64::from(f.transition_ms?)),
            8 => Value::Text(Cow::Borrowed(f.kind)),
            _ => return None,
        })
    }
}

fn input(props: &Props<'_>, operation: Operation, limits: &SemanticLimits) -> Result<Change> {
    let mut c = Change::default();
    let mut seen = 0u16;
    for (name, value) in props.iter() {
        let (i, entry) = TABLE
            .resolve(name.as_str())
            .map_err(|e| e.with_property_wire(name.as_str()))?;
        if seen & (1 << i) != 0 {
            return Err(error(Code::InvalidArgument, "repeated zoom property")
                .with_property_wire(name.as_str().to_owned()));
        }
        seen |= 1 << i;
        entry
            .prepare(operation, value, |index, v| {
                match (index, v) {
                    (0, Some(Scalar::Int(n))) => c.target = Some(n as usize - 1),
                    (1..=4, Some(Scalar::Length(n))) => c.bounds[index - 1] = Some(n.emu()),
                    (5, Some(Scalar::Text(s))) => {
                        bound(LimitKind::StagedBytes, s.len(), limits.max_staged_bytes())?;
                        if !litchi_core::xml::is_xml_text(s) {
                            return Err(error(Code::InvalidValue, "invalid zoom name"));
                        }
                        c.name = Some(s.to_owned());
                    },
                    (6, Some(Scalar::Bool(v))) => c.return_to_parent = Some(v),
                    (7, Some(Scalar::Int(n))) => c.transition_ms = Some(n as u32),
                    _ => unreachable!("zoom table coercion"),
                }
                Ok(())
            })
            .map_err(|e| e.with_property_wire(name.as_str().to_owned()))?;
    }
    Ok(c)
}

impl Pptx {
    pub(super) fn add_frame(
        &self,
        parent: PathArg<'_>,
        node: NewNode<'_>,
        limits: &SemanticLimits,
    ) -> Result<(Commit, Path<'static>)> {
        if !matches!(node.placement(), None | Some(Placement::End)) {
            return Err(error(
                Code::UnsupportedCapability,
                "graphic frames can only be appended",
            ));
        }
        let parent = crate::path::resolve::get(&Nav::new(self), &parent)?;
        let Item::Slide(slide) = parent.item() else {
            return Err(error(
                Code::UnsupportedType,
                "add a graphic frame to a slide",
            ));
        };
        let kind = frame_kind(node.kind_name());
        let source = slide.position as usize;
        let index = slide
            .scene(self)?
            .roots()
            .filter(|h| frame(h, kind).is_some())
            .count();
        let props = node.props();
        let mut frames = Frames::default();
        frames.add(
            kind,
            props,
            limits,
            self.slide_size()?,
            &mut limits.max_staged_bytes(),
        )?;
        let commit = self.write_frames(kind, &[(source, None)], &frames, Some(props), limits)?;
        Ok((commit, path(kind, source, index)))
    }

    /// Group a run of positional zoom additions. Decline a failed group
    /// so ordinary dispatch can report the exact command and spelling.
    pub(in crate::format::pptx) fn direct_zooms(
        &self,
        items: &[crate::batch::BatchItem<'_>],
        limits: &SemanticLimits,
    ) -> Option<(Commit, Paths)> {
        use crate::batch::BatchOp;
        let size = self.slide_size().ok()?;
        let source = self.editable_owner_for_write().ok()?;
        let mut edit = self.native_edit(&source, limits).ok()?;
        let mut paths = Vec::new();
        let mut pending = Frames::default();
        let kind = frame_kind(items.first()?.kind.as_deref()?);
        let mut owner = None;
        let mut ordinal = 0;
        let mut left = limits.max_staged_bytes();
        for item in items {
            let BatchOp::Add { parent, node } = BatchOp::try_from(item).ok()? else {
                break;
            };
            if !matches_kind(kind, node.kind_name())
                || !matches!(node.placement(), None | Some(Placement::End))
            {
                break;
            }
            let [step] = parent.path().steps() else { break };
            let [Predicate::Index(position)] = step.predicates() else {
                break;
            };
            if !parent.path().is_absolute() || !step.name().eq_ignore_ascii_case("slide") {
                break;
            }
            let slide = position.get();
            if owner != Some(slide) {
                if let Some(old) = owner {
                    if slide <= old {
                        break;
                    }
                    pending.stage(kind, &mut edit, old, &BTreeSet::new()).ok()?;
                    pending = Frames::default();
                }
                ordinal = self
                    .slide_scene(slide)
                    .ok()??
                    .roots()
                    .filter(|h| frame(h, kind).is_some())
                    .count();
                owner = Some(slide);
            }
            pending
                .add(kind, node.props(), limits, size, &mut left)
                .ok()?;
            if left == 0 {
                return None;
            }
            paths.push(Some(Box::new(path(kind, slide, ordinal))));
            ordinal += 1;
        }
        if paths.len() < 2 || paths.len() > limits.max_expanded_targets() {
            return None;
        }
        pending
            .stage(kind, &mut edit, owner?, &BTreeSet::new())
            .ok()?;
        let mut commit = self.commit_native(source, edit).ok()?;
        commit.operations = paths.len();
        Some((commit, paths))
    }

    pub(super) fn edit_frame(
        &self,
        target: &TargetArg<'_>,
        kind: Kind,
        props: Option<&Props<'_>>,
        limits: &SemanticLimits,
    ) -> Result<Commit> {
        let mut frames = Frames::default();
        if let Some(props) = props {
            if kind == Kind::Model3d {
                frames.models.push(model3d::input(
                    props,
                    Operation::Set,
                    &mut limits.max_staged_bytes(),
                )?);
            } else {
                frames.zooms.push(input(props, Operation::Set, limits)?);
            }
        }
        let nav = Nav::new(self);
        let mut targets = vec![];
        let mut collect = |node: Node<'_>| -> Result<()> {
            let Item::Tree(tree) = node.item() else {
                return Err(error(Code::UnsupportedType, "expected a graphic frame"));
            };
            let f = frame(&tree.handle, kind)
                .ok_or_else(|| error(Code::UnsupportedType, "expected a graphic frame"))?;
            bound(
                LimitKind::ExpandedTargets,
                targets.len() + 1,
                limits.max_expanded_targets(),
            )?;
            targets.push((
                node.slide()
                    .ok_or_else(|| error(Code::UnsupportedType, "expected a slide"))?,
                Some(f.id),
            ));
            Ok(())
        };
        if let Some(path) = target.path() {
            collect(crate::path::resolve::get(&nav, path)?)?;
        } else if let Some(query) = target.query() {
            let walk = crate::query::run(nav, query)?;
            if !walk.plan().diagnostics().is_empty() {
                return Err(error(Code::InvalidSelector, "unsupported frame predicate"));
            }
            for n in walk {
                collect(n?)?;
            }
        }
        if targets.is_empty() {
            return Err(error(Code::ZeroMatches, "no matching frame"));
        }
        self.write_frames(kind, &targets, &frames, props, limits)
    }

    fn write_frames(
        &self,
        kind: Kind,
        targets: &[(usize, Option<u32>)],
        frames: &Frames,
        props: Option<&Props<'_>>,
        limits: &SemanticLimits,
    ) -> Result<Commit> {
        bound(
            LimitKind::ExpandedTargets,
            targets.len(),
            limits.max_expanded_targets(),
        )?;
        let source = self.editable_owner_for_write()?;
        let mut edit = self.native_edit(&source, limits)?;
        let spelled = |key: &str| {
            props
                .and_then(|p| {
                    p.iter()
                        .find(|(k, _)| {
                            (if kind == Kind::Model3d {
                                model3d::TABLE.lookup(k.as_str())
                            } else {
                                TABLE.lookup(k.as_str())
                            })
                            .is_some_and(|(_, e)| e.spec.name == key)
                        })
                        .or_else(|| p.iter().next())
                })
                .map(|(k, _)| k.as_str().to_owned())
                .unwrap_or_else(|| key.to_owned())
        };
        if let Some(i) = frames.zooms.first().and_then(|c| c.target)
            && i >= self.slide_count()?
        {
            return Err(error(
                Code::InvalidValue,
                "target slide is outside the presentation",
            )
            .with_property_wire(spelled("target")));
        }
        for group in targets.chunk_by(|a, b| a.0 == b.0) {
            let slide = group[0].0;
            let mut ids = BTreeSet::new();
            for &(_, id) in group {
                if let Some(id) = id {
                    ids.insert(id);
                }
            }
            frames.stage(kind, &mut edit, slide, &ids).map_err(|e| {
                if let litchi_pptx::Error::ModelInput {
                    property,
                    reason,
                    unsupported,
                } = e
                {
                    // A replacement can be skipped. An addition has no model without its source.
                    let code = if unsupported && !ids.is_empty() {
                        Code::UnsupportedProperty
                    } else {
                        Code::InvalidValue
                    };
                    return crate::Error::new(code, reason).with_property_wire(spelled(property));
                }
                if let Some(r) = e.refusal()
                    && r.operation() != "add_shape"
                    && props.is_some()
                {
                    error(Code::UnsupportedProperty, r.reason())
                        .with_property_wire(spelled(r.operation()))
                } else {
                    super::write::native_error(e)
                }
            })?;
        }
        self.commit_native(source, edit)
    }
}

impl Node<'_> {
    pub(crate) fn replay_zoom(&self) -> Result<Option<(usize, Props<'static>)>> {
        let Item::Tree(tree) = self.item() else {
            return Ok(None);
        };
        let values = Values::read(self.file(), tree)?;
        let Some(target) = values.1 else {
            return Ok(None);
        };
        let mut props = Props::new();
        for (i, key) in KEYS.iter().enumerate().take(8).skip(1) {
            let Some(value) = values.value(i) else {
                return Ok(None);
            };
            props.push(crate::Key::wire(key.name), value.to_string());
        }
        if input(&props, Operation::Add, &SemanticLimits::default()).is_err() {
            return Ok(None);
        }
        Ok(Some((target, props)))
    }
}

type Paths = Vec<Option<Box<Path<'static>>>>;

pub(crate) fn kind(name: &str) -> bool {
    matches_kind(Kind::Zoom, name) || matches_kind(Kind::Model3d, name)
}

fn frame_kind(name: &str) -> Kind {
    if matches_kind(Kind::Model3d, name) {
        Kind::Model3d
    } else {
        Kind::Zoom
    }
}

fn matches_kind(kind: Kind, name: &str) -> bool {
    kind.spec()
        .aliases
        .iter()
        .any(|k| name.eq_ignore_ascii_case(k))
}

fn path(kind: Kind, slide: usize, index: usize) -> Path<'static> {
    Path::from_steps([
        Step::new("slide").with(Predicate::Index(Position::new(slide))),
        Step::new(if kind == Kind::Model3d {
            "model3d"
        } else {
            "zoom"
        })
        .with(Predicate::Index(Position::new(index))),
    ])
}

fn addition(props: &Props<'_>, limits: &SemanticLimits, size: (i64, i64)) -> Result<Change> {
    let mut c = input(props, Operation::Add, limits)?;
    if c.target.is_none() {
        return Err(error(
            Code::InvalidValue,
            "a slide zoom requires a target slide number",
        )
        .with_property_wire("target"));
    }
    let (w, h) = size;
    let width = *c.bounds[2].get_or_insert(2_880_000);
    let height = *c.bounds[3].get_or_insert(1_620_000);
    c.bounds[0].get_or_insert((w - width) / 2);
    c.bounds[1].get_or_insert((h - height) / 2);

    Ok(c)
}
