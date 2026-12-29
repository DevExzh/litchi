//! Slide zooms share an addressable fallback with the picture and group
//! axes. Query them explicitly, as for equations, preserving picture ordinals.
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
use litchi_pptx::shape::zoom::{Change, Frame};
use std::borrow::Cow;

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

pub(super) fn items(file: &Pptx, slide: u32) -> Result<Vec<Item>> {
    let Some(scene) = file.slide_scene(slide as usize)? else {
        return Ok(vec![]);
    };
    Ok(scene
        .roots()
        .filter(|h| h.zoom().is_some())
        .enumerate()
        .map(|(i, h)| Item::Tree(TreeItem::new(slide, Kind::Zoom, h, i as u32)))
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
    pub(super) fn add_zoom(
        &self,
        parent: PathArg<'_>,
        node: NewNode<'_>,
        limits: &SemanticLimits,
    ) -> Result<(Commit, Path<'static>)> {
        if !matches!(node.placement(), None | Some(Placement::End)) {
            return Err(error(
                Code::UnsupportedCapability,
                "zoom frames can only be appended",
            ));
        }
        let parent = crate::path::resolve::get(&Nav::new(self), &parent)?;
        let Item::Slide(slide) = parent.item() else {
            return Err(error(Code::UnsupportedType, "add a zoom to a slide"));
        };
        let source = slide.position as usize;
        let index = slide
            .scene(self)?
            .roots()
            .filter(|h| h.zoom().is_some())
            .count();
        let props = node.props();
        let c = addition(props, limits, self.slide_size()?)?;
        let commit = self.write_zoom(&[(source, None)], Some(&c), Some(props), limits)?;
        Ok((commit, path(source, index)))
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
        let mut pending = Vec::new();
        let mut owner = None;
        let mut ordinal = 0;
        let mut left = limits.max_staged_bytes();
        for item in items {
            let BatchOp::Add { parent, node } = BatchOp::try_from(item).ok()? else {
                break;
            };
            if !kind(node.kind_name()) || !matches!(node.placement(), None | Some(Placement::End)) {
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
                    edit.append_slide_zooms(old, &pending).ok()?;
                    pending.clear();
                }
                ordinal = self
                    .slide_scene(slide)
                    .ok()??
                    .roots()
                    .filter(|h| h.zoom().is_some())
                    .count();
                owner = Some(slide);
            }
            let c = addition(node.props(), limits, size).ok()?;
            left =
                left.checked_sub(size_of::<Change>() + c.name.as_ref().map_or(0, String::len))?;
            paths.push(Some(Box::new(path(slide, ordinal))));
            ordinal += 1;
            pending.push(c);
        }
        if paths.len() < 2 || paths.len() > limits.max_expanded_targets() {
            return None;
        }
        edit.append_slide_zooms(owner?, &pending).ok()?;
        let mut commit = self.commit_native(source, edit).ok()?;
        commit.operations = paths.len();
        Some((commit, paths))
    }

    pub(super) fn edit_zoom(
        &self,
        target: &TargetArg<'_>,
        props: Option<&Props<'_>>,
        limits: &SemanticLimits,
    ) -> Result<Commit> {
        let c = props
            .map(|p| input(p, Operation::Set, limits))
            .transpose()?;
        let nav = Nav::new(self);
        let mut targets = vec![];
        let mut collect = |node: Node<'_>| -> Result<()> {
            let Item::Tree(tree) = node.item() else {
                return Err(error(Code::UnsupportedType, "expected a zoom"));
            };
            let f = tree
                .handle
                .zoom()
                .ok_or_else(|| error(Code::UnsupportedType, "expected a zoom"))?;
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
                return Err(error(Code::InvalidSelector, "unsupported zoom predicate"));
            }
            for n in walk {
                collect(n?)?;
            }
        }
        if targets.is_empty() {
            return Err(error(Code::ZeroMatches, "no matching zoom"));
        }
        self.write_zoom(&targets, c.as_ref(), props, limits)
    }

    fn write_zoom(
        &self,
        targets: &[(usize, Option<u32>)],
        change: Option<&Change>,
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
                            TABLE
                                .lookup(k.as_str())
                                .is_some_and(|(_, e)| e.spec.name == key)
                        })
                        .or_else(|| p.iter().next())
                })
                .map(|(k, _)| k.as_str().to_owned())
                .unwrap_or_else(|| key.to_owned())
        };
        if let Some(i) = change.and_then(|c| c.target)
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
            if group[0].1.is_some() {
                let mut ids = std::collections::BTreeSet::new();
                for &(_, id) in group {
                    if let Some(id) = id {
                        ids.insert(id);
                    }
                }
                edit.edit_slide_zooms(slide, &ids, change)
            } else {
                edit.append_slide_zooms(slide, change.map_or(&[], std::slice::from_ref))
            }
            .map_err(|e| {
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
    Kind::Zoom
        .spec()
        .aliases
        .iter()
        .any(|k| name.eq_ignore_ascii_case(k))
}

fn path(slide: usize, index: usize) -> Path<'static> {
    Path::from_steps([
        Step::new("slide").with(Predicate::Index(Position::new(slide))),
        Step::new("zoom").with(Predicate::Index(Position::new(index))),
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
