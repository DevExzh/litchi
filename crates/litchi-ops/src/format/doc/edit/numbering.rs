//! List definitions, their levels and the instances that paragraphs use.

pub(crate) mod replay;

use super::super::{Doc, Nav, WriteCommit, marks_write, node::Item, parts, spec};
use super::{Assignment, conflict, run, skipping};
use crate::batch::{BatchItem, DocListChange as ListChange, DocSkip as Skip};
use crate::error::{Code, Error, Result};
use crate::format::word::numbering::LEVEL_SEEDS;
use crate::node::spec::PropSpec;
use crate::props::{Key, PropValue, Props};
use crate::transaction::{DocReport as Report, LimitKind, SemanticLimits};
use crate::{NewNode, TargetArg};
use litchi_core::selector::{Path, Predicate, Step};
use litchi_core::{FileFormat, Position};
use litchi_doc::body_text::{ListDefinition, ListEdits, ListLevelUpdate};
use litchi_doc::parts::numbering::{ListAlignment, ListFollowCharacter, NumberFormat};

/// The element that a command changes, or the parent it adds one to.
#[derive(Clone, Copy)]
pub(crate) enum Target {
    AddInstance,
    AddDefinition,
    AddLevel(usize),
    Instance(usize),
    Definition(usize),
    Level(usize, u8),
}

impl Target {
    const fn adds(self) -> bool {
        matches!(
            self,
            Self::AddInstance | Self::AddDefinition | Self::AddLevel(_)
        )
    }

    fn remove(self, group: &mut ListEdits<'_>, limits: &SemanticLimits) -> Result<()> {
        super::limit(LimitKind::ExpandedTargets, 1, limits.max_expanded_targets())?;
        super::limit(LimitKind::Operations, 1, limits.max_operations())?;
        match self {
            Self::Instance(index) if index < group.instances() => group.remove_instance(index)?,
            Self::Definition(index) if index < group.definitions() => {
                group.remove_definition(index)?
            },
            _ => return Err(gone()),
        }
        Ok(())
    }

    /// The property `key` if this command can write it.
    fn property(self, key: &str) -> Option<&'static PropSpec> {
        let (own, seeds) = match self {
            Self::AddInstance | Self::Instance(_) => (spec::NUM_PROPS, LEVEL_SEEDS),
            Self::AddDefinition | Self::Definition(_) => (spec::ABSTRACT_NUM_PROPS, LEVEL_SEEDS),
            Self::AddLevel(_) | Self::Level(..) => (spec::LEVEL_PROPS, &[][..]),
        };
        (own.iter().chain(seeds)).find(|spec| {
            spec.name.eq_ignore_ascii_case(key)
                && if self.adds() {
                    spec.access.add
                } else {
                    spec.access.set
                }
        })
    }

    /// The element of `kind` that is added below `parent`.
    pub(crate) fn adding(parent: Option<usize>, kind: &str) -> Option<Self> {
        Some(match parent {
            None if kind.eq_ignore_ascii_case("num") => Self::AddInstance,
            None if kind.eq_ignore_ascii_case("abstractNum") => Self::AddDefinition,
            Some(definition)
                if ["level", "lvl"]
                    .iter()
                    .any(|k| kind.eq_ignore_ascii_case(k)) =>
            {
                Self::AddLevel(definition)
            },
            _ => return None,
        })
    }
}

fn unsupported(key: &str, reason: &str) -> Error {
    run::unsupported(key, reason)
}

/// The settings of one level in the order of [`spec::LEVEL_PROPS`], each with
/// the key the caller used.
#[derive(Clone, Copy, Default)]
struct Level<'a>([Option<(&'a str, &'a PropValue<'a>)>; spec::LEVEL_PROPS.len()]);

/// The place of a level setting, which a `level<N>.*` key or the native
/// editor can call by another name.
fn field(name: &str) -> Option<usize> {
    let name = match name {
        "text" => "lvlText",
        "font.latin" => "font",
        name => name,
    };
    spec::LEVEL_PROPS.iter().position(|spec| spec.name == name)
}

impl<'a> Level<'a> {
    /// Keep a setting unless the level already has it.
    fn set(&mut self, name: &str, key: &'a str, value: &'a PropValue<'a>) {
        if let Some(slot) = field(name).and_then(|index| self.0.get_mut(index)) {
            slot.get_or_insert((key, value));
        }
    }

    fn apply(
        &self,
        group: &mut ListEdits<'_>,
        definition: &mut ListDefinition,
        level: u8,
        format: Option<(NumberFormat, &'a str)>,
    ) -> Result<()> {
        // The key that set the field `name`, or else another one.
        let key_of = |name: Option<&str>| {
            (name.and_then(field))
                .and_then(|index| self.0[index])
                .map(|(key, _)| key)
                .or(format.map(|(_, key)| key))
                .or_else(|| self.0.iter().flatten().next().map(|(key, _)| *key))
                .unwrap_or("ilvl")
        };
        let mut update = ListLevelUpdate {
            format: format.map(|(format, _)| format),
            ..Default::default()
        };
        let mut formatting = Props::new();
        for (spec, slot) in spec::LEVEL_PROPS.iter().zip(&self.0) {
            let Some((key, value)) = *slot else {
                continue;
            };
            let number = |min, max| integer(value, key, min, max);
            match spec.name {
                "start" => update.start = Some(number(0, 32_767)? as u16),
                "format" => update.format = Some(number_format(value, key)?),
                "lvlText" => {
                    update.text =
                        Some(value.as_text().ok_or_else(|| {
                            marks_write::invalid("a list text must be text", key)
                        })?);
                },
                "justification" => {
                    update.alignment = Some(match token(value, &spec::LEVEL_JUSTIFICATION, key)? {
                        "left" => ListAlignment::Left,
                        "center" => ListAlignment::Center,
                        _ => ListAlignment::Right,
                    });
                },
                "suff" => {
                    update.follow = Some(match token(value, &spec::LEVEL_SUFFIX, key)? {
                        "tab" => ListFollowCharacter::Tab,
                        "space" => ListFollowCharacter::Space,
                        _ => ListFollowCharacter::Nothing,
                    });
                },
                "lvlRestart" => update.restart = Some(number(0, 9)? as u8),
                "isLgl" => update.legal = Some(marks_write::boolean(value, key)?),
                "indent" => update.indent = Some(number(-31_680, 31_680)? as i16),
                "hanging" => update.hanging = Some(number(0, 31_680)? as i16),
                name => formatting.push(Key::wire(name), value.reborrow()),
            }
        }
        let formatting = Assignment::parse(&formatting, false).map_err(|error| {
            let key = key_of(error.property().as_ref().map(|key| key.as_str()));
            if error.code() == Code::UnsupportedCapability {
                unsupported(key, "DOC list numbers cannot store this property")
            } else {
                error.with_property_wire(key)
            }
        })?;
        for format in &formatting.formats {
            if let Some(font) = format.font_names().next()
                && group.register_font(font).is_err()
            {
                return Err(unsupported(
                    key_of(Some("font")),
                    "the DOC font table cannot store this font",
                ));
            }
            update.character.push(format.style_value()?);
        }
        group
            .update_level(definition, level, &update)
            .map_err(|_error| {
                let field = group.property();
                unsupported(
                    key_of(field),
                    match field {
                        Some("text") => {
                            "a DOC bullet is one character, and other DOC list texts have at most 255 and use the numbers of no deeper level"
                        },
                        Some("format") => "DOC list levels cannot use this number format",
                        Some("lvlRestart") => "a DOC list level restarts only after a level above it",
                        None => "this DOC list has no such level",
                        _ => "this DOC list level has no room for the property",
                    },
                )
            })
    }
}

fn integer(value: &PropValue<'_>, key: &str, min: i64, max: i64) -> Result<i64> {
    marks_write::int(value, key)
        .ok()
        .filter(|number| (min..=max).contains(number))
        .ok_or_else(|| {
            marks_write::invalid("the DOC list value is not an integer inside its range", key)
        })
}

fn token(
    value: &PropValue<'_>,
    tokens: &'static crate::value::Tokens,
    key: &str,
) -> Result<&'static str> {
    marks_write::token(value, crate::value::ValueType::Token(tokens), key)
}

fn number_format(value: &PropValue<'_>, key: &str) -> Result<NumberFormat> {
    let name = value.as_text().unwrap_or_default();
    let is = |names: &[&str]| names.iter().any(|n| n.eq_ignore_ascii_case(name));
    if is(&["unordered", "ul"]) {
        return Ok(NumberFormat::Bullet);
    }
    if let Some(format) = (0..=u8::MAX)
        .filter_map(|code| NumberFormat::try_from(code).ok())
        .find(|format| is(&[parts::number_format(*format)]))
    {
        return Ok(format);
    }
    Err(if is(&["bahtText", "dollarText", "custom"]) {
        unsupported(key, "DOC list levels cannot use this number format")
    } else {
        marks_write::invalid("unknown list number format", key)
    })
}

/// Everything a command says about a definition or an instance.
#[derive(Default)]
struct Request<'a> {
    seen: Vec<&'static str>,
    kind: Option<(&'static str, &'a str)>,
    name: Option<(&'a str, &'a str)>,
    id: Option<(i64, &'a str)>,
    definition: Option<(i64, &'a str)>,
    format: Option<(NumberFormat, &'a str)>,
    levels: [Level<'a>; 9],
    starts: Vec<(u8, u16, &'a str)>,
    continues: bool,
    /// Whether a new instance describes a definition of its own.
    describes: bool,
}

impl<'a> Request<'a> {
    fn parse(target: Target, props: &'a Props<'a>) -> Result<Self> {
        let mut request = Self::default();
        let mut seeds = Vec::new();
        for (key, value) in props.iter() {
            let key = key.as_str();
            let Some(spec) = target.property(key) else {
                return Err(unsupported(key, "this DOC list property cannot be written"));
            };
            if let Some(old) = request.seen.iter().find(|name| **name == spec.name) {
                return Err(conflict(old, key));
            }
            request.seen.push(spec.name);
            if let Some((level, field)) = seed(spec.name) {
                seeds.push((level, field, key, value));
                request.describes = true;
                continue;
            }
            if matches!(target, Target::AddLevel(_) | Target::Level(..)) && spec.name != "ilvl" {
                request.levels[0].set(spec.name, key, value);
                continue;
            }
            match spec.name {
                "type" => {
                    request.kind = Some((token(value, &spec::MULTI_LEVEL_TYPE, key)?, key));
                },
                "name" => {
                    let name = value.as_text().filter(|name| !name.is_empty());
                    let name = name.ok_or_else(|| {
                        marks_write::invalid("a list needs a non-empty name", key)
                    })?;
                    request.name = Some((name, key));
                },
                "id" | "ilvl" => {
                    let first = i64::from(matches!(target, Target::AddInstance));
                    let last = if spec.name == "ilvl" {
                        8
                    } else {
                        i64::from(i32::MAX)
                    };
                    request.id = Some((integer(value, key, first, last)?, key));
                    continue;
                },
                "abstractNumId" => {
                    let id = integer(value, key, 0, i64::from(i32::MAX))?;
                    request.definition = Some((id, key));
                    continue;
                },
                "continue" => {
                    request.continues = marks_write::boolean(value, key)?;
                    continue;
                },
                "format" => request.format = Some((number_format(value, key)?, key)),
                "text" | "indent" => request.levels[0].set(spec.name, key, value),
                "start" => {
                    request.levels[0].set("start", key, value);
                    if matches!(target, Target::AddInstance) {
                        request.start(0, key, value)?;
                        continue;
                    }
                },
                _ => {
                    let level = spec.name.as_bytes().last().map_or(0, |digit| digit - b'0');
                    request.start(level, key, value)?;
                    continue;
                },
            }
            request.describes = true;
        }
        for (level, field, key, value) in seeds {
            // A key without a level wins over the same key of the first one.
            if level != 0 || field != "format" || request.format.is_none() {
                request.levels[usize::from(level)].set(field, key, value);
            }
        }
        Ok(request)
    }

    fn start(&mut self, level: u8, key: &'a str, value: &PropValue<'_>) -> Result<()> {
        let number = integer(value, key, 0, 32_767)? as u16;
        match self.starts.iter().find(|(other, ..)| *other == level) {
            Some((_, old, first)) if *old != number => return Err(conflict(first, key)),
            Some(_) => {},
            None => self.starts.push((level, number, key)),
        }
        Ok(())
    }

    /// Change `definition` and store it at `index`.
    fn define(
        self,
        group: &mut ListEdits<'_>,
        index: usize,
        mut definition: ListDefinition,
        adding: bool,
    ) -> Result<bool> {
        if let Some((kind, key)) = self.kind {
            definition
                .set_kind(kind == "singleLevel", kind == "hybridMultilevel")
                .map_err(|_error| {
                    unsupported(key, "deeper levels of this DOC list can be in use")
                })?;
        }
        let simple = adding && matches!(self.kind, Some(("singleLevel", _)));
        for (index, level) in (0..9).zip(&self.levels) {
            let format = self.format.filter(|_| !(simple && index != 0));
            if format.is_some() || level.0.iter().any(Option::is_some) {
                level.apply(group, &mut definition, index, format)?;
            }
        }
        group
            .write_definition(index, definition, self.name.map(|(name, _)| name))
            .map_err(|error| match self.name {
                Some((_, key)) if group.property().is_some() => unsupported(
                    key,
                    "a DOC list name is unique and has at most 255 characters",
                ),
                _ => error.into(),
            })
    }
}

/// Split a `level<N>.*` key.
fn seed(name: &'static str) -> Option<(u8, &'static str)> {
    let (level, field) = name.strip_prefix("level")?.split_once('.')?;
    Some((level.parse().ok()?, field))
}

/// The path of an element below `/numbering`, given by names and indexes.
fn numbering_path(steps: &[(&'static str, usize)]) -> Path<'static> {
    let mut path = vec![Step::new("numbering")];
    for &(name, index) in steps {
        path.push(Step::new(name).with(Predicate::Index(Position::new(index))));
    }
    Path::from_steps(path)
}

#[cold]
#[inline(never)]
fn fail(code: Code, key: Option<&str>, message: &'static str) -> Error {
    let error = Error::new(code, message).with_format(FileFormat::Doc);
    match key {
        Some(key) => error.with_property_wire(key),
        None => error,
    }
}

fn gone() -> Error {
    fail(Code::PathNotFound, None, "the DOC list is gone")
}

/// Stage one command. Nothing is staged when it is refused.
fn assign(
    group: &mut ListEdits<'_>,
    target: Target,
    props: &Props<'_>,
    limits: &SemanticLimits,
) -> Result<(bool, Option<Path<'static>>)> {
    super::limit(LimitKind::Operations, props.len(), limits.max_operations())?;
    let request = Request::parse(target, props)?;
    let next = match target {
        Target::AddInstance => group.instances() + 1,
        _ => group.definitions(),
    };
    if matches!(target, Target::AddInstance | Target::AddDefinition)
        && let Some((id, key)) = request.id
        && usize::try_from(id) != Ok(next)
    {
        return Err(unsupported(key, "DOC numbers its lists in order"));
    }
    match target {
        Target::AddDefinition => {
            let bullet = matches!(request.format, Some((NumberFormat::Bullet, _)));
            request.define(group, next, ListDefinition::new(bullet), true)?;
            Ok((true, Some(numbering_path(&[("abstractNum", next)]))))
        },
        Target::Definition(index) => {
            let definition = group.definition(index).ok_or_else(gone)?;
            Ok((request.define(group, index, definition, false)?, None))
        },
        Target::AddLevel(index) | Target::Level(index, _) => {
            let mut definition = group.definition(index).ok_or_else(gone)?;
            let [level, ..] = request.levels;
            let ilvl = if let Target::Level(_, ilvl) = target {
                group.start(index, ilvl).ok_or_else(gone)?;
                ilvl
            } else {
                let (ilvl, key) = request.id.ok_or_else(|| {
                    fail(
                        Code::MissingProperty,
                        Some("ilvl"),
                        "a new numbering level needs its ilvl (0-8)",
                    )
                })?;
                let ilvl = ilvl as u8;
                (definition.reset_level(ilvl))
                    .map_err(|_error| unsupported(key, "this DOC list has only level zero"))?;
                ilvl
            };
            level.apply(group, &mut definition, ilvl, None)?;
            let changed = group.write_definition(index, definition, None)?;
            let path = (target.adds())
                .then(|| numbering_path(&[("abstractNum", index), ("level", usize::from(ilvl))]));
            Ok((changed || target.adds(), path))
        },
        Target::Instance(index) => {
            if index >= group.instances() {
                return Err(gone());
            }
            let Some((definition, key)) = known(group, &request)? else {
                return Ok((false, None));
            };
            let changed = group.retarget(index, definition).map_err(|_error| {
                unsupported(
                    key,
                    "this DOC list cannot switch to the selected definition",
                )
            })?;
            Ok((changed, None))
        },
        Target::AddInstance => {
            let named = known(group, &request)?;
            if let Some((_, key)) = named
                && request.describes
            {
                return Err(fail(
                    Code::InvalidArgument,
                    Some(key),
                    "a numbering instance names its definition or describes a new one, not both",
                ));
            }
            if next > 2046 {
                return Err(fail(
                    Code::UnsupportedCapability,
                    None,
                    "a DOC document has at most 2046 numbering instances",
                ));
            }
            if named.is_none() && !request.describes {
                return Err(fail(
                    Code::MissingProperty,
                    Some("abstractNumId"),
                    "a new numbering instance needs the definition it instantiates",
                )
                .with_suggestion(
                    "or describe a new definition with format, text or level<N>.* keys",
                ));
            }
            let wanted = request.starts.clone();
            let continues = request.continues;
            let simple = matches!(request.kind, Some(("singleLevel", _)));
            for &(level, _, key) in &wanted {
                let available = match named {
                    Some((definition, _)) => group.start(definition, level).is_some(),
                    None => level == 0 || !simple,
                };
                if !available {
                    return Err(unsupported(key, "this DOC list has only level zero"));
                }
            }
            let definition = if let Some((definition, _)) = named {
                definition
            } else {
                // The definition is useless without its instance.
                group.admit(2)?;
                let index = group.definitions();
                let bullet = matches!(request.format, Some((NumberFormat::Bullet, _)));
                request.define(group, index, ListDefinition::new(bullet), true)?;
                index
            };
            let mut starts: Vec<_> = wanted.iter().map(|&(l, start, _)| (l, start)).collect();
            if named.is_none() {
                // Nothing else uses the definition, so its own numbers need
                // no override. LibreOffice splits lists that repeat them.
                starts.retain(|(level, start)| {
                    group.start(definition, *level) != Some(u32::from(*start))
                });
            } else if !continues && starts.iter().all(|(level, _)| *level != 0) {
                // A new instance restarts at the first number of its
                // definition unless it continues the list.
                let first = group.start(definition, 0).unwrap_or(1).min(32_767);
                starts.push((0, first as u16));
            }
            starts.sort_unstable();
            let index = group.add_instance(definition, &starts)?;
            Ok((true, Some(numbering_path(&[("num", index)]))))
        },
    }
}

/// The existing definition a command names.
fn known<'a>(group: &ListEdits<'_>, request: &Request<'a>) -> Result<Option<(usize, &'a str)>> {
    let Some((id, key)) = request.definition else {
        return Ok(None);
    };
    match usize::try_from(id)
        .ok()
        .filter(|id| *id < group.definitions())
    {
        Some(id) => Ok(Some((id, key))),
        None => Err(marks_write::invalid(
            "no numbering definition has this identifier",
            key,
        )),
    }
}

impl Doc {
    /// The list, level or instance that a path names.
    pub(super) fn list_target(&self, target: &TargetArg<'_>) -> Result<Option<Target>> {
        let Some(path) = target.path() else {
            return Ok(None);
        };
        if !matches!(path.path().steps(), [root, _, ..] if root.name().eq_ignore_ascii_case("numbering"))
        {
            return Ok(None);
        }
        let node = crate::path::resolve::get(&Nav::new(self), path)?;
        Ok(match node.item() {
            Item::Num(index) => Some(Target::Instance(*index)),
            Item::AbstractNum(index) => Some(Target::Definition(*index)),
            Item::Level {
                definition, level, ..
            } => Some(Target::Level(*definition, level.level)),
            _ => None,
        })
    }

    pub(super) fn add_list(
        &self,
        parent: &super::Node<'_>,
        node: &NewNode<'_>,
        limits: &SemanticLimits,
    ) -> Result<Option<(WriteCommit, Path<'static>)>> {
        let definition = match parent.item() {
            Item::AbstractNum(index) => Some(*index),
            _ if parent.element_kind() == spec::Kind::Numbering => None,
            _ => return Ok(None),
        };
        let Some(target) = Target::adding(definition, node.kind_name()) else {
            return Ok(None);
        };
        if !matches!(node.placement(), None | Some(crate::Placement::End)) {
            return Err(fail(
                Code::UnsupportedCapability,
                None,
                "DOC lists are appended in the order of their numbers",
            ));
        }
        let (commit, path) = self.write_list(target, node.props(), limits)?;
        Ok(path.map(|path| (commit, path)))
    }

    pub(super) fn remove_list(
        &self,
        path: &TargetArg<'_>,
        limits: &SemanticLimits,
    ) -> Result<Option<WriteCommit>> {
        let Some(target @ (Target::Definition(_) | Target::Instance(_))) =
            self.list_target(path)?
        else {
            return Ok(None);
        };
        let mut edit = self.native_edit(limits)?;
        let mut group = edit.lists().map_err(|error| {
            use litchi_doc::body_text::{Error::Refused, Refusal};
            use litchi_doc::package::edit::Error::Body;
            match error {
                Body(Refused(reason @ Refusal::PropertyModifiers)) => {
                    Error::new(Code::UnsupportedCapability, reason.to_string())
                        .with_format(FileFormat::Doc)
                },
                _ => error.into(),
            }
        })?;
        target.remove(&mut group, limits)?;
        group.finish()?;
        self.publish(edit, 1, limits).map(Some)
    }

    pub(super) fn write_list(
        &self,
        target: Target,
        props: &Props<'_>,
        limits: &SemanticLimits,
    ) -> Result<(WriteCommit, Option<Path<'static>>)> {
        let mut edit = self.native_edit(limits)?;
        let mut group = edit.lists()?;
        let (_, path) = assign(&mut group, target, props, limits)?;
        group.finish()?;
        Ok((self.publish(edit, props.len(), limits)?, path))
    }

    /// Stage the longest prefix of list commands and publish it at once.
    /// None asks for each item to be applied alone.
    pub(crate) fn list_group(
        &self,
        items: &[BatchItem<'_>],
        limits: &SemanticLimits,
        skip: Option<Skip>,
        report: &mut Report<'_>,
    ) -> Option<(Option<WriteCommit>, usize)> {
        self.check_source_for_write().ok()?;
        let mut edit = self.native_edit(limits).ok()?;
        let mut group = edit.lists().ok()?;
        let mut done = Vec::new();
        for item in items {
            let (target, props) = match item.doc_list_change() {
                Some(ListChange::Write(target, props)) => (target, props),
                Some(ListChange::Remove(target)) => {
                    if target.remove(&mut group, limits).is_err() {
                        break;
                    }
                    done.push((true, None, Vec::new()));
                    continue;
                },
                None => break,
            };
            let mut path = None;
            let staged = skipping(props, skip, target.adds(), &mut |props| {
                let (changed, added) = assign(&mut group, target, props, limits)?;
                path = added;
                Ok(changed)
            });
            let Ok((changed, warnings)) = staged else {
                break;
            };
            done.push((changed, path, warnings));
        }
        let count = done.len();
        if count == 0 {
            return Some((None, 0));
        }
        group.finish().ok()?;
        let commit = self.publish(edit, count, limits).ok()?;
        self.check_source_for_write().ok()?;
        for (changed, path, warnings) in done {
            report(changed, path, warnings);
        }
        Some((Some(commit), count))
    }
}
