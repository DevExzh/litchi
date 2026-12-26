//! The list definitions and instances of a dump, added in one edit.

use std::collections::HashMap;

use super::{
    Commit, Docx, NUM_REGISTRY, NewAbstractNum, NewNum, NumKey, Operation, PartSetter, Path,
    PathStep, Position, Predicate, Props, WorkEdit, admit, bool_of, int_of, numbering_path,
    parse_definition, parse_level, stage,
};
use crate::error::{Error, Result};
use crate::props::PropValue;
use crate::registry::Access;

/// One `add` under `/numbering` that names its identifier.
pub(crate) enum ListAdd<'a> {
    Definition(&'a Props<'a>),
    /// A level of the definition with this identifier.
    Level(i64, &'a Props<'a>),
    Instance(&'a Props<'a>),
}

/// What [`Docx::add_lists`] changed.
pub(crate) struct ListsAdded {
    pub(crate) commit: Commit,
    pub(crate) paths: Vec<Path<'static>>,
    /// The new identifier of each instance whose own was in use.
    pub(crate) renamed: HashMap<i64, i64>,
}

/// Gives each identifier of the group one that the document does not use.
struct Identifiers {
    next: i64,
    new: HashMap<i64, i64>,
}

impl Identifiers {
    /// `next` is free in the document, and what follows the identifiers of
    /// the group is free there too.
    fn new<'a>(next: u32, group: impl Iterator<Item = &'a Props<'a>>) -> Self {
        let last = group.filter_map(|props| {
            let (_, id) = props.iter().find(|(key, _)| *key == "id")?;
            match id {
                PropValue::Int(id) => Some(*id),
                id => id.as_text()?.trim().parse().ok(),
            }
        });
        Self {
            next: i64::from(next).max(last.max().unwrap_or(0).saturating_add(1)),
            new: HashMap::new(),
        }
    }

    /// `None` for an identifier that the group gives twice or that is no
    /// valid one.
    fn assign(&mut self, wanted: i64, used: bool) -> Option<u32> {
        let id = if used { self.next } else { wanted };
        self.next += i64::from(used);
        let before = self.new.insert(wanted, id);
        u32::try_from(id)
            .ok()
            .filter(|id| before.is_none() && *id <= i32::MAX.unsigned_abs())
    }
}

impl Docx {
    /// Add the lists of a dump. An identifier that the document uses already
    /// is replaced by a free one, so that no list joins one of the document.
    /// `None` leaves the commands, and any error in them, to the ordinary
    /// writer.
    pub(crate) fn add_lists(&self, items: &[ListAdd<'_>], budget: usize) -> Option<ListsAdded> {
        self.owner()
            .finish(self.try_add_lists(items, budget))
            .ok()
            .flatten()
    }

    fn try_add_lists(&self, items: &[ListAdd<'_>], budget: usize) -> Result<Option<ListsAdded>> {
        let editor = self.edit_with_snapshot_budget(budget)?;
        let catalog = super::super::numbering(self)?;
        let (old_definitions, old_nums) = catalog.map_or((0, 0), |catalog| {
            (catalog.abstract_nums().len(), catalog.nums().len())
        });
        let mut definition_ids = Identifiers::new(
            catalog.map_or(0, |catalog| catalog.next_abstract_num_id()),
            items.iter().filter_map(|item| match item {
                ListAdd::Definition(props) => Some(*props),
                _ => None,
            }),
        );
        let mut num_ids = Identifiers::new(
            catalog.map_or(1, |catalog| catalog.next_num_id()),
            items.iter().filter_map(|item| match item {
                ListAdd::Instance(props) => Some(*props),
                _ => None,
            }),
        );
        let mut definitions: Vec<NewAbstractNum> = Vec::new();
        let mut places: HashMap<i64, usize> = HashMap::new();
        let mut nums: Vec<NewNum> = Vec::new();
        let mut paths = Vec::with_capacity(items.len());
        for item in items {
            match item {
                ListAdd::Definition(props) => {
                    let (Some(wanted), definition) = parse_definition(props)? else {
                        return Ok(None);
                    };
                    let used = u32::try_from(wanted).is_ok_and(|wanted| {
                        catalog.is_some_and(|catalog| catalog.abstract_num(wanted).is_some())
                    });
                    let Some(id) = definition_ids.assign(wanted, used) else {
                        return Ok(None);
                    };
                    places.insert(wanted, definitions.len());
                    paths.push(numbering_path(
                        "abstractNum",
                        old_definitions + definitions.len(),
                    ));
                    definitions.push(definition.with_id(id));
                },
                ListAdd::Level(definition, props) => {
                    let Some(&place) = places.get(definition) else {
                        return Ok(None);
                    };
                    let level = parse_level(props)?;
                    paths.push(Path::from_steps([
                        PathStep::new("numbering"),
                        PathStep::new("abstractNum")
                            .with(Predicate::Index(Position::new(old_definitions + place))),
                        PathStep::new("level")
                            .with(Predicate::Index(Position::new(level.ilvl().into()))),
                    ]));
                    definitions[place] = definitions[place].clone().with_level(level);
                },
                ListAdd::Instance(props) => {
                    let Some((wanted, definition, starts)) = parse_instance(props)? else {
                        return Ok(None);
                    };
                    let used = u32::try_from(wanted).is_ok_and(|wanted| {
                        catalog.is_some_and(|catalog| catalog.num(wanted).is_some())
                    });
                    let definition = definition_ids.new.get(&definition).copied();
                    let (Some(id), Some(definition)) = (
                        num_ids.assign(wanted, used),
                        definition.and_then(|id| u32::try_from(id).ok()),
                    ) else {
                        return Ok(None);
                    };
                    paths.push(numbering_path("num", old_nums + nums.len()));
                    nums.push(starts.into_iter().fold(
                        NewNum::new(definition).with_id(id),
                        |num, (level, start)| num.with_start_override(level, start),
                    ));
                },
            }
        }
        self.owner().check_source()?;
        let mut edit = WorkEdit::from(self.eager_editor(editor)?)?;
        let WorkEdit::Eager(eager) = &mut edit else {
            return Ok(None);
        };
        if !eager.add_lists(&definitions, &nums).map_err(Error::from)? {
            return Ok(None);
        }
        let mut renamed = num_ids.new;
        renamed.retain(|wanted, id| wanted != id);
        Ok(Some(ListsAdded {
            commit: edit.commit(self)?,
            paths,
            renamed,
        }))
    }
}

/// The identifier, the definition and the restarts of an instance. `None`
/// when it leaves one of them to the ordinary writer.
fn parse_instance(props: &Props<'_>) -> Result<Option<(i64, i64, Vec<(u8, i64)>)>> {
    let mut id = None;
    let mut definition = None;
    let mut starts = Vec::new();
    let mut continues = false;
    for assignment in &admit(&NUM_REGISTRY, Operation::Add, props)? {
        let (Access::Add(PartSetter::Num(key)) | Access::SetAndAdd(PartSetter::Num(key))) =
            assignment.entry.access
        else {
            return Ok(None);
        };
        if matches!(key, NumKey::Template(_)) {
            return Ok(None);
        }
        stage(assignment, Operation::Add, |_, value| {
            match key {
                NumKey::Id => id = int_of(value),
                NumKey::AbstractNumId => definition = int_of(value),
                NumKey::StartOverride(level) => {
                    starts.extend(int_of(value).map(|start| (level, start)));
                },
                NumKey::Continue => continues = bool_of(value).unwrap_or(false),
                NumKey::Template(_) => {},
            }
            Ok(())
        })?;
    }
    // Without either, the new instance restarts as its definition says.
    let explicit = continues || starts.iter().any(|(level, _)| *level == 0);
    Ok(id
        .zip(definition)
        .filter(|_| explicit)
        .map(|(id, definition)| (id, definition, starts)))
}
