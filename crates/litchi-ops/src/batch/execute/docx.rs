//! Shared publication for consecutive DOCX edits and the lists of a dump.
use std::collections::HashMap;

use super::{
    Applied, BatchItem, BatchMode, BatchOp, Edit, FileFormat, ItemResult, Options, Result, Verb,
    admit, apply_item, fatal, fields,
};
use crate::format::docx::ListAdd;
use crate::props::PropValue;

/// The new identifiers of the lists whose own were in use.
#[derive(Default)]
pub(super) struct Lists {
    ids: HashMap<i64, i64>,
    occupied: bool,
    imported: bool,
}

const DEFINITION: &str = "/numbering/abstractNum[@id=";

/// An `add` under `/numbering`, in the form that a dump gives it.
fn list_add<'a>(item: &'a BatchItem<'_>) -> Option<ListAdd<'a>> {
    let parent = item.parent.as_deref()?;
    if Verb::of(item) != Verb::Add || !parent.starts_with("/numbering") {
        return None;
    }
    fields(item, &["parent", "type", "props"]).ok()?;
    let props = item.props.as_ref()?;
    if let Some(definition) = parent.strip_prefix(DEFINITION) {
        let id = definition.strip_suffix(']')?.parse().ok()?;
        return (item.kind.as_deref() == Some("level")).then_some(ListAdd::Level(id, props));
    }
    match (parent, item.kind.as_deref()?) {
        ("/numbering", "abstractNum") => Some(ListAdd::Definition(props)),
        ("/numbering", "num") => Some(ListAdd::Instance(props)),
        _ => None,
    }
}

pub(super) fn candidate(item: &BatchItem<'_>) -> bool {
    list_add(item).is_some()
}

/// Check the same prefix as replay, after the dump version declaration.
/// List definitions have their own admission path.
pub(in crate::batch) fn permits_stories(items: &[BatchItem<'_>]) -> bool {
    let mut lists = Lists::default();
    for item in items.iter().skip(1) {
        if !candidate(item) {
            lists.observe(item);
        }
    }
    !lists.occupied
}

impl Lists {
    // Only the ordinary commands emitted before the final story item may
    // precede it. A staged story, section edit or second import is not a
    // template, even if the original file was blank.
    pub(super) fn observe(&mut self, item: &BatchItem<'_>) {
        let path = item.path.as_deref().unwrap_or_default();
        let parent = item.parent.as_deref().unwrap_or_default();
        self.occupied |= !match item.command.as_str() {
            "add" => {
                matches!(
                    (parent, item.kind.as_deref()),
                    ("/styles", Some("style")) | ("/body", Some("paragraph" | "table"))
                ) || parent.starts_with("/body/")
                    && matches!(
                        item.kind.as_deref(),
                        Some("run" | "paragraph" | "tab" | "break")
                    )
            },
            "set" => {
                path.starts_with("/body/")
                    || path.starts_with("/styles/")
                    || path == "/metadata"
                        && item
                            .props
                            .as_ref()
                            .is_some_and(|props| !crate::find::requested(props))
                    || path == "/"
                        && item.props.as_ref().is_some_and(|p| {
                            p.iter().all(|(k, _)| {
                                matches!(
                                    k.as_str(),
                                    "evenAndOddHeaders" | "locale" | "compatibility.mode"
                                ) || k.as_str().starts_with("docDefaults.")
                                    || k.as_str().starts_with("theme.")
                            })
                        })
            },
            "remove" => path.starts_with("/body/tbl["),
            _ => false,
        };
    }

    /// Name the lists of this batch as they are named in the document.
    pub(super) fn rename(&self, item: &mut BatchItem<'_>) {
        let Some(props) = item.props.as_mut().filter(|_| !self.ids.is_empty()) else {
            return;
        };
        props.retain(&mut |key, value| {
            if key.eq_ignore_ascii_case("numId") {
                let id = match &*value {
                    PropValue::Int(id) => Some(*id),
                    text => text.as_text().and_then(|id| id.trim().parse().ok()),
                };
                if let Some(id) = id.and_then(|id| self.ids.get(&id)) {
                    *value = PropValue::Int(*id);
                }
            }
            true
        });
    }

    #[inline(never)]
    pub(super) fn apply(
        &mut self,
        edit: &mut Edit,
        items: &[BatchItem<'_>],
        options: &Options,
        results: &mut Vec<ItemResult>,
    ) -> Result<()> {
        let group: Vec<_> = items.iter().filter_map(list_add).collect();
        if group.len() == items.len()
            && let Some((paths, renamed)) = edit.docx_lists(&group)?
        {
            self.ids.extend(renamed);
            results.extend(paths.into_iter().map(|path| {
                ItemResult::Applied(Applied {
                    path: Some(Box::new(path)),
                    changed: true,
                    warnings: Box::default(),
                    found: 0,
                })
            }));
            return Ok(());
        }
        for item in items {
            let index = results.len();
            let format = Some(FileFormat::Docx);
            let applied = apply_item(format, edit, Verb::Add, item, options.unsupported, index);
            results.push(match applied.map_err(|error| error.with_item(index)) {
                Ok(applied) => ItemResult::Applied(applied),
                Err(error) if options.mode == BatchMode::Atomic || fatal(&error) => {
                    return Err(error);
                },
                Err(error) => ItemResult::Failed(error),
            });
        }
        Ok(())
    }
}

pub(super) fn replay_append(item: &BatchItem<'_>) -> bool {
    // A list reference must first pass through the dump's ID remapping.
    Verb::of(item) == Verb::Add
        && match (item.parent.as_deref(), item.kind.as_deref()) {
            (Some("/body"), Some("paragraph")) => true,
            (Some(path), Some("run")) => path.starts_with("/body/p["),
            _ => false,
        }
        && item.before.is_none()
        && item.props.as_ref().is_none_or(|p| {
            !p.iter().any(|(k, _)| {
                k.eq_ignore_ascii_case("numId") || k.eq_ignore_ascii_case("revision.author")
            })
        })
}

/// Whether this item shares the preceding best-effort staging window.
/// An item too large even on its own leaves the next window empty.
pub(in crate::batch) fn continues_append(item: &BatchItem<'_>, room: &mut usize) -> bool {
    if !replay_append(item) {
        *room = 0;
        return false;
    }
    if super::buffer::fits(item, room) {
        return true;
    }
    *room = crate::transaction::SemanticLimits::default().max_staged_bytes();
    if !super::buffer::fits(item, room) {
        *room = 0;
    }
    false
}

/// Whether both modes can use the same append groups. Tables and styles
/// finish a group in either mode. Atomic replay can also combine several
/// runs at one cell paragraph, so keep those on the separate estimate.
pub(in crate::batch) fn shared_appends(items: &[BatchItem<'_>]) -> bool {
    let Some((meta, rest)) = items.split_first() else {
        return false;
    };
    if meta.dump_version != Some(2) {
        return false;
    }
    let limit = crate::transaction::SemanticLimits::default().max_staged_bytes();
    let mut budget = limit;
    let mut previous = None;
    for item in rest {
        if replay_append(item) {
            if !super::buffer::fits(item, &mut budget) {
                return false;
            }
        } else {
            match (
                item.command.as_str(),
                item.kind.as_deref(),
                item.parent.as_deref(),
            ) {
                ("add", Some("table"), Some("/body"))
                | ("add", Some("style"), Some("/styles"))
                | ("import", Some("wordStories"), _) => {},
                ("add", Some("run"), Some(p))
                    if p.starts_with("/body/tbl[") && Some(p) != previous => {},
                _ => return false,
            }
            budget = limit;
        }
        previous = item.parent.as_deref();
    }
    true
}

pub(super) fn independent(item: &BatchItem<'_>, verb: Verb) -> bool {
    let candidate = match verb {
        Verb::Set => item
            .path
            .as_deref()
            .is_some_and(|p| p.starts_with("/field[")),
        Verb::Add => {
            item.parent.as_deref() == Some("/body")
                && matches!(item.kind.as_deref(), Some("p" | "paragraph"))
                && (item.before.is_some()
                    || item.props.as_ref().is_some_and(|props| {
                        props
                            .iter()
                            .any(|(k, _)| k.eq_ignore_ascii_case("revision.author"))
                    }))
        },
        _ => false,
    };
    candidate && Verb::of(item) == verb
}

pub(super) fn apply(
    edit: &mut Edit,
    verb: Verb,
    items: &[BatchItem<'_>],
    options: &Options,
    results: &mut Vec<ItemResult>,
) -> Result<()> {
    let format = Some(FileFormat::Docx);
    if let [item] = items {
        let i = results.len();
        let applied = apply_item(format, edit, verb, item, options.unsupported, i);
        results.push(match applied.map_err(|e| e.with_item(i)) {
            Ok(done) => ItemResult::Applied(done),
            Err(e) if options.mode == BatchMode::Atomic || fatal(&e) => return Err(e),
            Err(e) => ItemResult::Failed(e),
        });
    } else if let Some(done) = edit.docx_group(items.len(), verb == Verb::Add, |file, budget| {
        if verb == Verb::Add {
            let insert = if items[0].before.is_some() {
                crate::format::docx::Docx::insert_before_group
            } else {
                crate::format::docx::Docx::tracked_appends
            };
            let (commit, paths) = insert(file, items, budget, &mut |item| {
                let BatchOp::Add { parent, node } = admit(verb, item, format).ok()? else {
                    return None;
                };
                Some((parent, node))
            })?;
            let done: Vec<_> = paths
                .into_iter()
                .map(|path| {
                    ItemResult::Applied(Applied {
                        path: Some(Box::new(path)),
                        changed: true,
                        warnings: Box::default(),
                        found: 0,
                    })
                })
                .collect();
            return Some((commit, done));
        }
        use litchi_core::selector::Predicate;
        let mut fields = Vec::with_capacity(items.len());
        for item in items {
            let BatchOp::Set { target, .. } = admit(verb, item, format).ok()? else {
                return None;
            };
            let [field] = target.path()?.path().steps() else {
                return None;
            };
            let [Predicate::Index(index)] = field.predicates() else {
                return None;
            };
            fields.push((index.get(), item.props.as_ref()?));
        }
        let (commit, changed) = file.set_field_group(&fields, budget)?;
        let done: Vec<_> = changed
            .into_iter()
            .map(|changed| {
                ItemResult::Applied(Applied {
                    path: None,
                    changed,
                    warnings: Box::default(),
                    found: 0,
                })
            })
            .collect();
        Some((commit, done))
    })? {
        results.extend(done);
    } else {
        // Resolve overlaps against the preceding edits. Individual failures go
        // through normal warning handling and keep their original item index.
        let (left, right) = items.split_at(items.len() / 2);
        apply(edit, verb, left, options, results)?;
        apply(edit, verb, right, options, results)?;
    }
    Ok(())
}

/// A dump addresses new paragraphs and tables starting at one. Translate
/// their descendants before grouping commands, including when the list of
/// commands is longer than the staging window. Plain batches are absolute.
pub(super) fn batch<'i>(
    file: &crate::File,
    doc: &crate::format::docx::Docx,
    source: &mut dyn Iterator<Item = (usize, BatchItem<'i>)>,
    options: &Options,
) -> Result<super::BatchCommit> {
    // run_stream admits the transaction before polling the caller's
    // iterator. Inspect the version lazily so a refusal consumes nothing.
    let mut offsets = None;
    let mut added = [0, 0];
    let mut appended = source.map(|(index, mut item)| {
        if index == 0 && item.dump_version == Some(2) {
            offsets = doc.dump_offsets().ok().filter(|&counts| counts != (0, 0));
        }
        let Some((paragraphs, tables)) = offsets else {
            return (index, item);
        };
        if item.command == "add" && item.parent.as_deref() == Some("/body") {
            match item.kind.as_deref() {
                Some("paragraph") => added[0] += 1,
                Some("table") => added[1] += 1,
                _ => {},
            }
        } else if item.command == "import" {
            // Later commands can address the blocks of the import as well.
            for (key, value) in item.props.iter().flat_map(|props| props.iter()) {
                let Some(xml) = value
                    .as_text()
                    .filter(|_| key.as_str().starts_with("block/"))
                else {
                    continue;
                };
                let tag = xml
                    .split([' ', '>', '/', '\n', '\t', '\r'])
                    .next()
                    .unwrap_or_default();
                match tag.rsplit([':', '<']).next() {
                    Some("p") => added[0] += 1,
                    Some("tbl") => added[1] += 1,
                    _ => {},
                }
            }
        } else if matches!(item.command.as_str(), "add" | "set" | "remove") {
            for path in [&mut item.parent, &mut item.path].into_iter().flatten() {
                let (head, offset, count) = if path.starts_with("/body/tbl[") {
                    ("/body/tbl[", tables, added[1])
                } else {
                    ("/body/p[", paragraphs, added[0])
                };
                if offset != 0
                    && let Some((n, tail)) = path.strip_prefix(head).and_then(|s| s.split_once(']'))
                    && let Ok(n) = n.parse::<usize>()
                    && (1..=count).contains(&n)
                {
                    *path = format!("{head}{}]{tail}", n + offset).into();
                }
            }
        }
        (index, item)
    });
    file.run_stream(&mut appended, options)
}

// Headers and footers require replacing the existing section. Body
// attachments instead have their own checked, collision-free relationships.
fn appendable(props: &crate::Props<'_>) -> bool {
    props.get(crate::Key::wire("styles")).is_some()
        && !props
            .iter()
            .any(|(k, _)| k.as_str().starts_with("header/") || k.as_str().starts_with("footer/"))
}

pub(super) fn stories(
    original: &crate::format::docx::Docx,
    edit: &mut Edit,
    item: &BatchItem<'_>,
    lists: &mut Lists,
) -> Result<Applied> {
    if std::mem::replace(&mut lists.imported, true) {
        return Err(super::pending(
            "DOCX stories can only follow ordinary dump items, once",
        ));
    }
    fields(item, &["path", "type", "props"])?;
    let props = item
        .props
        .as_ref()
        .ok_or_else(|| super::missing("missing Word stories"))?;
    let prefix = original.story_prefix()?.or(lists.occupied.then_some(0));
    if item.path.as_deref() != Some("/") || prefix.is_some() && !appendable(props) {
        return Err(super::pending(
            "To replay linked Word stories, create a blank DOCX first",
        ));
    }
    let (warnings, changed) = edit.isolated(|edit| edit.docx_stories(props, &lists.ids, prefix))?;
    Ok(Applied {
        path: None,
        changed,
        warnings: match edit.wire_item {
            Some(index) => warnings.into_iter().map(|w| w.with_item(index)).collect(),
            None => warnings.into_boxed_slice(),
        },
        found: 0,
    })
}

/// These moves need the current document even to validate their placement.
/// Keep them out of the ordinal-only paragraph reorder run.
pub(super) fn extended_move(item: &BatchItem<'_>) -> bool {
    item.props.is_some()
        || item.parent.is_some()
        || item.to.is_some() && (item.before.is_some() || item.after.is_some())
}

pub(super) fn move_item(edit: &mut Edit, item: &BatchItem<'_>) -> Result<()> {
    use super::{aliases, invalid, placement, required};
    use crate::{PathArg, Placement};

    item.validate()?;
    fields(
        item,
        &["path", "parent", "to", "index", "after", "before", "props"],
    )?;
    let path = PathArg::parse(required(item.path.as_deref(), "move requires path")?)?;
    let parent = aliases(
        item.to.as_deref(),
        item.parent.as_deref(),
        "move accepts either parent or to",
    )?;
    let mut to = placement(item, false)?;
    if let Some(parent) = parent {
        match &to {
            Placement::Before(anchor) | Placement::After(anchor) => {
                // Aliases and identity predicates may spell the same parent differently.
                let expected = edit.get(parent)?.positional_path().to_path().into_owned();
                let sibling = edit.get(anchor.clone())?;
                if sibling
                    .positional_path()
                    .to_path()
                    .steps()
                    .split_last()
                    .map(|(_, p)| p)
                    != Some(expected.steps())
                {
                    return Err(invalid(
                        "choose a before or after anchor directly under the move parent",
                    ));
                }
            },
            Placement::Position(position) => to = Placement::inside_at(parent, *position)?,
            _ => to = Placement::inside(parent)?,
        }
    }
    if let Some(props) = item.props.as_ref().filter(|p| !p.is_empty()) {
        edit.move_docx(path, to, props)
    } else {
        edit.move_to(path, to)
    }
}
