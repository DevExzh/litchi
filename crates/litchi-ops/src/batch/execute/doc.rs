//! Consecutive direct DOC settings keep one pair of history endpoints.

use super::{
    Applied, BatchItem, BatchMode, Edit, FileFormat, ItemResult, Options, Result, TargetArg,
    TransactionError, Unsupported, Verb, apply_item, fatal, set_fields, warnings::without_refused,
};
use crate::format::doc::ListTarget;
use litchi_core::selector::Predicate;

pub(super) fn candidate(item: &BatchItem<'_>, replay: bool) -> bool {
    match Verb::of(item) {
        Verb::Set => item.path.as_deref().is_some_and(|s| {
            s == "/"
                || ["/section[", "/styles/", LISTS]
                    .iter()
                    .any(|root| s.starts_with(root))
        }),
        Verb::Remove => item
            .path
            .as_deref()
            .is_some_and(|s| s.starts_with("/styles/") || s.starts_with(LISTS)),
        Verb::Add => {
            replay && item.kind.as_deref() == Some("comment")
                || item.is_section_add()
                || item.parent.as_deref() == Some("/styles")
                    && item.kind.as_deref() == Some("style")
                || (item.parent.as_deref())
                    .is_some_and(|s| s == "/numbering" || s.starts_with(LISTS))
        },
        _ => false,
    }
}

const LISTS: &str = "/numbering/";

/// One command on the list tables.
pub(crate) enum ListChange<'a> {
    Write(ListTarget, &'a crate::Props<'a>),
    Remove(ListTarget),
}

/// The steps below `/numbering`: a name and an index each.
fn list_steps(path: &str) -> Option<(String, usize, Option<usize>)> {
    let target = TargetArg::parse(path).ok()?;
    let [root, steps @ ..] = target.path()?.path().steps() else {
        return None;
    };
    let index = |step: &litchi_core::selector::Step<'_>| match step.predicates() {
        [Predicate::Index(index)] => Some(index.get()),
        _ => None,
    };
    if !root.name().eq_ignore_ascii_case("numbering") || !root.predicates().is_empty() {
        return None;
    }
    Some(match steps {
        [step] => (step.name().to_ascii_lowercase(), index(step)?, None),
        [step, level]
            if ["level", "lvl"]
                .iter()
                .any(|k| level.name().eq_ignore_ascii_case(k)) =>
        {
            (
                step.name().to_ascii_lowercase(),
                index(step)?,
                Some(index(level)?),
            )
        },
        _ => return None,
    })
}

/// One command on the stylesheet, with the id of the style it names.
pub(crate) enum StyleChange<'a> {
    Defaults(&'a crate::Props<'a>),
    Add(&'a crate::Props<'a>),
    Set(&'a str, &'a crate::Props<'a>),
    Remove(&'a str),
}

/// The remaining properties after the one a refusal names, in warning mode.
pub(crate) type Skip = for<'a> fn(&crate::Props<'a>, &crate::Error) -> Option<crate::Props<'a>>;

fn default_key(name: &str) -> bool {
    ["autoSpaceDE", "autoSpaceDN", "kinsoku", "overflowPunct"]
        .iter()
        .any(|p| name.eq_ignore_ascii_case(p))
        || name
            .get(.."docDefaults.".len())
            .is_some_and(|s| s.eq_ignore_ascii_case("docDefaults."))
}

impl BatchItem<'_> {
    pub(crate) fn doc_comment(&self) -> Option<(litchi_core::Position, &crate::Props<'_>)> {
        if self.kind.as_deref() != Some("comment") || Verb::of(self) != Verb::Add {
            return None;
        }
        super::fields(self, &["parent", "type", "props"]).ok()?;
        let index = self
            .parent
            .as_deref()?
            .strip_prefix("/body/p[")?
            .strip_suffix(']')?;
        if !index.bytes().all(|b| b.is_ascii_digit()) || index.starts_with('0') {
            return None;
        }
        Some((
            litchi_core::Position::new(index.parse::<usize>().ok()?.checked_sub(1)?),
            self.props.as_ref()?,
        ))
    }

    pub(crate) fn is_section_add(&self) -> bool {
        self.kind
            .as_deref()
            .is_some_and(crate::format::doc::section_name)
            && matches!(Verb::of(self), Verb::Add)
    }

    pub(crate) fn doc_section_add(&self) -> Option<(crate::path::PathArg<'_>, crate::NewNode<'_>)> {
        if !self.is_section_add() {
            return None;
        }
        let super::BatchOp::Add { parent, node } =
            super::admit(Verb::Add, self, Some(FileFormat::Doc)).ok()?
        else {
            return None;
        };
        matches!(node.placement(), None | Some(crate::Placement::End)).then_some((parent, node))
    }

    pub(crate) fn doc_list_change(&self) -> Option<ListChange<'_>> {
        match Verb::of(self) {
            Verb::Add => {
                super::fields(self, &["parent", "type", "props"]).ok()?;
                let parent = match self.parent.as_deref()? {
                    "/numbering" => None,
                    path => match list_steps(path)? {
                        (name, index, None) if name == "abstractnum" => Some(index),
                        _ => return None,
                    },
                };
                let target = ListTarget::adding(parent, self.kind.as_deref()?)?;
                Some(ListChange::Write(target, self.props.as_ref()?))
            },
            Verb::Set => {
                let (path, props) = set_fields(self).ok()?;
                if !path.starts_with(LISTS) || crate::find::requested(props) {
                    return None;
                }
                let target = match list_steps(path)? {
                    (name, index, None) if name == "num" => ListTarget::Instance(index),
                    (name, index, None) if name == "abstractnum" => ListTarget::Definition(index),
                    (name, index, Some(level)) if name == "abstractnum" => {
                        ListTarget::Level(index, u8::try_from(level).ok()?)
                    },
                    _ => return None,
                };
                Some(ListChange::Write(target, props))
            },
            Verb::Remove => {
                let path = super::remove_fields(self).ok()?;
                if !path.starts_with(LISTS) {
                    return None;
                }
                Some(ListChange::Remove(match list_steps(path)? {
                    (name, index, None) if name == "num" => ListTarget::Instance(index),
                    (name, index, None) if name == "abstractnum" => ListTarget::Definition(index),
                    _ => return None,
                }))
            },
            _ => None,
        }
    }

    pub(crate) fn doc_style_change(&self) -> Option<StyleChange<'_>> {
        fn id(path: &str) -> Option<&str> {
            path.strip_prefix("/styles/")
                .filter(|id| !id.is_empty() && id.chars().all(|c| c.is_alphanumeric() || c == '_'))
        }
        Some(match Verb::of(self) {
            Verb::Add if self.parent.as_deref() == Some("/styles") => {
                super::fields(self, &["parent", "type", "props"]).ok()?;
                StyleChange::Add(self.props.as_ref()?)
            },
            Verb::Remove => StyleChange::Remove(id(super::remove_fields(self).ok()?)?),
            Verb::Add => return None,
            _ => {
                let (path, props) = set_fields(self).ok()?;
                if crate::find::requested(props) {
                    return None;
                }
                if path == "/"
                    && !props.is_empty()
                    && props.iter().all(|(k, _)| default_key(k.as_str()))
                {
                    return Some(StyleChange::Defaults(props));
                }
                StyleChange::Set(id(path)?, props)
            },
        })
    }

    pub(crate) fn doc_assignment(&self) -> Option<(Option<usize>, &crate::Props<'_>)> {
        let (path, props) = set_fields(self).ok()?;
        if crate::find::requested(props) {
            return None;
        }
        if path == "/" {
            // A mixed style and layout change needs its own native edit.
            return (!props.iter().any(|(key, _)| {
                default_key(key.as_str()) || key.as_str().eq_ignore_ascii_case("recalcFields")
            }))
            .then_some((None, props));
        }
        let target = TargetArg::parse(path).ok()?;
        let [step] = target.path()?.path().steps() else {
            return None;
        };
        let [Predicate::Index(i)] = step.predicates() else {
            return None;
        };
        Some((Some(i.get()), props))
    }
}

#[inline(never)]
pub(super) fn apply(
    edit: &mut Edit,
    items: &[BatchItem<'_>],
    options: &Options,
    results: &mut Vec<ItemResult>,
) -> Result<()> {
    results.try_reserve(items.len()).map_err(|source| {
        crate::Error::from(TransactionError::Allocation { source }).with_item(results.len())
    })?;
    let mut rest = items;
    let mut retry = false;
    while !rest.is_empty() {
        if !retry && rest.len() > 1 {
            let before = results.len();
            let skip: Option<Skip> = (options.unsupported == Unsupported::Warn)
                .then_some(|props, error| without_refused(Some(FileFormat::Doc), props, error));
            let count = edit.doc_settings(rest, skip, &mut |changed, path, warnings| {
                let index = results.len();
                results.push(ItemResult::Applied(Applied {
                    changed,
                    path: path.map(Box::new),
                    warnings: warnings.into_iter().map(|e| e.with_item(index)).collect(),
                    found: 0,
                }))
            });
            if let Some(count) = count {
                rest = &rest[count..];
                // A preceding run of settings must not separate the first
                // insertion from the other breaks in its group.
                if count > 0
                    && rest
                        .first()
                        .is_some_and(|i| i.is_section_add() || i.doc_comment().is_some())
                {
                    continue;
                }
            } else {
                // The group failed at publication. Diagnose it once in
                // wire order without repeatedly staging a failing suffix.
                results.truncate(before);
                retry = true;
            }
        }
        // A refused assignment closes the prefix. The normal dispatcher
        // handles warning mode and best-effort isolation for this item.
        let Some((item, tail)) = rest.split_first() else {
            break;
        };
        let index = results.len();
        let result = apply_item(
            Some(FileFormat::Doc),
            edit,
            Verb::of(item),
            item,
            options.unsupported,
            index,
        )
        .map_err(|e| e.with_item(index));
        results.push(match result {
            Ok(applied) => ItemResult::Applied(applied),
            Err(e) if options.mode == BatchMode::Atomic || fatal(&e) => return Err(e),
            Err(e) => ItemResult::Failed(e),
        });
        rest = tail;
    }
    Ok(())
}
