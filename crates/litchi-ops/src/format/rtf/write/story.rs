//! Headers, footers and notes, each edited as a document of its own.
//!
//! The paragraphs of a story take every edit that the body takes. Commands
//! on one story share its document, and all documents one publication.

mod placement;
pub(super) use placement::Order;

use super::super::node::Item;
use super::append::Appends;
use super::{
    Code, Commit, Error, FileFormat, LimitKind, NewNode, Path, PathArg, Placement, Position, Props,
    Result, Rtf, RunFormatPatch, RunTables, SemanticLimits, Step, bound, coalesce::name_is,
    formatting, update::unsupported,
};
use crate::format::field_code::{STORY_FIELD, story_instruction};
use crate::target::{IntoTarget, TargetArg};
use litchi_core::selector::Predicate;
use litchi_rtf::edit::{InlineObject, StoryId, StoryPlaces, StoryText, StoryUpdate};
use litchi_rtf::{HeaderFooterType as Type, Package};

#[cold]
#[inline(never)]
fn refuse(code: Code, message: &'static str) -> Error {
    Error::new(code, message).with_format(FileFormat::Rtf)
}

const fn native_type(header: bool, name: &str) -> Option<Type> {
    Some(match (name.as_bytes(), header) {
        (b"default", true) => Type::Header,
        (b"first", true) => Type::HeaderFirst,
        (b"even", true) => Type::HeaderLeft,
        (b"odd", true) => Type::HeaderRight,
        (b"default", false) => Type::Footer,
        (b"first", false) => Type::FooterFirst,
        (b"even", false) => Type::FooterLeft,
        (b"odd", false) => Type::FooterRight,
        _ => return None,
    })
}

/// The kinds of stories, in the order of their names below.
const NAMES: [&str; 4] = ["header", "footer", "footnote", "endnote"];

/// The kind of a story that a step names.
fn named(step: &Step<'_>) -> Option<usize> {
    NAMES.iter().position(|name| name_is(step, name))
}

/// The kind of story that an element name adds.
pub(super) fn added(name: &str) -> Option<usize> {
    let names = NAMES.iter().take(2);
    names
        .enumerate()
        .find(|(_, held)| name.eq_ignore_ascii_case(held))
        .map(|(i, _)| i)
}

/// One header, footer or note.
struct Entry {
    kind: usize,
    section: usize,
    /// The place in the source, or nothing for a new header or footer.
    id: Option<StoryId>,
    native: Type,
    retyped: bool,
    changed: bool,
    /// The content and the text of a new header or footer.
    fresh: Option<(Vec<u8>, String)>,
    document: Option<Rtf>,
    /// The state of the header tables that the document has.
    tables: usize,
    /// The last command that changed the story.
    command: usize,
}

impl Entry {
    const fn new(kind: usize, section: usize, id: Option<StoryId>, native: Type) -> Self {
        Self {
            kind,
            section,
            id,
            native,
            retyped: false,
            changed: false,
            fresh: None,
            document: None,
            tables: 0,
            command: 0,
        }
    }
}

/// Pending changes of stories against one handle.
pub(super) struct Stories {
    base: Rtf,
    places: StoryPlaces,
    entries: Vec<Entry>,
    removed: Vec<StoryId>,
    /// Joined additions to one of the stories.
    draft: Option<(usize, Box<Appends>)>,
    /// The only story that keeps its document. It has all header tables.
    open: Option<usize>,
    /// The document with the newest header tables, and their number.
    tables: Option<Package>,
    generation: usize,
    /// One set of resource additions across consecutive new headers and footers.
    pending: Option<(Box<RunTables>, usize)>,
    counts: [usize; 4],
    /// Whether the current command changed a document.
    altered: bool,
    operations: usize,
    bytes: usize,
}

/// A command on the content of a story.
enum Change<'a> {
    Add(&'a NewNode<'a>, bool),
    Set(&'a Props<'a>),
    Remove,
}

/// Whether an addition can share a publication with others: the numbers in
/// its paths count the stories that earlier additions made.
pub(super) fn joins(parent: &PathArg<'_>, node: &NewNode<'_>) -> bool {
    !parent.raw
        && parent.is_absolute()
        && if added(node.kind_name()).is_some() {
            matches!(node.placement(), None | Some(Placement::End))
        } else {
            matches!(parent.path().steps(), [story, ..]
                if named(story).is_some() && story.index().is_some())
        }
}

/// Whether a `set` can share a publication with other commands.
pub(super) fn sets_join(target: &TargetArg<'_>, props: &Props<'_>) -> bool {
    sets(target, props)
        // A whole-story text assignment needs the source ranges of the
        // preceding publication, including any earlier additions.
        && !(target.path().is_some_and(|p| p.path().steps().len() == 1)
            && formatting::text_key(props).is_some())
        && target.path().is_some_and(|path| {
            !path.raw
                && path
                    .path()
                    .steps()
                    .first()
                    .is_some_and(|step| step.index().is_some())
        })
}

/// Whether a path leads to a header, footer or note, or into one.
pub(super) fn within(path: &PathArg<'_>) -> bool {
    path.is_absolute()
        && path
            .path()
            .steps()
            .first()
            .is_some_and(|step| named(step).is_some())
}

/// Whether only the story engine can set these properties of a target.
pub(super) fn sets(target: &TargetArg<'_>, props: &Props<'_>) -> bool {
    target.path().is_some_and(|path| {
        within(path)
            && !props.is_empty()
            && (path.path().steps().len() > 2
                || path.path().steps().len() == 1 && props.len() > 1
                || matches!(path.path().steps(), [story, _] if matches!(named(story), Some(2 | 3)))
                || props
                    .iter()
                    .any(|(key, _)| !key.eq_ignore_ascii_case("text")))
    })
}

/// Single-paragraph headers can share the ordinary destination transaction.
/// A change of paragraph boundaries needs the whole story.
pub(super) fn whole(file: &Rtf, target: &TargetArg<'_>, props: &Props<'_>) -> bool {
    let Some(path) = target.path() else {
        return false;
    };
    let [step] = path.path().steps() else {
        return false;
    };
    let Some(kind @ (0 | 1)) = named(step) else {
        return false;
    };
    props.len() > 1
        || props
            .iter()
            .any(|(_, value)| value.as_text().is_some_and(|s| s.contains('\n')))
        || step.index().is_none_or(|at| {
            super::super::stories::header_footers(file, kind == 0)
                .nth(at.get())
                .is_some_and(|s| {
                    s.value.paragraphs.len() != 1
                        || StoryPlaces::has_table(file.package(), s.section, s.story)
                })
        })
}

/// Whether an element goes to a story, or is one.
pub(super) fn adds(parent: &PathArg<'_>, node: &NewNode<'_>) -> bool {
    added(node.kind_name()).is_some() || within(parent)
}

pub(super) fn removes(target: &TargetArg<'_>) -> bool {
    target.path().is_some_and(within)
}

/// `path` with its story step replaced by the body.
fn inner(path: &PathArg<'_>) -> Path<'static> {
    rooted(Step::new("body"), path.path())
}

/// `path` with another first step.
#[inline(never)]
fn rooted(first: Step<'_>, path: &Path<'_>) -> Path<'static> {
    let mut steps = vec![first];
    steps.extend(path.steps().iter().skip(1).cloned());
    Path::from_steps(steps).into_owned()
}

impl Stories {
    pub(super) fn new(base: &Rtf) -> Result<Self> {
        base.admit_edit()?;
        let package = &base.0.package;
        let places = StoryPlaces::new(package)?;
        let mut entries = Vec::new();
        for (section, value) in package.sections().iter().enumerate() {
            for (story, value) in value.headers_footers.iter().enumerate() {
                entries.push(Entry::new(
                    usize::from(!super::super::stories::is_header(value.header_type)),
                    section,
                    Some(StoryId::HeaderFooter(section, story)),
                    value.header_type,
                ));
            }
        }
        for (index, note) in package.notes().iter().enumerate() {
            let kind = if note.is_footnote { 2 } else { 3 };
            let id = Some(StoryId::Note(index));
            entries.push(Entry::new(kind, usize::MAX, id, Type::Header));
        }
        let mut counts = [0; 4];
        for entry in &entries {
            counts[entry.kind] += 1;
        }
        Ok(Self {
            counts,
            pending: None,
            base: base.clone(),
            places,
            entries,
            removed: Vec::new(),
            draft: None,
            open: None,
            tables: None,
            generation: 0,
            altered: false,
            operations: 0,
            bytes: 0,
        })
    }

    /// The entry that the first step of a path names.
    fn find(&self, path: &PathArg<'_>) -> Result<usize> {
        let steps = path.path().steps();
        let missing = || {
            refuse(
                Code::PathNotFound,
                "the RTF header, footer or note does not exist",
            )
        };
        let step = steps.first().ok_or_else(missing)?;
        let kind = named(step).ok_or_else(missing)?;
        let id = if let Some(index) = step.index() {
            let mut list = self
                .entries
                .iter()
                .enumerate()
                .filter(|(_, e)| e.kind == kind);
            return list.nth(index.get()).map(|(i, _)| i).ok_or_else(missing);
        } else {
            let mut story = PathArg::from(Path::from_steps(vec![step.clone()]).into_owned());
            story.raw = path.raw;
            match super::resolve_exact(&self.base, &story)?.item {
                Item::Story { section, story, .. } => StoryId::HeaderFooter(section, story),
                Item::Note { index, .. } => StoryId::Note(index),
                _ => return Err(missing()),
            }
        };
        self.entries
            .iter()
            .position(|e| e.id == Some(id))
            .ok_or_else(missing)
    }

    /// Keep only the content of the open story.
    fn close(&mut self) -> Result<()> {
        if let Some(index) = self.open.take() {
            let entry = &mut self.entries[index];
            if let Some(document) = entry.document.take().filter(|_| entry.changed) {
                let (content, text) = StoryPlaces::content(&document.0.package)?;
                entry.fresh = Some((content.to_vec(), text.to_owned()));
            }
        }
        Ok(())
    }

    /// Only a nested edit needs to see the new tables before publication.
    fn flush_tables(&mut self) -> Result<()> {
        if let Some((tables, command)) = self.pending.take()
            && !tables.is_empty()
        {
            self.tables = Some(
                tables
                    .extend()
                    .map_err(|e| Error::from(e).with_item(command))?,
            );
            self.generation += 1;
        }
        Ok(())
    }

    /// The document of an entry, with the newest header tables.
    fn document(&mut self, index: usize) -> Result<Rtf> {
        self.flush_tables()?;
        if self.open != Some(index) {
            self.close()?;
            self.open = Some(index);
        }
        let entry = &mut self.entries[index];
        let tables = self.tables.as_ref();
        let package = match (&entry.document, &entry.fresh, entry.id) {
            (Some(document), ..) if entry.tables == self.generation => return Ok(document.clone()),
            (Some(document), ..) => {
                let content = StoryPlaces::content(&document.0.package)?.0;
                self.places.assemble(content, tables)?
            },
            (_, None, Some(id)) => self.places.document(id, tables)?,
            (_, fresh, _) => {
                let content = fresh.as_ref().map_or(&[][..], |(content, _)| content);
                self.places.assemble(content, tables)?
            },
        };
        let document = self.base.with_package(package);
        entry.tables = self.generation;
        entry.document = Some(document.clone());
        Ok(document)
    }

    /// Retain an edited document.
    fn keep(&mut self, index: usize, commit: Commit, limits: &SemanticLimits) -> Result<()> {
        let count = |file: &Rtf| {
            let package = &file.0.package;
            (
                package.fonts().len(),
                package.colors().len(),
                package.lists().len(),
                package.list_overrides().len(),
            )
        };
        if count(&commit.before) != count(&commit.after) {
            self.generation += 1;
            self.tables = Some(commit.after.0.package.clone());
        }
        self.bytes = self
            .bytes
            .saturating_add(commit.after.0.package.text().len());
        bound(
            LimitKind::StagedBytes,
            self.bytes,
            limits.max_staged_bytes(),
        )?;
        let altered = !commit.patch.is_noop();
        self.altered = altered;
        let entry = &mut self.entries[index];
        entry.changed |= altered;
        entry.tables = self.generation;
        entry.document = Some(commit.after);
        Ok(())
    }

    /// The path of an entry, followed by the steps of `rest` after its first.
    fn path(&self, index: usize, rest: Option<&Path<'_>>) -> Path<'static> {
        let kind = self.entries[index].kind;
        let earlier = if index + 1 == self.entries.len() {
            self.counts[kind] - 1
        } else {
            self.entries
                .iter()
                .take(index)
                .filter(|e| e.kind == kind)
                .count()
        };
        let story = Step::new(NAMES[kind]).with(Predicate::Index(Position::new(earlier)));
        match rest {
            Some(path) => rooted(story, path),
            None => Path::from_steps(vec![story]).into_owned(),
        }
    }

    /// Apply the joined additions.
    fn settle(&mut self, limits: &SemanticLimits) -> Result<()> {
        let Some((index, draft)) = self.draft.take() else {
            return Ok(());
        };
        let command = self.entries[index].command;
        let name = |error: Error| match error.item() {
            None => error.with_item(command),
            Some(_) => error,
        };
        let (_, commit) = draft.commit(limits).map_err(name)?;
        self.keep(index, commit, limits)
    }

    fn begin(&mut self, limits: &SemanticLimits) -> Result<()> {
        self.settle(limits)?;
        self.altered = false;
        self.count(limits)
    }

    fn count(&mut self, limits: &SemanticLimits) -> Result<()> {
        self.operations += 1;
        bound(LimitKind::ExpandedTargets, 1, limits.max_expanded_targets())?;
        bound(
            LimitKind::Operations,
            self.operations,
            limits.max_operations(),
        )
    }

    pub(super) fn add(
        &mut self,
        parent: &PathArg<'_>,
        node: &NewNode<'_>,
        limits: &SemanticLimits,
        replay: bool,
        command: usize,
    ) -> Result<Path<'static>> {
        if let Some(kind) = added(node.kind_name()) {
            return self.create(parent, kind, node, limits, replay, command);
        }
        let index = self.find(parent)?;
        let steps = parent.path().steps().len();
        let name = node.kind_name();
        let is = |names: &[&str]| names.iter().any(|held| name.eq_ignore_ascii_case(held));
        let field = super::objects::field::shortcut(name).is_some() || is(&["field"]);
        if !match steps {
            1 => is(&["p", "paragraph", "table", "tbl"]),
            _ => {
                field
                    || is(&[
                        "r",
                        "run",
                        "hyperlink",
                        "picture",
                        "image",
                        "img",
                        "column",
                        "col",
                        "row",
                        "tr",
                        "cell",
                        "tc",
                    ])
            },
        } {
            return Err(refuse(
                Code::UnsupportedType,
                "an RTF header, footer or note takes tables and paragraphs, and its paragraphs take runs, fields, links and pictures",
            ));
        }
        let path = self.change(index, parent, Change::Add(node, replay), limits, command)?;
        Ok(match path {
            // A field has no path below its paragraph.
            Some(path) if !field => self.path(index, Some(&path)),
            _ => self.path(index, Some(parent.path())),
        })
    }

    pub(super) fn replace(
        mut self,
        path: &PathArg<'_>,
        spec: &crate::find::Spec<'_>,
        limits: &SemanticLimits,
    ) -> Result<(Commit, usize)> {
        let index = self.find(path)?;
        let document = self.document(index)?;
        let (commit, count) = document.find_replace(&inner(path).into_target()?, spec, limits)?;
        self.operations = commit.operations;
        self.keep(index, commit, limits)?;
        Ok((self.commit(limits, false)?, count))
    }

    pub(super) fn set(
        &mut self,
        path: &PathArg<'_>,
        props: &Props<'_>,
        limits: &SemanticLimits,
        command: usize,
    ) -> Result<bool> {
        let index = self.find(path)?;
        let native = self.entries[index].native;
        if path.path().steps().len() > 1 {
            self.change(index, path, Change::Set(props), limits, command)?;
        } else {
            self.format(index, props, limits, command)?;
        }
        Ok(self.altered || native != self.entries[index].native)
    }

    pub(super) fn remove(
        &mut self,
        path: &PathArg<'_>,
        limits: &SemanticLimits,
        command: usize,
    ) -> Result<()> {
        let index = self.find(path)?;
        if path.path().steps().len() > 1 {
            self.change(index, path, Change::Remove, limits, command)?;
        } else {
            self.begin(limits)?;
            self.close()?;
            self.counts[self.entries[index].kind] -= 1;
            self.removed.extend(self.entries.remove(index).id);
        }
        Ok(())
    }

    /// Apply a command to the paragraphs of a story.
    fn change(
        &mut self,
        index: usize,
        path: &PathArg<'_>,
        change: Change<'_>,
        limits: &SemanticLimits,
        command: usize,
    ) -> Result<Option<Path<'static>>> {
        let target = PathArg::from(inner(path));
        let joins =
            matches!((&change, &self.draft), (Change::Add(..), Some((held, _))) if *held == index);
        if joins {
            self.count(limits)?;
        } else {
            self.begin(limits)?;
        }
        let mut added = None;
        let commit = match change {
            Change::Add(node, replay) => {
                let mut inside =
                    NewNode::wire(node.kind_name()).with_props(node.props().clone())?;
                if let Some(placement) = node.placement() {
                    inside = inside.at(self.placement(index, placement)?);
                }
                if let Some((_, draft)) = &mut self.draft {
                    if let Some(path) = draft.push(&target, &inside, limits, command)? {
                        self.entries[index].command = command;
                        return Ok(Some(path));
                    }
                    self.settle(limits)?;
                }
                let document = self.document(index)?;
                let draft = Appends::start(&document, &target, &inside, command, replay)?;
                if let Some(mut draft) = draft
                    && let Some(path) = draft.push(&target, &inside, limits, command)?
                {
                    self.entries[index].command = command;
                    self.entries[index].changed = true;
                    self.draft = Some((index, Box::new(draft)));
                    return Ok(Some(path));
                }
                let (commit, path) = super::add_command(&document, target, inside, limits, replay)?;
                added = Some(path);
                commit
            },
            Change::Set(props) => {
                let document = self.document(index).map_err(|e| advise(e, props, None))?;
                let target = IntoTarget::into_target(target)?;
                let set = super::set_properties(&document, target, props.clone(), limits);
                set.map_err(|error| advise(error, props, Some(&document)))?
            },
            Change::Remove => {
                let document = self.document(index)?;
                let target = IntoTarget::into_target(target)?;
                super::remove_with_limits(&document, target, limits)?
            },
        };
        self.entries[index].command = command;
        self.keep(index, commit, limits)?;
        Ok(added)
    }

    /// Refuse a second header or footer of one type in a section.
    fn admit(&self, section: usize, native: Type, except: Option<usize>) -> Result<()> {
        let slot = super::super::slot;
        let start = self.entries.partition_point(|e| e.section < section);
        let mut entries = self
            .entries
            .iter()
            .enumerate()
            .skip(start)
            .take_while(|(_, e)| e.section == section);
        let held = entries
            .find(|(i, e)| e.kind < 2 && slot(e.native) == slot(native) && Some(*i) != except);
        let Some((held, entry)) = held else {
            return Ok(());
        };
        let shared = if entry.native == native {
            ""
        } else {
            ", and a default one and an odd one take the same place"
        };
        let message = format!(
            "the section already has the {} {} of type {}{shared}; change or remove it",
            NAMES[entry.kind],
            self.path(held, None),
            super::super::story_type(entry.native),
        );
        Err(Error::new(Code::DuplicateName, message).with_format(FileFormat::Rtf))
    }

    /// Add a header or footer behind those of its section.
    fn create(
        &mut self,
        parent: &PathArg<'_>,
        kind: usize,
        node: &NewNode<'_>,
        limits: &SemanticLimits,
        replay: bool,
        command: usize,
    ) -> Result<Path<'static>> {
        self.begin(limits)?;
        self.close()?;
        let sections = self.base.0.package.sections().len();
        let section = match super::resolve_exact(&self.base, parent)? {
            node if matches!(node.item, Item::Section { .. }) => match node.item {
                Item::Section { index, .. } => index,
                _ => 0,
            },
            node if matches!(
                node.element_kind(),
                super::super::Kind::Document | super::super::Kind::Body
            ) =>
            {
                sections.saturating_sub(1)
            },
            _ => {
                return Err(refuse(
                    Code::UnsupportedCapability,
                    "headers and footers are added under the document root or a section",
                ));
            },
        };
        let (rest, native, field) = split(node.props(), kind, true)?;
        let native = native.unwrap_or(if kind == 0 {
            Type::Header
        } else {
            Type::Footer
        });
        self.admit(section, native, None)?;
        let at = self.entries.partition_point(|e| e.section <= section);
        let mut entry = Entry::new(kind, section, None, native);
        entry.changed = true;
        entry.command = command;
        if replay && rest.is_empty() && field.is_none() {
            // A dump adds every paragraph.
            entry.fresh = Some(Default::default());
            self.counts[kind] += 1;
            self.entries.insert(at, entry);
            return Ok(self.path(at, None));
        }
        let file = &self.base;
        let (tables, last) = self.pending.get_or_insert_with(|| {
            let source = self.tables.as_ref().unwrap_or(&file.0.package);
            (Box::new(RunTables::new(source)), command)
        });
        let before = tables.staged_bytes();
        entry.fresh = tables.try_stage(|tables| {
            let mut text = text(file, &rest, tables)?;
            if text.text.is_empty() && field.is_none() && !text.format.is_empty() {
                return Err(refuse(
                    Code::MissingProperty,
                    "a new header or footer with character formatting needs its text or field",
                )
                .with_property_wire("text"));
            }
            if let Some(name) = field {
                let cached = if matches!(name, "page" | "numpages") {
                    "1"
                } else {
                    ""
                };
                text.field = Some(InlineObject::field(
                    story_instruction(name).trim(),
                    cached.to_owned(),
                )?);
            }
            let content = text.header(&file.0.package)?;
            let encoded = content.len() + (tables.staged_bytes() - before);
            let bytes = self.bytes.saturating_add(encoded);
            bound(LimitKind::StagedBytes, bytes, limits.max_staged_bytes())?;
            self.bytes = bytes;
            Ok::<_, Error>(Some((content, text.text.to_owned())))
        })?;
        if tables.staged_bytes() > before {
            *last = command;
        }
        self.counts[kind] += 1;
        self.entries.insert(at, entry);
        Ok(self.path(at, None))
    }

    /// Set the type, the text and the formatting of a whole story.
    fn format(
        &mut self,
        index: usize,
        props: &Props<'_>,
        limits: &SemanticLimits,
        command: usize,
    ) -> Result<()> {
        self.begin(limits)?;
        let kind = self.entries[index].kind;
        let (rest, native, _) = split(props, kind, false)?;
        if let Some(native) = native.filter(|native| *native != self.entries[index].native) {
            self.admit(self.entries[index].section, native, Some(index))?;
        }
        if !rest.is_empty() {
            let paragraph =
                |key: &str| super::appearance::field(key).is_some_and(|(_, spec)| spec.access.set);
            let mut layout = rest.clone();
            layout.retain(&mut |key, _| paragraph(key));
            let mut look = rest;
            look.retain(&mut |key, _| !paragraph(key));
            let mut replaced = false;
            if let Some(key) = formatting::text_key(&layout) {
                let text = layout
                    .iter()
                    .find(|(k, _)| k.eq_ignore_ascii_case("text"))
                    .and_then(|(_, v)| v.as_text())
                    .ok_or_else(|| {
                        refuse(Code::InvalidValue, "RTF story text requires a text value")
                            .with_property_wire(key)
                    })?;
                let Some(id) = self.entries[index].id else {
                    return Err(refuse(Code::PathNotFound, "the RTF story has no source"));
                };

                if let Some(content) = self.places.replaced_text(id, text).map_err(|e| {
                    if let litchi_rtf::edit::Error::Refused(r) = &e {
                        return unsupported(key, r.reason());
                    }
                    let err = Error::from(e);
                    if err.code() == Code::UnsupportedCapability {
                        unsupported(
                            key,
                            "the story text has no safe source boundary. Edit its runs separately",
                        )
                    } else {
                        err
                    }
                })? {
                    bound(
                        LimitKind::StagedBytes,
                        content.len(),
                        limits.max_staged_bytes(),
                    )?;
                    self.entries[index].fresh = Some((content, text.to_owned()));
                    self.entries[index].changed = true;
                    replaced = true;
                }
                layout.retain(&mut |key, _| !key.eq_ignore_ascii_case("text"));
            }
            let mut altered = replaced;
            if !layout.is_empty() || !look.is_empty() {
                let current = self.document(index).map_err(|err| {
                    advise(err, if layout.is_empty() { &look } else { &layout }, None)
                })?;
                let mut commits = Vec::new();
                for target in ["/body/p[1]", "/body > p > run"] {
                    let props = std::mem::replace(&mut layout, std::mem::take(&mut look));
                    let Some((key, _)) = props.iter().next() else {
                        continue;
                    };
                    let current = commits
                        .last()
                        .map_or_else(|| current.clone(), |commit: &Commit| commit.after.clone());
                    if target.ends_with("run") && current.0.package.body().runs().next().is_none() {
                        return Err(unsupported(
                            key.as_str(),
                            "the RTF header, footer or note has no text to format",
                        ));
                    }
                    let target = IntoTarget::into_target(target)?;
                    let commit = super::set_properties(&current, target, props.clone(), limits);
                    commits.push(commit.map_err(|error| advise(error, &props, Some(&current)))?);
                }
                for commit in commits {
                    self.keep(index, commit, limits)?;
                    altered |= self.altered;
                }
            }
            self.altered = altered;
        }
        let entry = &mut self.entries[index];
        if let Some(native) = native.filter(|native| *native != entry.native) {
            entry.native = native;
            entry.retyped = true;
        }
        entry.command = command;
        Ok(())
    }

    pub(super) fn commit(mut self, limits: &SemanticLimits, batch: bool) -> Result<Commit> {
        self.settle(limits)?;
        self.flush_tables()?;
        let mut updates = Vec::new();
        let mut commands = Vec::new();
        for entry in &self.entries {
            let content = match (&entry.document, &entry.fresh) {
                (Some(document), _) if entry.changed => {
                    Some(StoryPlaces::content(&document.0.package)?)
                },
                (_, Some((content, text))) => Some((content.as_slice(), text.as_str())),
                _ => None,
            };
            updates.push(match (entry.id, content) {
                (None, Some(content)) => StoryUpdate::Add(entry.section, entry.native, content),
                (Some(id), content) if content.is_some() || entry.retyped => {
                    StoryUpdate::Set(id, entry.retyped.then_some(entry.native), content)
                },
                _ => continue,
            });
            commands.push(entry.command);
        }
        updates.extend(self.removed.iter().map(|id| StoryUpdate::Remove(*id)));
        let edit = super::native_edit(&self.base, limits)?;
        let native = edit.commit_stories(&self.places, &updates, self.tables.as_ref());
        let native = native.map_err(|error| {
            if batch {
                super::update::error(error, &commands)
            } else {
                error.into()
            }
        })?;
        let mut commit = super::publish_format(&self.base, native, limits)?;
        commit.operations = commit.operations.max(self.operations);
        Ok(commit)
    }
}

/// Name the first property in a refusal of the text of a story, and say what
/// can be done instead.
#[cold]
fn advise(error: Error, props: &Props<'_>, file: Option<&Rtf>) -> Error {
    match props.iter().next() {
        Some((key, _))
            if error.code() == Code::UnsupportedCapability && error.property_wire().is_none() =>
        {
            let reason = match error.leaf() {
                _ if file.is_some_and(|doc| !doc.package().revisions().is_empty()) => {
                    "tracked changes affect the story, accept or reject them in Word before formatting it"
                },
                _ if file.is_some_and(|doc| !doc.package().tables().is_empty()) => {
                    "the story contains a table whose formatting must be preserved, edit the text or format the paragraph in Word"
                },
                crate::error::Source::RtfEdit(litchi_rtf::edit::Error::Refused(r)) => r.reason(),
                _ => "the story formatting cannot be preserved, edit the runs separately",
            };
            unsupported(key.as_str(), reason)
        },
        _ => error,
    }
}

/// Split the type and the field from the text and formatting.
pub(super) fn split<'a>(
    props: &'a Props<'_>,
    kind: usize,
    add: bool,
) -> Result<(Props<'a>, Option<Type>, Option<&'static str>)> {
    let table = if kind < 2 {
        super::super::spec::STORY_PROPS
    } else {
        super::super::spec::NOTE_PROPS
    };
    let (mut native, mut field) = (None, None);
    let mut seen = 0_u32;
    for (key, value) in props.iter() {
        let name = key.as_str();
        let spec = table
            .iter()
            .enumerate()
            .find(|(_, spec)| key.eq_ignore_ascii_case(spec.name));
        let allowed = spec.is_some_and(|(_, spec)| {
            if add {
                spec.access.add
            } else {
                spec.access.set
            }
        });
        let Some((index, spec)) = spec.filter(|_| allowed) else {
            return Err(unsupported(
                name,
                "RTF headers, footers and notes do not have this property",
            ));
        };
        if !add || kind >= 2 {
            let bit = 1 << index;
            if seen & bit != 0 {
                return Err(unsupported(
                    name,
                    "a story property can only be assigned once",
                ));
            }
            seen |= bit;
        }
        let text = value.as_text().unwrap_or_default();
        let message = match spec.name {
            "type" => {
                native = native_type(kind == 0, &text.to_ascii_lowercase());
                (native.is_none()).then_some("a header type is default, first, even or odd")
            },
            "field" => {
                field = STORY_FIELD.get(text);
                (field.is_none()).then_some(
                    "a header field is page, numpages, date, author, title, time or filename",
                )
            },
            _ => None,
        };
        if let Some(message) = message {
            return Err(refuse(Code::InvalidValue, message).with_property_wire(name.to_owned()));
        }
    }
    let mut rest = props.clone();
    rest.retain(&mut |key, _| {
        !["type", "field"]
            .iter()
            .any(|own| key.eq_ignore_ascii_case(own))
    });
    Ok((rest, native, field))
}

/// The text of a new header, footer or note with its formatting.
pub(super) fn text<'a>(
    file: &Rtf,
    props: &'a Props<'_>,
    tables: &mut RunTables,
) -> Result<StoryText<'a>> {
    let mut format = RunFormatPatch::new();
    let fields = formatting::paragraph_fields(props, Some((file, &mut format, tables))).map_err(
        |error| {
            let wire = props.iter().find(|(k, _)| {
                error
                    .property_wire()
                    .is_some_and(|n| k.eq_ignore_ascii_case(n))
            });
            if let Some((key, _)) = wire {
                let name = key.as_str();
                super::scripts::named_refusal(Some(name), error.with_property_wire(name))
            } else {
                error
            }
        },
    )?;
    let mut right_to_left = None;
    for (_, key, value) in fields.appearance {
        let value = value.as_text().unwrap_or_default();
        right_to_left = Some(if value.eq_ignore_ascii_case("rtl") {
            true
        } else if value.eq_ignore_ascii_case("ltr") {
            false
        } else {
            return Err(refuse(Code::InvalidValue, "the direction is ltr or rtl")
                .with_property_wire(key.to_owned()));
        });
    }
    Ok(StoryText {
        text: fields.text.unwrap_or_default(),
        format,
        alignment: fields.alignment,
        right_to_left,
        field: None,
    })
}
