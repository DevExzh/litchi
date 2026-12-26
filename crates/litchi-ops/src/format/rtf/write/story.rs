//! Headers, footers and notes, each edited as a document of its own.
//!
//! The paragraphs of a story take every edit that the body takes. Commands
//! on one story share its document, and all documents one publication.

use super::super::node::Item;
use super::append::Appends;
use super::{
    Code, Commit, Error, FileFormat, LimitKind, NewNode, Path, PathArg, Placement, Position, Props,
    Result, Rtf, RunFormatPatch, RunTables, SemanticLimits, Step, bound, coalesce,
    coalesce::name_is, formatting, update::unsupported,
};
use crate::format::field_code::{STORY_FIELD, story_instruction};
use crate::target::TargetArg;
use crate::value::{Scalar, ValueType};
use litchi_core::selector::Predicate;
use litchi_rtf::edit::{
    InlineChange, InlineObject, InlinePlaces, StoryId, StoryPlaces, StoryUpdate,
};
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
    document: Option<Rtf>,
    /// The state of the header tables that the document has.
    tables: usize,
    /// The last command that changed the story.
    command: usize,
}

/// Pending changes of stories against one handle.
pub(super) struct Stories {
    base: Rtf,
    places: StoryPlaces,
    entries: Vec<Entry>,
    removed: Vec<StoryId>,
    /// Joined additions to one of the stories.
    draft: Option<(usize, Box<Appends>)>,
    /// The document with the newest header tables, and their number.
    tables: Option<Package>,
    generation: usize,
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
fn within(path: &PathArg<'_>) -> bool {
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
                || props
                    .iter()
                    .any(|(key, _)| !key.eq_ignore_ascii_case("text")))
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
    let steps = path.path().steps().iter().skip(1).cloned();
    Path::from_steps(std::iter::once(Step::new("body")).chain(steps)).into_owned()
}

impl Stories {
    pub(super) fn new(base: &Rtf) -> Result<Self> {
        base.admit_edit()?;
        let package = &base.0.package;
        let places = StoryPlaces::new(package)?;
        let mut entries = Vec::new();
        let entry = |kind, section, id, native| Entry {
            kind,
            section,
            id: Some(id),
            native,
            retyped: false,
            changed: false,
            document: None,
            tables: 0,
            command: 0,
        };
        for (section, value) in package.sections().iter().enumerate() {
            for (story, value) in value.headers_footers.iter().enumerate() {
                entries.push(entry(
                    usize::from(!super::super::stories::is_header(value.header_type)),
                    section,
                    StoryId::HeaderFooter(section, story),
                    value.header_type,
                ));
            }
        }
        for (index, note) in package.notes().iter().enumerate() {
            let kind = if note.is_footnote { 2 } else { 3 };
            entries.push(entry(kind, usize::MAX, StoryId::Note(index), Type::Header));
        }
        Ok(Self {
            base: base.clone(),
            places,
            entries,
            removed: Vec::new(),
            draft: None,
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
            let mut story = PathArg::from(Path::from_steps([step.clone()]).into_owned());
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

    /// The document of an entry, with the newest header tables.
    fn document(&mut self, index: usize) -> Result<Rtf> {
        let entry = &mut self.entries[index];
        let package = match &entry.document {
            Some(document) if entry.tables == self.generation => return Ok(document.clone()),
            Some(document) => {
                let tables = self.tables.as_ref().unwrap_or(&self.base.0.package);
                StoryPlaces::retable(&document.0.package, tables)?
            },
            None => self.places.document(entry.id, self.tables.as_ref())?,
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
            (package.fonts().len(), package.colors().len())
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
        let earlier = self
            .entries
            .iter()
            .take(index)
            .filter(|e| e.kind == kind)
            .count();
        let story = Step::new(NAMES[kind]).with(Predicate::Index(Position::new(earlier)));
        let rest = rest.map_or(&[][..], |path| path.steps()).iter().skip(1);
        Path::from_steps(std::iter::once(story).chain(rest.cloned())).into_owned()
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
        let tables = (self.tables.clone(), self.generation);
        let path = self.insert(parent, node, limits, replay, command);
        if path.is_err() {
            (self.tables, self.generation) = tables;
        }
        path
    }

    fn insert(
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
            1 => is(&["p", "paragraph"]),
            _ => field || is(&["r", "run", "hyperlink", "picture", "image", "img"]),
        } {
            return Err(refuse(
                Code::UnsupportedType,
                "an RTF header, footer or note takes paragraphs, and its paragraphs take runs, fields, links and pictures",
            ));
        }
        let path = self.change(index, parent, Change::Add(node, replay), limits, command)?;
        Ok(match path {
            // A field has no path below its paragraph.
            Some(path) if !field => self.path(index, Some(&path)),
            _ => self.path(index, Some(parent.path())),
        })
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
        if let Change::Set(props) = &change
            && let Some((held, draft)) = &mut self.draft
            && *held == index
            && matches!(coalesce::direct_target(target.path()), Some(coalesce::Target::Paragraph(p)) if p.get() == 0)
            && draft.relayout(props)?
        {
            self.count(limits)?;
            self.altered = true;
            self.entries[index].command = command;
            return Ok(None);
        }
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
                let place = |path: &PathArg<'_>| -> Result<PathArg<'static>> {
                    if !within(path) || self.find(path)? != index {
                        return Err(refuse(
                            Code::UnsupportedType,
                            "an RTF placement must stay within the header, footer or note",
                        ));
                    }
                    Ok(PathArg::from(inner(path)))
                };
                let mut inside =
                    NewNode::wire(node.kind_name()).with_props(node.props().clone())?;
                if let Some(placement) = node.placement() {
                    inside = inside.at(match placement {
                        Placement::Before(path) => Placement::Before(place(path)?),
                        Placement::After(path) => Placement::After(place(path)?),
                        Placement::Into(path, at) => Placement::Into(place(path)?, *at),
                        Placement::Start => Placement::Start,
                        Placement::End => Placement::End,
                        Placement::Position(at) => Placement::Position(*at),
                    });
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
                let document = self.document(index)?;
                let target = crate::target::IntoTarget::into_target(target)?;
                super::set_properties(&document, target, props.clone(), limits)?
            },
            Change::Remove => {
                let document = self.document(index)?;
                let target = crate::target::IntoTarget::into_target(target)?;
                super::remove_with_limits(&document, target, limits)?
            },
        };
        self.entries[index].command = command;
        self.keep(index, commit, limits)?;
        Ok(added)
    }

    /// Refuse a second header or footer of one type in a section.
    fn admit(&self, section: usize, native: Type, except: Option<usize>) -> Result<()> {
        let mut entries = self.entries.iter().enumerate();
        if entries.any(|(i, e)| {
            e.kind < 2 && e.section == section && e.native == native && Some(i) != except
        }) {
            return Err(refuse(
                Code::DuplicateName,
                "the section already has a header or footer of that type",
            ));
        }
        Ok(())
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
        let at = self
            .entries
            .iter()
            .take_while(|e| e.section <= section)
            .count();
        self.entries.insert(
            at,
            Entry {
                kind,
                section,
                id: None,
                native,
                retyped: false,
                changed: true,
                document: None,
                tables: 0,
                command,
            },
        );
        let filled = if replay && rest.is_empty() && field.is_none() {
            self.open(at, limits, command)
        } else {
            self.fill(at, &rest, field, limits)
        };
        if filled.is_err() {
            self.entries.remove(at);
        }
        filled?;
        Ok(self.path(at, None))
    }

    /// Start a header or footer whose content a dump adds.
    fn open(&mut self, index: usize, limits: &SemanticLimits, command: usize) -> Result<()> {
        let document = self.document(index)?;
        let body = PathArg::from(Path::from_steps([Step::new("body")]).into_owned());
        let paragraph = NewNode::wire("paragraph")
            .with_props(Props::new().with(crate::Key::wire("align"), "left"))?;
        let draft = Appends::start(&document, &body, &paragraph, command, true)?;
        let Some(mut draft) = draft else {
            return self.fill(index, &Props::new(), None, limits);
        };
        draft.push(&body, &paragraph, limits, command)?;
        self.draft = Some((index, Box::new(draft)));
        Ok(())
    }

    /// Give a new header or footer its paragraph.
    fn fill(
        &mut self,
        index: usize,
        props: &Props<'_>,
        field: Option<&'static str>,
        limits: &SemanticLimits,
    ) -> Result<()> {
        let mut document = self.document(index)?;
        let mut run = RunFormatPatch::new();
        let mut tables = RunTables::new(&document.0.package);
        let fields = formatting::paragraph_fields(props, Some((&document, &mut run, &mut tables)))?;
        let paragraph = NewNode::wire("p");
        let paragraph = if field.is_some() && fields.text.is_none_or(str::is_empty) {
            // The field alone has the character formatting.
            let mut layout = Props::new();
            for (key, value) in props.iter() {
                if super::appearance::field(key.as_str()).is_some_and(|(_, spec)| spec.access.set) {
                    layout.push(key.clone(), value.reborrow());
                }
            }
            paragraph.with_props(layout)?
        } else {
            paragraph.with_props(props.clone())?
        };
        let body = || PathArg::from(Path::from_steps([Step::new("body")]).into_owned());
        let (commit, _) = super::add_command(&document, body(), paragraph, limits, false)?;
        self.keep(index, commit, limits)?;
        if let Some(name) = field {
            document = self.document(index)?;
            // The first command can have added the font and the color.
            let mut run = RunFormatPatch::new();
            let mut tables = RunTables::new(&document.0.package);
            formatting::paragraph_fields(props, Some((&document, &mut run, &mut tables)))?;
            let cached = if matches!(name, "page" | "numpages") {
                "1"
            } else {
                ""
            };
            let object = InlineObject::field(story_instruction(name).trim(), cached.to_owned())?;
            let object = object.with_format(run)?;
            let places = InlinePlaces::new(&document.0.package)?;
            let place = places
                .end(0)
                .ok_or_else(|| refuse(Code::InternalError, "a new RTF header has no paragraph"))?;
            let edit = super::native_edit(&document, limits)?;
            let native = tables.commit(edit, |edit| {
                edit.commit_inline(InlineChange::Insert(&places, vec![(place, object)]))
            })?;
            let commit = super::publish_format(&document, native, limits)?;
            self.keep(index, commit, limits)?;
        }
        Ok(())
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
            let mut layout = Props::new();
            let mut look = Props::new();
            for (key, value) in rest.iter() {
                let paragraph =
                    super::appearance::field(key.as_str()).is_some_and(|(_, spec)| spec.access.set);
                let list = if paragraph { &mut layout } else { &mut look };
                list.push(key.clone(), value.reborrow());
            }
            if rest.iter().any(|(key, _)| key.eq_ignore_ascii_case("text")) {
                let document = self.document(index)?;
                let body = document.0.package.body();
                if body.paragraphs().filter(|p| !p.is_empty()).count() > 1 {
                    return Err(unsupported(
                        "text",
                        "the RTF header, footer or note has text in several paragraphs; set the text of one of them",
                    ));
                }
            }
            let document = self.document(index)?;
            let mut commits = Vec::new();
            let mut current = document;
            if !layout.is_empty() {
                let first = Path::from_steps([
                    Step::new("body"),
                    Step::new("p").with(Predicate::Index(Position::new(0))),
                ]);
                let target = crate::target::IntoTarget::into_target(first)?;
                let commit = super::set_properties(&current, target, layout, limits)?;
                current = commit.after.clone();
                commits.push(commit);
            }
            if !look.is_empty() {
                let package = &current.0.package;
                let mut runs = Vec::new();
                let mut shared: Option<formatting::Resources<'_>> = None;
                for (p, paragraph) in package.body().paragraphs().enumerate() {
                    for (r, run) in paragraph.runs().enumerate() {
                        runs.push((Position::new(p), Position::new(r)));
                        let next =
                            formatting::Resources::of(&current, RunFormatPatch::from_run(run));
                        shared = Some(shared.map_or(next, |held| held.common(next)));
                    }
                }
                let mut tables = RunTables::new(package);
                let patch = formatting::run_format_patch(
                    &current,
                    &look,
                    shared.unwrap_or_default(),
                    &mut tables,
                )?;
                if runs.is_empty() && package.fields().is_empty() {
                    let key = look.iter().next().map_or("text", |(key, _)| key.as_str());
                    return Err(unsupported(
                        key,
                        "the RTF header, footer or note has no text to format",
                    ));
                }
                if !runs.is_empty() {
                    let commit =
                        super::publish_run_updates(&current, &runs, patch, tables, None, 0, limits)
                            .map_err(|e| super::scripts::refusal(&look, e))?;
                    commits.push(commit);
                }
            }
            let mut altered = false;
            for commit in commits {
                self.keep(index, commit, limits)?;
                altered |= self.altered;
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
        let mut updates = Vec::new();
        let mut commands = Vec::new();
        for entry in &self.entries {
            let document = entry
                .document
                .as_ref()
                .filter(|_| entry.changed)
                .map(|document| &document.0.package);
            updates.push(match (entry.id, document) {
                (None, Some(document)) => StoryUpdate::Add(entry.section, entry.native, document),
                (Some(id), document) if document.is_some() || entry.retyped => {
                    StoryUpdate::Set(id, entry.retyped.then_some(entry.native), document)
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

/// Split the type and the field from the text and formatting.
fn split<'a>(
    props: &'a Props<'_>,
    kind: usize,
    add: bool,
) -> Result<(Props<'a>, Option<Type>, Option<&'static str>)> {
    let table = if kind < 2 {
        super::super::spec::STORY_PROPS
    } else {
        super::super::spec::NOTE_PROPS
    };
    let (mut rest, mut native, mut field) = (Props::new(), None, None);
    for (key, value) in props.iter() {
        let name = key.as_str();
        let spec = table.iter().find(|spec| {
            key.eq_ignore_ascii_case(spec.name)
                && (if add {
                    spec.access.add
                } else {
                    spec.access.set
                })
        });
        let spec = spec.ok_or_else(|| {
            unsupported(
                name,
                "RTF headers, footers and notes do not have this property",
            )
        })?;
        let invalid =
            |message| refuse(Code::InvalidValue, message).with_property_wire(name.to_owned());
        match spec.name {
            "type" => {
                let text = value.as_text().unwrap_or_default().to_ascii_lowercase();
                native = Some(
                    native_type(kind == 0, &text)
                        .ok_or_else(|| invalid("a header type is default, first, even or odd"))?,
                );
            },
            "field" => {
                let token = value.with_coerced(ValueType::Token(&STORY_FIELD), |value| match value {
                    Some(Scalar::Token(token)) => Ok(token),
                    _ => Err(invalid("a header field is page, numpages, date, author, title, time or filename")),
                });
                field = Some(token.map_err(|e| {
                    e.with_property_wire(name.to_owned())
                        .with_format(FileFormat::Rtf)
                })?);
            },
            _ => rest.push(key.clone(), value.reborrow()),
        }
    }
    Ok((rest, native, field))
}
