//! Atomic replay of paragraph and run additions or a sequence of table rows.
//! Each run starts at its paragraph’s default character state.

use super::{
    Commit, NewNode, ParagraphLayoutPatch, Path, PathArg, Position, Result, Rtf, RunTables,
    SemanticLimits, coalesce, objects::Objects, table::structure,
};
use crate::transaction::LimitKind;
use crate::{ElementKind, Key};
use litchi_rtf::edit::RunTextInsertion;
use std::collections::HashSet;

pub(crate) struct Appends {
    bookmarks: Vec<(usize, String)>,
    bookmark_items: Vec<usize>,
    names: HashSet<String>,
    pub(crate) first: usize,
    replay: bool,
    base: Rtf,
    tables: RunTables,
    grids: litchi_rtf::edit::BodyTables,
    lists: super::lists::Planner,
    previous: [Option<super::lists::Binding>; 9],
    numbered: Vec<(String, litchi_rtf::edit::ParagraphAppearance)>,
    paragraphs: Vec<(Option<litchi_rtf::Alignment>, ParagraphLayoutPatch)>,
    overrides: Vec<(usize, litchi_rtf::edit::ParagraphAppearance)>,
    runs: Vec<RunTextInsertion>,
    ordinal: usize,
    bytes: usize,
    objects: Option<super::objects::Objects>,
    stories: Option<Box<super::story::Stories>>,
    sections: Option<super::sections::Sections>,
    rows: Option<(usize, Vec<usize>)>,
    plain: Option<String>,
}

fn row(parent: &PathArg<'_>, node: &NewNode<'_>) -> Option<usize> {
    let [body, table] = parent.path().steps() else {
        return None;
    };
    if parent.raw
        || !parent.is_absolute()
        || !coalesce::body_step(body)
        || !(super::name_eq(table.name(), "tbl") || super::name_eq(table.name(), "table"))
        || structure::kind(node) != Some(super::super::Kind::Row)
        || !matches!(node.placement(), None | Some(super::Placement::End))
        || !node
            .props()
            .iter()
            .all(|(k, _)| k.eq_ignore_ascii_case("cols"))
    {
        return None;
    }
    Some(table.index()?.get())
}

fn plain<'a>(parent: &PathArg<'_>, node: &'a NewNode<'_>) -> Option<&'a str> {
    if parent.raw
        || !parent.is_absolute()
        || !matches!(parent.path().steps(), [s] if coalesce::body_step(s))
        || !matches!(node.kind_name(), "paragraph" | "p")
        || !matches!(node.placement(), None | Some(super::Placement::End))
        || node.props().len() != 1
    {
        return None;
    }
    node.props()
        .get(Key::wire("text"))?
        .as_text()
        .filter(|s| !s.is_empty() && !s.chars().any(char::is_control))
}

fn grid(parent: &PathArg<'_>, node: &NewNode<'_>) -> bool {
    !parent.raw
        && parent.is_absolute()
        && matches!(parent.path().steps(),[s] if coalesce::body_step(s))
        && node.kind() == Some(ElementKind::Table)
        && matches!(node.placement(), None | Some(super::Placement::End))
}

fn paragraph(parent: &PathArg<'_>, node: &NewNode<'_>) -> bool {
    !parent.raw
        && parent.is_absolute()
        && matches!(parent.path().steps(), [s] if coalesce::body_step(s))
        && node.kind() == Some(ElementKind::Paragraph)
        && matches!(node.placement(), None | Some(super::Placement::End))
        && node.props().get(Key::wire("align")).is_some()
        && node.props().get(Key::wire("text")).is_none()
        && !node.props().iter().any(|(key, _)| {
            matches!(key.as_str().len(), 5 | 7 | 9)
                && super::super::paragraph::canonical(key.as_str()).eq_ignore_ascii_case("style")
        })
}

// Direct list additions carry text on the paragraph itself. Character
// properties and paragraph styles still need the individual editor.
fn numbered(parent: &PathArg<'_>, node: &NewNode<'_>) -> bool {
    !parent.raw
        && parent.is_absolute()
        && matches!(parent.path().steps(), [s] if coalesce::body_step(s))
        && (node.kind() == Some(ElementKind::Paragraph) || super::name_eq(node.kind_name(), "p"))
        && matches!(node.placement(), None | Some(super::Placement::End))
        && node
            .props()
            .iter()
            .any(|(k, _)| match super::appearance::field(k.as_str()) {
                Some((11 | 12 | 31 | 32, _)) => true,
                Some((1, _)) => node.props().get(Key::wire("text")).is_some(),
                _ => false,
            })
        && node
            .props()
            .iter()
            .all(|(k, v)| match super::appearance::field(k.as_str()) {
                Some((0, _)) => v
                    .as_text()
                    .is_some_and(|s| !s.chars().any(char::is_control)),
                Some((1 | 11 | 12 | 31 | 32, _)) => true,
                _ => false,
            })
}

impl Appends {
    pub(crate) fn start(
        base: &Rtf,
        parent: &PathArg<'_>,
        node: &NewNode<'_>,
        first: usize,
        replay: bool,
    ) -> Result<Option<Self>> {
        if super::sections::accepts(parent, node) {
            base.admit_edit()?;
            return Ok(Some(Self {
                sections: Some(Default::default()),
                ..Self::new(base, first, replay)
            }));
        }
        let objects = super::objects::target(parent, node)
            .map(|_| super::objects::Objects::new(base))
            .transpose()?;
        if super::story::joins(parent, node) {
            return Self::stories(base, first, replay).map(Some);
        }
        let rows = row(parent, node).filter(|&t| t < base.0.package.tables().len());
        // Joining plain paragraphs preserves their text and breaks. The
        // native writer can spell Unicode escapes differently in a batch.
        let text = plain(parent, node).is_some()
            && base.0.package.is_empty()
            && base.validation_report().counts().source_bytes() < 256
            && base.same_content(&Rtf::create(&crate::CreateOptions::default())?)?;
        // Only dumps specify every run independently of preceding formatting.
        if objects.is_none()
            && !text
            && rows.is_none()
            && !numbered(parent, node)
            && (!replay
                || !(paragraph(parent, node)
                    || grid(parent, node)
                        && base.package().paragraph_count() == 0
                        && base.package().tables().is_empty()))
        {
            return Ok(None);
        }
        base.admit_edit()?;
        Ok(Some(Self {
            objects,
            plain: text.then(String::new),
            rows: rows.map(|t| (t, Vec::new())),
            ..Self::new(base, first, replay)
        }))
    }

    fn new(base: &Rtf, first: usize, replay: bool) -> Self {
        Self {
            first,
            replay,
            bookmarks: Vec::new(),
            bookmark_items: Vec::new(),
            names: HashSet::new(),
            objects: None,
            stories: None,
            sections: None,
            base: base.clone(),
            tables: RunTables::new(&base.0.package),
            grids: Default::default(),
            lists: Default::default(),
            previous: [None; 9],
            numbered: Vec::new(),
            paragraphs: Vec::new(),
            overrides: Vec::new(),
            runs: Vec::new(),
            ordinal: 0,
            bytes: 0,
            plain: None,
            rows: None,
        }
    }

    /// Join commands on headers, footers and notes.
    pub(crate) fn stories(base: &Rtf, first: usize, replay: bool) -> Result<Self> {
        let stories = super::story::Stories::new(base)?;
        Ok(Self {
            stories: Some(Box::new(stories)),
            ..Self::new(base, first, replay)
        })
    }

    /// Validate arguments that do not need a published paragraph. Only a
    /// new body knows the complete paragraph axis from its queued additions.
    pub(crate) fn check_body_add(
        &mut self,
        parent: &PathArg<'_>,
        node: &NewNode<'_>,
    ) -> Result<()> {
        if self.paragraphs.is_empty() || parent.raw || !parent.is_absolute() {
            return Ok(());
        }
        if paragraph(parent, node) || numbered(parent, node) {
            let mut tables = RunTables::new(self.base.package());
            let mut format = litchi_rtf::edit::RunFormatPatch::new();
            let fields = super::paragraph_fields(
                node.props(),
                Some((&self.base, &mut format, &mut tables)),
            )?;
            // An explicit ID without a style can only refer to an existing
            // list. Resolve it against the staged catalog, without allocating
            // an override or changing any of the draft's formatting tables.
            if fields.appearance.iter().any(|f| f.0 == 11)
                && !fields.appearance.iter().any(|f| f.0 == 31)
            {
                let mut patch = super::appearance::parse(&self.base, &fields, &mut tables)?;
                self.lists
                    .plan(&self.base, &mut tables, &fields, None, None, &mut patch)?;
            }
        } else if let Some(coalesce::Target::Paragraph(position)) =
            coalesce::direct_target(parent.path())
        {
            if position.get() >= self.paragraphs.len() {
                super::resolve_exact(&self.base, parent).map_err(|error| {
                    let mut available = crate::path::navigate::Available::default();
                    available.kind("p", self.paragraphs.len());
                    available.kind("tbl", self.grids.len());
                    error.with_suggestion(format!(
                        "available at the parent element: {}",
                        available.render()
                    ))
                })?;
            } else if matches!(node.placement(), None | Some(super::Placement::End)) {
                match node.kind() {
                    Some(ElementKind::Run) => {
                        super::run_add_properties(
                            &self.base,
                            node.props(),
                            &mut RunTables::new(self.base.package()),
                        )?;
                    },
                    Some(ElementKind::Bookmark) => {
                        super::objects::Objects::bookmark_fields(node.props())?;
                    },
                    _ => {},
                }
            }
        }
        Ok(())
    }

    // A point at the end of an earlier paragraph is independent of
    // subsequent runs on the last paragraph. Keep these in source order.
    fn point(&self, parent: &PathArg<'_>, node: &NewNode<'_>) -> Option<usize> {
        if self.paragraphs.is_empty()
            || node.kind() != Some(ElementKind::Bookmark)
            || !self.base.package().raw().bookmarks().bookmarks().is_empty()
            || node.props().len() != 1
            || !node
                .props()
                .iter()
                .any(|(key, _)| key.eq_ignore_ascii_case("name"))
        {
            return None;
        }
        let (p, super::objects::At::End) = super::objects::target(parent, node)? else {
            return None;
        };
        (p + 1 < self.paragraphs.len() && self.bookmarks.last().is_none_or(|(prev, _)| *prev <= p))
            .then_some(p)
    }

    /// Publish the body before the first replayed object, so every object
    /// uses the same run map, including after a line break.
    pub(crate) fn yields(&self, parent: &PathArg<'_>, node: &NewNode<'_>) -> bool {
        self.stories.is_none()
            && (super::story::joins(parent, node)
                || self.sections.is_none() && super::sections::accepts(parent, node)
                || self.replay
                    && self.objects.is_none()
                    && super::objects::target(parent, node).is_some()
                    && self.point(parent, node).is_none())
    }

    /// Whether [`Self::set`] can take an assignment.
    pub(crate) fn sets(target: &crate::TargetArg<'_>, props: &super::Props<'_>) -> bool {
        super::story::sets_join(target, props)
    }

    /// Set properties of a header, footer or note, or below one. Declines if
    /// this is a run of other additions.
    pub(crate) fn set(
        &mut self,
        target: &crate::TargetArg<'_>,
        props: &super::Props<'_>,
        item: usize,
        limits: &SemanticLimits,
    ) -> Result<Option<bool>> {
        match (&mut self.stories, target.path()) {
            (Some(stories), Some(path)) if Self::sets(target, props) => {
                stories.set(path, props, limits, item).map(Some)
            },
            _ => Ok(None),
        }
    }

    // Check before copying text or allocating a list. Declining this item
    // publishes the previous paragraphs and lets it use a fresh allowance.
    fn paragraph_fits(&mut self, text: &str, list: bool, limits: &SemanticLimits) -> bool {
        let resources = if list {
            self.tables.staged_bytes_with_list().unwrap_or(usize::MAX)
        } else {
            self.tables.staged_bytes()
        };
        self.bytes
            .saturating_add(resources)
            .saturating_add(size_of::<(String, litchi_rtf::edit::ParagraphAppearance)>())
            .saturating_add(text.len())
            <= limits.max_staged_bytes()
    }

    pub(crate) fn push(
        &mut self,
        parent: &PathArg<'_>,
        node: &NewNode<'_>,
        limits: &SemanticLimits,
        item: usize,
    ) -> Result<Option<Path<'static>>> {
        if let Some(sections) = &mut self.sections {
            if !super::sections::accepts(parent, node) {
                return Ok(None);
            }
            return sections.push(&self.base, node, limits).map(Some);
        }
        if let Some(stories) = &mut self.stories {
            if !super::story::joins(parent, node) {
                return Ok(None);
            }
            let path = match stories.add(parent, node, limits, self.replay, item) {
                Ok(path) => path,
                Err(e) if e.code() == crate::Code::UnsupportedProperty && e.item().is_none() => {
                    return Ok(None);
                },
                Err(e) => return Err(e),
            };
            return Ok(Some(path));
        }
        if let Some(objects) = &mut self.objects {
            let Some(p) = super::objects::target(parent, node) else {
                return Ok(None);
            };
            if p.0 >= self.base.package().paragraph_count() {
                // Let ordinary path resolution name the missing parent and
                // suggest the available paragraphs.
                return Ok(None);
            }
            return match objects.push(p, node, limits, item) {
                Ok(path) => Ok(Some(path)),
                Err(e) if e.code() == crate::Code::UnsupportedProperty => Ok(None),
                Err(e) => Err(e),
            };
        }
        // Keep the cheap text-only buffer until a list item needs a
        // formatted paragraph. Each unnumbered item ends continuation.
        if self.plain.is_some() && numbered(parent, node) {
            let text = self.plain.take().unwrap_or_default();
            self.bytes = self.bytes.saturating_add(
                self.ordinal
                    .saturating_mul(size_of::<(String, litchi_rtf::edit::ParagraphAppearance)>()),
            );
            super::bound(
                LimitKind::StagedBytes,
                self.bytes,
                limits.max_staged_bytes(),
            )?;
            for line in text.split('\n') {
                self.numbered.push((line.to_owned(), Default::default()));
            }
        }
        let path = if let Some(body) = &mut self.plain {
            let Some(text) = plain(parent, node) else {
                return Ok(None);
            };
            // A shared string must not bypass the individual paragraph charge.
            if self.replay {
                super::bound(
                    LimitKind::StagedBytes,
                    text.len().saturating_add(super::PARAGRAPH_TEXT_BYTES),
                    limits.max_staged_bytes(),
                )?;
            }
            // Close the pending body before copying a command that
            // would exceed the staging allowance, including its separator.
            if !body.is_empty() {
                if body.len().saturating_add(1).saturating_add(text.len())
                    > limits.max_staged_bytes()
                {
                    return Ok(None);
                }
                body.push('\n');
            }
            body.push_str(text);
            self.bytes = body.len();
            self.ordinal += 1;
            super::paragraph_path(self.ordinal - 1)
        } else if let Some((t, counts)) = &mut self.rows {
            if row(parent, node) != Some(*t) {
                return Ok(None);
            }
            let table = &self.base.0.package.tables()[*t];
            let at = table.row_count() + counts.len();
            let default = counts
                .last()
                .copied()
                .unwrap_or_else(|| table.rows().last().map_or(1, |r| r.cell_count()));
            let n = structure::columns(node.props(), default)?;
            if at >= 65_536 {
                return Err(crate::Error::new(
                    crate::Code::OutOfRange,
                    "RTF row limit exceeded",
                ));
            }
            counts.push(n);
            self.bytes = self.bytes.saturating_add(32 + n * 64);
            structure::path(litchi_rtf::edit::TableTarget::Row(*t, at))
        } else if !self.numbered.is_empty()
            && let Some(text) = plain(parent, node)
        {
            if !self.paragraph_fits(text, false, limits) {
                return Ok(None);
            }
            let position = self.base.package().paragraph_count() + self.numbered.len();
            self.bytes = self.bytes.saturating_add(
                text.len() + size_of::<(String, litchi_rtf::edit::ParagraphAppearance)>(),
            );
            self.numbered.push((text.to_owned(), Default::default()));
            self.previous.fill(None);
            super::paragraph_path(position)
        } else if let Some(p) = self.point(parent, node) {
            let (key, name, object) = Objects::bookmark_fields(node.props())?;
            if !self.names.insert(name.to_owned()) {
                return Err(Objects::duplicate(key));
            }
            self.bytes = self
                .bytes
                .saturating_add(object.encoded_len() + 2 * name.len() + 96);
            self.bookmarks.push((p, name.to_owned()));
            self.bookmark_items.push(item);
            Path::from_steps([super::Step::new("bookmark").with(super::Predicate::Index(
                Position::new(self.bookmarks.len() - 1),
            ))])
        } else if self.numbered.is_empty() && self.replay && grid(parent, node) {
            let index = self.grids.len();
            let Some(bytes) = structure::stage(
                &self.base,
                node.props(),
                limits,
                &mut self.tables,
                &mut self.grids,
                self.paragraphs.len(),
            )?
            else {
                return Ok(None);
            };
            self.bytes = self.bytes.saturating_add(bytes);
            structure::path(litchi_rtf::edit::TableTarget::Table(index))
        } else if self.replay && paragraph(parent, node)
            || self.paragraphs.is_empty() && self.grids.is_empty() && numbered(parent, node)
        {
            let fields = super::paragraph_properties(node.props())?;
            let direct = !self.replay
                || fields.text.is_some()
                || !self.numbered.is_empty()
                || self.base.package().paragraph_count() != 0
                || !self.base.package().tables().is_empty();
            if direct
                && !self.numbered.is_empty()
                && !self.paragraph_fits(
                    fields.text.unwrap_or_default(),
                    super::lists::requested(&fields),
                    limits,
                )
            {
                return Ok(None);
            }
            if direct && self.numbered.is_empty() {
                for p in self.base.package().body().paragraphs() {
                    let binding = super::lists::binding(p.format());
                    let from = binding.map_or(0, |(_, level)| usize::from(level).min(9));
                    self.previous[from..].fill(binding);
                }
            }
            let position = if direct {
                self.base.package().paragraph_count() + self.numbered.len()
            } else {
                self.paragraphs.len()
            };
            let mut binding = None;
            if direct || !fields.appearance.is_empty() {
                let mut patch = super::appearance::parse(&self.base, &fields, &mut self.tables)?;
                if super::lists::requested(&fields) {
                    let level = super::lists::requested_level(&fields);
                    let previous = self.previous.get(usize::from(level)).copied().flatten();
                    self.lists.plan(
                        &self.base,
                        &mut self.tables,
                        &fields,
                        None,
                        previous,
                        &mut patch,
                    )?;
                    binding = patch.numbering.flatten();
                }
                self.bytes = self
                    .bytes
                    .saturating_add(super::appearance::staged_bytes(&patch));
                if direct {
                    let text = fields.text.unwrap_or_default();
                    self.bytes = self.bytes.saturating_add(text.len() + size_of::<String>());
                    self.numbered.push((text.to_owned(), patch));
                } else {
                    self.overrides.push((position, patch));
                }
            }
            // An item at a shallower level replaces all deeper predecessors.
            let from = binding.map_or(0, |(_, n)| usize::from(n));
            self.previous[from..].fill(binding);
            if !direct {
                self.paragraphs
                    .push((fields.alignment, fields.layout.unwrap_or_default()));
                self.ordinal = 0;
                self.bytes = self.bytes.saturating_add(size_of::<ParagraphLayoutPatch>());
            }
            super::paragraph_path(position)
        } else if self.replay
            && node.kind() == Some(ElementKind::Run)
            && matches!(node.placement(), None | Some(super::Placement::End))
            && !parent.raw
            && let Some(coalesce::Target::Paragraph(p)) = coalesce::direct_target(parent.path())
            && p.get().checked_add(1) == Some(self.paragraphs.len())
        {
            let (text, patch) =
                super::run_add_properties(&self.base, node.props(), &mut self.tables)?;
            let path = super::run_path(p, self.ordinal);
            self.ordinal += 1;
            self.bytes = self
                .bytes
                .saturating_add(text.len())
                .saturating_add(size_of::<RunTextInsertion>());
            self.runs
                .push(RunTextInsertion::new(p, Position::new(0), text).with_format(patch));
            path
        } else {
            return Ok(None);
        };
        super::bound(LimitKind::ExpandedTargets, 1, limits.max_expanded_targets())?;
        super::bound(
            LimitKind::StagedBytes,
            self.bytes.saturating_add(self.tables.staged_bytes()),
            limits.max_staged_bytes(),
        )?;
        Ok(Some(path))
    }

    pub(crate) fn commit(self, limits: &SemanticLimits) -> Result<(Rtf, Commit)> {
        if let Some(sections) = self.sections {
            let commit = sections.commit(&self.base, limits, self.first)?;
            return Ok((self.base, commit));
        }
        if let Some(stories) = self.stories {
            let commit = stories.commit(limits, true)?;
            return Ok((self.base, commit));
        }
        if let Some(objects) = self.objects {
            let commit = objects.commit(&self.base, limits, Some(self.first))?;
            return Ok((self.base, commit));
        }
        let options = super::destination::native_options(limits)?;
        if let Some(body) = self.plain {
            let mut edit = self.base.0.package.edit_with_options(options);
            edit.replace_body_text(body)?;
            let mut commit = super::publish_format(&self.base, edit.commit()?, limits)?;
            commit.operations = self.ordinal;
            return Ok((self.base, commit));
        }
        if let Some((t, counts)) = self.rows {
            let package = &self.base.0.package;
            let change =
                litchi_rtf::edit::TableChange::Rows(t, package.tables()[t].row_count(), &counts);
            let native = package
                .edit_with_options(options)
                .commit_table_change(change)?;
            let commit = super::publish_format(&self.base, native, limits)?;
            return Ok((self.base, commit));
        }
        if !self.numbered.is_empty() {
            let native = self
                .tables
                .commit(self.base.package().edit_with_options(options), |edit| {
                    edit.append_numbered_paragraphs(&self.numbered)
                })
                .map_err(|e| {
                    if let litchi_rtf::edit::Error::Update { index, source } = e {
                        crate::Error::from(*source).with_item(self.first + index)
                    } else {
                        crate::Error::from(e)
                    }
                })?;
            let commit = super::publish_format(&self.base, native, limits)?;
            return Ok((self.base, commit));
        }
        if self.grids.is_empty() && self.paragraphs.is_empty() {
            let commit = super::publish_format(
                &self.base,
                super::native_edit(&self.base, limits)?.commit()?,
                limits,
            )?;
            return Ok((self.base, commit));
        }
        let native = self
            .tables
            .commit_body_with_tables(
                &self.paragraphs,
                &self.runs,
                &self.overrides,
                options,
                self.grids,
            )?
            .append_bookmarks(self.bookmarks, options)
            .map_err(|error| match error {
                litchi_rtf::edit::Error::Update { index, source } => crate::Error::from(*source)
                    .with_item(
                        self.bookmark_items
                            .get(index)
                            .copied()
                            .unwrap_or(self.first),
                    ),
                other => crate::Error::from(other)
                    .with_item(self.bookmark_items.first().copied().unwrap_or(self.first)),
            })?;
        let commit = super::publish_format(&self.base, native, limits)?;
        Ok((self.base, commit))
    }
}
