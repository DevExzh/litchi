//! Compatible ODT sets and end insertions share a single native body edit.
//! Appended children keep their source siblings' ordinals. Reads, edits of
//! new children and structural changes publish the run before resolution.
//!
//! Every set is planned against the run's base handle. A set keeps the
//! positional paths of every other node valid unless it replaces content
//! (`text`); a later set inside content an earlier set replaced closes the
//! run first, so each plan resolves against the document its sequential
//! predecessors produced. Sets whose effect would move later positional
//! paths (clearing a character-data run, replacing a run that holds notes
//! or bookmarks) are not planned here and run on their own.

use std::collections::BTreeMap;

use litchi_odt::body::{NodeId, authored_size};
use litchi_odt::transaction::{Edit, EnvelopeKind};

use super::{
    BodyPlan, Commit, Kind, LeafKind, LeafNew, LeafPlacement, Location, NewNode, Path, PathArg,
    Planned, bound, finish,
};
use crate::Result;
use crate::format::odt::Odt;
use crate::transaction::{LimitKind, SemanticLimits};
use litchi_odt::body::NamedStyleEdit;

/// The most leaf body edits one run stages (the leaf's own ceiling).
const MAX_RUN_OPERATIONS: usize = 65_536;

/// The most markup a run with appends authors. The leaf audits all of it
/// together and refuses 16 MiB of text, 250,000 attributes or 1,000,000
/// events, so a longer batch is published in several runs.
pub(crate) const MAX_RUN_AUTHORED: usize = 8 * 1024 * 1024;

/// An append authoring more than this commits alone: it can exceed an audit
/// limit by itself, and the refusal must name its own item.
pub(crate) const MAX_APPEND_AUTHORED: usize = 2 * 1024 * 1024;

/// Keep typed Writer cells within the XML, staging and patch budgets.
pub(crate) const VALUE_GROUP: usize = 1024;

/// A run of planned sets sharing one leaf edit.
pub(crate) struct Run {
    base: Odt,
    edit: Edit,
    limits: SemanticLimits,
    first_index: Option<usize>,
    styles: Vec<bool>,
    added_styles: std::collections::HashSet<String>,
    definitions: usize,
    outline: Option<(usize, usize)>,
    /// Number of children after sequential appends, by parent and kind.
    appended: [BTreeMap<NodeId, usize>; 7],
    frames: BTreeMap<NodeId, usize>,
    /// Consecutive comment adds use the published run positions.
    comments: BTreeMap<NodeId, usize>,
    formatting: Option<NodeId>,
    operations: usize,
    staged_bytes: usize,
    renamed: bool,
    /// Upper bound of the markup the appends and their formatting author.
    authored: usize,
    /// Source ranges of nodes the run edits, by start offset: `(end, node)`.
    touched: BTreeMap<usize, (usize, NodeId)>,
    /// Source ranges whose content the run replaces, by start offset.
    replaced: BTreeMap<usize, (usize, NodeId)>,
}

/// The counter of a kind that joins a run of appends.
const fn slot(kind: Kind) -> usize {
    match kind {
        Kind::Paragraph => 0,
        Kind::Run => 1,
        Kind::Hyperlink => 2,
        Kind::Footnote => 3,
        Kind::Endnote => 4,
        Kind::Comment => 6,
        _ => 5,
    }
}

impl Run {
    /// A run over the immutable handle `base`.
    pub(crate) fn new(base: &Odt, limits: &SemanticLimits) -> Result<Self> {
        Ok(Self {
            base: base.clone(),
            edit: base.body_edit()?,
            limits: *limits,
            first_index: None,
            styles: Vec::new(),
            added_styles: Default::default(),
            definitions: 0,
            outline: None,
            appended: Default::default(),
            frames: BTreeMap::new(),
            comments: BTreeMap::new(),
            formatting: None,
            operations: 0,
            staged_bytes: 0,
            renamed: false,
            authored: 0,
            touched: BTreeMap::new(),
            replaced: BTreeMap::new(),
        })
    }

    /// The transaction item index of the run's first command.
    pub(crate) const fn first_index(&self) -> Option<usize> {
        self.first_index
    }

    fn has_children(&self) -> bool {
        self.appended.iter().any(|map| !map.is_empty())
    }

    fn appends_to(&self, parent: NodeId) -> bool {
        self.appended.iter().any(|map| map.contains_key(&parent))
    }

    pub(crate) fn has_appends(&self) -> bool {
        self.outline.is_some()
            || self.definitions > 0
            || !self.frames.is_empty()
            || self.has_children()
            || !self.added_styles.is_empty()
    }

    /// Appends and ordered heading insertions preserve ordinals. A later operation
    /// addressing newly inserted content must resolve after publication.
    pub(crate) fn append(
        &mut self,
        parent: &PathArg<'_>,
        node: &NewNode<'_>,
        index: usize,
        replay: bool,
    ) -> Result<Option<Path<'static>>> {
        let kind = super::add_kind(node.kind_name());
        if self.operations >= MAX_RUN_OPERATIONS
            || self.outline.is_some() && kind != Some(Kind::Heading)
            || kind != Some(Kind::Heading)
                && !matches!(node.placement(), None | Some(crate::Placement::End))
        {
            return Ok(None);
        }
        // A signed or encrypted package refuses the edit. The ordinary add
        // reports that at once, a run only when it is published.
        if self.operations == 0
            && !matches!(
                self.base.package()?.envelope_kind(),
                Ok(EnvelopeKind::Plain)
            )
        {
            return Ok(None);
        }
        if kind == Some(Kind::Heading) {
            return self.outline_heading(parent, node, index, replay);
        }
        if kind == Some(Kind::AbstractNum) {
            let cost = node.props().iter().fold(16384usize, |n, (_, v)| {
                n.saturating_add(v.as_text().map_or(0, str::len).saturating_mul(6))
            });
            if self.operations != self.definitions
                || self.base.is_flat()
                || cost > MAX_APPEND_AUTHORED
                || self.authored.saturating_add(cost) > MAX_RUN_AUTHORED
            {
                return Ok(None);
            }
            let path = match super::definitions::append(
                &self.base,
                &mut self.edit,
                parent,
                node,
                self.definitions,
                &self.limits,
            ) {
                // Unsupported assignments are diagnosed before any level is staged.
                // The ordinary command can retry the remaining keys in warning mode.
                Err(error) if error.code() == crate::Code::UnsupportedProperty => return Ok(None),
                result => result?,
            };
            self.definitions += 1;
            self.operations += 1;
            self.authored += cost;
            self.first_index.get_or_insert(index);
            return Ok(Some(path));
        }
        if self.definitions > 0 {
            return Ok(None);
        }
        if kind == Some(Kind::Style) {
            return self.append_style(parent, node, index);
        }
        if !self.added_styles.is_empty() {
            return Ok(None);
        }
        let Some(
            kind @ (Kind::Paragraph
            | Kind::Run
            | Kind::Picture
            | Kind::TextBox
            | Kind::Hyperlink
            | Kind::Comment
            | Kind::Bookmark
            | Kind::Footnote
            | Kind::Endnote),
        ) = kind
        else {
            return Ok(None);
        };
        if kind == Kind::Comment {
            if self.operations != 0 && self.comments.is_empty()
                || self.base.body()?.has_rebound_prefixes()
            {
                return Ok(None);
            }
        } else if !self.comments.is_empty() {
            return Ok(None);
        }
        // A pending numbered paragraph can close at the insertion point.
        if kind == Kind::Paragraph && !self.replaced.is_empty() {
            return Ok(None);
        }
        let Ok(parent) = super::body_node(&self.base, parent) else {
            return Ok(None);
        };
        let target = super::leaf(&parent)?;
        let id = target.id();
        if self.formatting.is_some_and(|pending| pending != id) {
            return Ok(None);
        }
        if matches!(kind, Kind::Picture | Kind::TextBox) {
            if target.kind() != LeafKind::Paragraph
                || self.appends_to(NodeId::BODY)
                || self.base.is_flat()
                || self.formatting.is_some()
            {
                return Ok(None);
            }
            let size = node.props().iter().fold(2048usize, |n, (_, v)| {
                n.saturating_add(v.as_text().map_or(0, str::len).saturating_mul(6))
            });
            let total = self.authored.saturating_add(size);
            if size > MAX_APPEND_AUTHORED || total > MAX_RUN_AUTHORED {
                return Ok(None);
            }
            let count = self.frames.entry(id).or_insert_with(|| {
                target
                    .children()
                    .filter(|n| n.kind() == LeafKind::Frame)
                    .count()
            });
            let path = super::drawing::insert(
                &mut self.edit,
                &parent,
                kind,
                node.props(),
                Location::new(id, LeafPlacement::End),
                *count,
                &self.limits,
            )?;
            *count += 1;
            self.authored = total;
            self.operations += 1;
            self.first_index.get_or_insert(index);
            return Ok(Some(path));
        }
        let body = self.base.body()?;
        let Ok(new) = append_node(kind, node, body) else {
            return Ok(None);
        };
        if self.base.is_flat()
            && !body.has_automatic_styles()
            && matches!(new, LeafNew::FormattedParagraph { .. })
        {
            return Ok(None);
        }
        let Some(authored) = new.append_size(body) else {
            return Ok(None);
        };
        let total = self.authored.saturating_add(authored);
        if authored > MAX_APPEND_AUTHORED || total > MAX_RUN_AUTHORED {
            return Ok(None);
        }
        if let LeafNew::Comment(comment) = &new {
            if self.base.is_flat() || !target.admits(new.kind()) {
                return Ok(None);
            }
            // The isolated add names an unsupported key and can retry
            // without it. Never bypass that path on a placement refusal.
            if super::comment::validate(target, comment, node.props(), true).is_err() {
                return Ok(None);
            }
            let start = comment.after_runs.unwrap_or(if comment.range {
                0
            } else {
                target.comment_runs()
            });
            let count = self.appended[slot(kind)].entry(id).or_default();
            let last = self.comments.entry(id).or_insert_with(|| {
                let mut last = 0;
                for child in target
                    .children()
                    .filter(|n| n.kind() == LeafKind::Annotation)
                {
                    *count += 1;
                    last = child.comment_start_run().unwrap_or(0);
                }
                last
            });
            if start < *last || comment.range && comment.after_runs.is_none() && *count > 0 {
                return Ok(None);
            }
            if self
                .edit
                .insert(Location::new(id, LeafPlacement::End), &new)
                .is_err()
            {
                return Ok(None);
            }
            let path = super::child_path(&parent, kind, *count);
            *last = start;
            *count += 1;
            self.authored = total;
            self.operations += 1;
            self.first_index.get_or_insert(index);
            return Ok(Some(path));
        }
        match &new {
            LeafNew::Span { .. }
            | LeafNew::Link(_)
            | LeafNew::FormattedNote { .. }
            | LeafNew::Bookmark { .. }
                if !self.base.is_flat()
                    && (target.kind() == LeafKind::Paragraph
                        || (kind == Kind::Bookmark
                            && target.kind() == LeafKind::Heading
                            && (replay || body.contents_ranges().len() > 0)))
                    && target.admits(new.kind())
                    && !self.appends_to(NodeId::BODY) =>
            {
                self.edit
                    .append_body_run(id, &new)
                    .map_err(super::staging_error)?;
            },
            LeafNew::Paragraph { .. } | LeafNew::FormattedParagraph { .. }
                if self.frames.is_empty()
                    && id == NodeId::BODY
                    && self.appended.iter().all(|map| {
                        // The body has the lowest identity.
                        map.last_key_value()
                            .is_none_or(|(id, _)| *id == NodeId::BODY)
                    }) =>
            {
                self.edit
                    .insert(Location::new(id, LeafPlacement::End), &new)
                    .map_err(super::staging_error)?;
            },
            _ => return Ok(None),
        }
        self.formatting = None;
        self.authored = total;
        self.operations += 1;
        self.first_index.get_or_insert(index);
        let count = self.appended[slot(kind)].entry(id).or_insert_with(|| {
            target
                .children()
                .filter(|child| Kind::of(child.kind()) == Some(kind))
                .count()
        });
        let path = super::child_path(&parent, kind, *count);
        *count += 1;
        Ok(Some(path))
    }

    // A dump restores outline headings in order, using the next paragraph
    // or table as anchor. Heading ordinals are stable once the preceding
    // headings have all been staged. Other operations publish this run.
    #[cold]
    fn outline_heading(
        &mut self,
        parent: &PathArg<'_>,
        node: &NewNode<'_>,
        index: usize,
        replay: bool,
    ) -> Result<Option<Path<'static>>> {
        if self.operations > 0 && self.outline.is_none()
            || node
                .props()
                .iter()
                .any(|(k, _)| !matches!(k.as_str(), "level" | "text"))
        {
            return Ok(None);
        }
        let Ok(parent) = super::body_node(&self.base, parent) else {
            return Ok(None);
        };
        if parent.kind != Kind::Body || self.base.is_flat() {
            return Ok(None);
        }
        let body = self.base.body()?;
        if !replay && body.contents_ranges().len() == 0 {
            return Ok(None);
        }
        let (placement, at) = match node.placement() {
            None | Some(crate::Placement::End) => (LeafPlacement::End, usize::MAX),
            Some(crate::Placement::Before(path)) => {
                let Ok(anchor) = super::body_node(&self.base, path) else {
                    return Ok(None);
                };
                let Some(n) = anchor.leaf().filter(|n| {
                    matches!(n.kind(), LeafKind::Paragraph | LeafKind::Table)
                        && n.parent().is_some_and(|n| n.id() == NodeId::BODY)
                }) else {
                    return Ok(None);
                };
                (LeafPlacement::Before(n.id()), n.range().start)
            },
            _ => return Ok(None),
        };
        let (last, count) = match self.outline {
            Some(pair) => pair,
            None => self
                .base
                .last_child(&parent, Kind::Heading)?
                .map_or((0, 0), |(id, i)| {
                    (body.node(id).map_or(usize::MAX, |n| n.range().end), i + 1)
                }),
        };
        if at < last {
            return Ok(None);
        }
        let Ok(new) = super::new_node(Kind::Heading, node.props(), body) else {
            return Ok(None);
        };
        let LeafNew::Heading { text, .. } = &new else {
            return Ok(None);
        };
        let bytes =
            authored_size(body, text, &Default::default(), &Default::default()).saturating_add(128);
        if bytes > MAX_APPEND_AUTHORED || self.authored.saturating_add(bytes) > MAX_RUN_AUTHORED {
            return Ok(None);
        }
        self.edit
            .insert(Location::new(NodeId::BODY, placement), &new)
            .map_err(super::staging_error)?;
        self.outline = Some((at, count + 1));
        self.operations += 1;
        self.authored += bytes;
        self.first_index.get_or_insert(index);
        Ok(Some(super::child_path(&parent, Kind::Heading, count)))
    }

    #[cold]
    fn append_style(
        &mut self,
        parent: &PathArg<'_>,
        node: &NewNode<'_>,
        index: usize,
    ) -> Result<Option<Path<'static>>> {
        if !self.comments.is_empty()
            || !self.frames.is_empty()
            || self.has_children()
            || !self.styles.is_empty()
        {
            return Ok(None);
        }
        let body = self.base.body()?;
        if self.base.is_flat() && body.common_styles().next().is_none() {
            return Ok(None);
        }
        let parent = crate::path::resolve::get(&super::Nav::new(&self.base), parent)?;
        if !matches!(parent.kind, Kind::Document | Kind::Styles) {
            return Ok(None);
        }
        let Ok((family, id, changes)) =
            super::styles::prepare_add(&self.base, node.props(), &self.limits)
        else {
            return Ok(None);
        };
        let display = changes.display_name.as_deref().unwrap_or(&id);
        let key = format!("{family}:{id}");
        let label = format!("{family} {display}");
        if self.added_styles.contains(&key) || self.added_styles.contains(&label) {
            return Ok(None);
        }
        // A staged ID shadows any matching display name in the source.
        // Publish before resolving the reference with normal ID precedence.
        for property in ["basedOn", "next"] {
            if let Some(target) = super::add_text(node.props(), property)?
                && self.added_styles.contains(&format!("{family}:{target}"))
            {
                return Ok(None);
            }
        }
        let shared = body.common_style(&id).is_some()
            || self.added_styles.contains(&format!(
                "{}:{id}",
                if family == "text" {
                    "paragraph"
                } else {
                    "text"
                }
            ));
        self.edit
            .stage_named_style(family, &id, NamedStyleEdit::Add(&changes))
            .map_err(super::staging_error)?;
        self.added_styles.insert(key);
        self.added_styles.insert(label);
        self.first_index.get_or_insert(index);
        self.operations += 1;
        let step = if shared {
            format!(
                "{}:{id}",
                if family == "text" {
                    "character"
                } else {
                    family
                }
            )
        } else {
            id
        };
        Ok(Some(Path::from_steps([
            super::Step::new("styles"),
            super::Step::new(step),
        ])))
    }

    /// Whether `plan` must start a new run: it lies inside content an
    /// earlier set replaces, replaces content an earlier set edits, or
    /// would exceed the run's ceilings.
    pub(crate) fn requires_barrier(&self, plan: &Planned) -> bool {
        if self.outline.is_some() || self.definitions > 0 {
            return true;
        }
        let plan = match plan {
            Planned::Body(p) => p,
            Planned::Style(p) => {
                return self.has_appends()
                    || self.operations >= MAX_RUN_OPERATIONS
                    || self.styles.get(p.ordinal).copied().unwrap_or(false);
            },
        };
        if !self.added_styles.is_empty()
            || self.operations.saturating_add(plan.operations()) > MAX_RUN_OPERATIONS
        {
            return true;
        }
        let BodyPlan { id, range, staged } = plan;
        // Renaming a table back does not restore links broken by its first
        // rename. Publish that change before replacing the name again.
        if self.renamed
            && staged
                .attributes
                .iter()
                .any(|(key, _)| *key == super::Attribute::Name)
            && self.touched.contains_key(&range.start)
            && self
                .base
                .body()
                .ok()
                .and_then(|body| body.node(*id))
                .is_some_and(|node| node.kind() == LeafKind::Table)
        {
            return true;
        }
        // Resolve a formula against the table names published by earlier sets.
        if staged.value.is_some()
            && (self.renamed
                || self.operations >= VALUE_GROUP
                || self.staged_bytes.saturating_add(plan.staged_bytes())
                    > self.limits.max_staged_bytes())
        {
            return true;
        }
        if plan.operations() == 0
            && (!self.styles.is_empty()
                || self.touched.range(range.clone()).next().is_some()
                || self.formatting == Some(*id))
        {
            return true;
        }
        // An earlier input edit can have invalidated this cached result
        // without touching the formula's own path.
        if staged.reads_paragraph
            && staged.value.is_none()
            && !self.touched.is_empty()
            && self
                .base
                .body()
                .ok()
                .and_then(|body| body.node(*id))
                .is_some_and(|node| node.kind() == LeafKind::Cell && node.has_cell_formula())
        {
            return true;
        }
        // An equal-value check must see the previous set on this paragraph.
        if (staged.reads_paragraph
            || staged.frame.is_some()
            || staged.text_properties.effects.double_strike == Some(false))
            && (self.touched.contains_key(&range.start) || self.changed_parent(*id))
        {
            return true;
        }
        if self.has_appends() {
            return !self.comments.is_empty()
                || !self.frames.is_empty()
                || self.appends_to(NodeId::BODY)
                || self.appends_to(*id)
                || staged.frame.is_some()
                || staged.replaces_content()
                || !staged.attributes.is_empty()
                || self.authored.saturating_add(self.formatting_size(plan)) > MAX_RUN_AUTHORED
                || self
                    .base
                    .body()
                    .ok()
                    .and_then(|body| body.node(*id))
                    .is_none_or(|node| {
                        node.kind() != LeafKind::Paragraph || node.style_name().is_some()
                    });
        }
        let inside_replaced = self
            .replaced
            .range(..=range.start)
            .next_back()
            .is_some_and(|(_, (end, node))| *node != *id && range.end <= *end);
        let replaces_touched = staged.replaces_content()
            && self
                .touched
                .range(range.start..range.end)
                .any(|(_, (_, node))| *node != *id);
        inside_replaced || replaces_touched
    }

    fn changed_parent(&self, id: NodeId) -> bool {
        if self.styles.is_empty() {
            return false;
        }
        let Ok(body) = self.base.body() else {
            return true;
        };
        let Some(name) = body.node(id).and_then(|p| p.common_style_name()) else {
            return false;
        };
        let mut parent = body.common_style_in("paragraph", &name);
        // At most one visit per common style even on a cyclic chain.
        for _ in body.common_styles() {
            let Some(style) = parent else {
                break;
            };
            if self.styles.get(style.ordinal()).copied().unwrap_or(false) {
                return true;
            }
            parent = style.parent_style();
        }
        false
    }

    fn formatting_size(&self, plan: &BodyPlan) -> usize {
        let staged = &plan.staged;
        self.base.body().map_or(usize::MAX, |body| {
            authored_size(
                body,
                "",
                &staged.text_properties,
                &staged.paragraph_properties,
            )
        })
    }

    /// Stage `plan`, recording `index` as the run's first item.
    ///
    /// # Errors
    ///
    /// The leaf's staging refusal, or a transaction limit.
    pub(crate) fn stage(&mut self, plan: Planned, index: usize) -> Result<bool> {
        let mut plan = match plan {
            Planned::Body(p) => p,
            Planned::Style(p) => {
                let staged = self.staged_bytes.saturating_add(p.bytes);
                bound(
                    LimitKind::StagedBytes,
                    staged,
                    self.limits.max_staged_bytes(),
                )?;
                let changed = p.changes != Default::default();
                if changed {
                    self.edit
                        .stage_named_style(p.family, &p.id, NamedStyleEdit::Set(&p.changes))
                        .map_err(super::staging_error)?;
                    if p.ordinal >= self.styles.len() {
                        self.styles.resize(p.ordinal + 1, false);
                    }
                    self.styles[p.ordinal] = true;
                }
                self.operations += 1;
                self.staged_bytes = staged;
                self.first_index.get_or_insert(index);
                return Ok(changed);
            },
        };
        if plan.operations() == 0 {
            self.first_index.get_or_insert(index);
            return Ok(false);
        }
        let operations = self.operations.saturating_add(plan.operations());
        bound(
            LimitKind::Operations,
            operations,
            self.limits.max_operations().max(MAX_RUN_OPERATIONS),
        )?;
        let staged_bytes = self.staged_bytes.saturating_add(plan.staged_bytes());
        bound(
            LimitKind::StagedBytes,
            staged_bytes,
            self.limits.max_staged_bytes(),
        )?;
        plan.stage(&mut self.edit)?;
        self.renamed |= plan
            .staged
            .attributes
            .iter()
            .any(|(key, _)| *key == super::Attribute::Name);
        if self.has_appends() {
            self.authored = self.authored.saturating_add(self.formatting_size(&plan));
            self.formatting = Some(plan.id);
        } else {
            self.touched
                .insert(plan.range.start, (plan.range.end, plan.id));
            if plan.staged.replaces_content() {
                self.replaced
                    .insert(plan.range.start, (plan.range.end, plan.id));
            }
        }
        self.operations = operations;
        self.staged_bytes = staged_bytes;
        self.first_index.get_or_insert(index);
        Ok(true)
    }

    /// Commit the run's edit as one leaf transaction.
    ///
    /// # Errors
    ///
    /// The leaf's commit failure or the snapshot limit.
    pub(crate) fn commit(self) -> Result<(Odt, Commit)> {
        let commit = finish(&self.base, self.edit, self.operations, &self.limits)?;
        Ok((self.base, commit))
    }
}

/// Single adds can format the inserted node in a second edit. An append run
/// instead supplies those same properties when rendering the paragraph.
pub(super) fn append_node(
    kind: Kind,
    node: &NewNode<'_>,
    body: litchi_odt::body::Body<'_>,
) -> Result<LeafNew> {
    let new = super::new_node(kind, node.props(), body)?;
    let LeafNew::Paragraph { text, style } = new else {
        return Ok(new);
    };
    let props = super::paragraph_formatting(kind, node.props());
    if props.is_empty() {
        return Ok(LeafNew::Paragraph { text, style });
    }
    let format = super::translate(kind, &props, body, None)?;
    if format.paragraph_properties.is_empty() && format.text_properties.is_empty() {
        return Ok(LeafNew::Paragraph { text, style });
    }
    Ok(LeafNew::FormattedParagraph {
        text,
        style,
        properties: Box::new((format.text_properties, format.paragraph_properties)),
    })
}

// The same small add commands share a publication on replay in either
// mode. Bound each best-effort window well below the staging and XML
// limits, including the markup of every escaped character.
pub(crate) const REPLAY_WINDOW: usize = 128;

// A contents dump packs plain text into the paragraph add and emits
// internal links before its index. Ordinary paragraph/run dumps keep
// their original single-command history, including after a picture.
pub(crate) fn starts_outline(item: &crate::BatchItem<'_>) -> bool {
    if item.command != "add" {
        return false;
    }
    match item.kind.as_deref() {
        Some("toc" | "heading") => true,
        Some("paragraph") => {
            item.parent.as_deref() == Some("/body")
                && item.props.as_ref().is_some_and(|props| {
                    props.get(crate::keys::TEXT).is_some()
                        && props.get(crate::Key::wire("listStyle")).is_none()
                })
        },
        Some("hyperlink") => item
            .props
            .as_ref()
            .and_then(|props| props.get(crate::keys::URL))
            .and_then(crate::PropValue::as_text)
            .is_some_and(|url| url.starts_with("#_Toc") || url.starts_with("#__RefHeading__")),
        _ => false,
    }
}

// Direct formatting creates one automatic style. A named style may need
// to be resolved after a preceding edit and is handled individually.
fn inline_key(key: &str) -> bool {
    super::spec::RUN_PROPS[2..].iter().any(|p| p.name == key)
}

/// Sets on cell paragraphs, their runs and the final typed value sets
/// can share a native edit even when the document has no outline.
pub(crate) fn cell_command(item: &crate::BatchItem<'_>) -> bool {
    let Some(path) = item.path.as_deref().or(item.parent.as_deref()) else {
        return false;
    };
    if !path.starts_with("/body/") || !path.contains("/tbl[") || !path.contains("/tc[") {
        return false;
    }
    match item.command.as_str() {
        "set" => {
            path.ends_with("/p[1]")
                || item
                    .props
                    .as_ref()
                    .is_some_and(|p| p.get(crate::Key::wire("value")).is_some())
        },
        "add" => item.kind.as_deref() == Some("run") && path.ends_with("/p[1]"),
        _ => false,
    }
}

pub(crate) fn replay_group(item: &crate::BatchItem<'_>) -> Option<Kind> {
    if item.command != "add" || item.after.is_some() || item.index.is_some() {
        return None;
    }
    let parent = item.parent.as_deref()?;
    let kind = match item.kind.as_deref()? {
        "paragraph" if parent == "/body" => Kind::Paragraph,
        // Appends to existing cell paragraphs use the same native run as
        // body inlines. A table add or a cell edit still ends the group.
        "run" | "hyperlink" | "footnote" | "endnote"
            if parent.starts_with("/body/p[")
                || parent.starts_with("/body/tbl[") && parent.contains("]/p[") =>
        {
            Kind::Run
        },
        "heading" if parent == "/body" => Kind::Heading,
        "bookmark" if parent.starts_with("/body/h[") => Kind::Bookmark,
        _ => return None,
    };
    if item.before.is_some() && kind != Kind::Heading {
        return None;
    }
    let mut bytes = 0;
    if let Some(props) = &item.props {
        for (key, value) in props {
            let simple = match kind {
                // Direct paragraph properties precede tabs, borders and lists.
                Kind::Paragraph => {
                    key.as_str() == "text"
                        || super::spec::PARAGRAPH_PROPS[2..27]
                            .iter()
                            .any(|p| p.name == key.as_str())
                        || inline_key(key.as_str())
                },
                Kind::Heading => matches!(key.as_str(), "text" | "level"),
                Kind::Run => matches!(key.as_str(), "text" | "url") || inline_key(key.as_str()),
                _ => key.as_str() == "name",
            };
            if !simple || matches!(value, crate::PropValue::List(_)) {
                return None;
            }
            // Whitespace and references can expand to whole XML elements.
            let text = value.as_text().unwrap_or_default();
            bytes += text.len();
            if bytes > 1024 || text.len() > 256 && text.contains(['\t', '\n', '\r', '\x0b']) {
                return None;
            }
        }
    }
    Some(kind)
}
