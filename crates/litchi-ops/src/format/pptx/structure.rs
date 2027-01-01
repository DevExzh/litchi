//! Structural additions delegate authoring and preservation to the native owner.
use super::node::Item;
use super::spec::{Kind, SLIDE_WRITE_TABLE, SlideProperty};
use super::write::{
    Commit, Proof, native_snapshot_budget, opened_edit_options, source_edit_options,
};
use super::{Editable, Nav, Pptx, PptxOwner};
use crate::path::PathArg;
use crate::registry::Operation;
use crate::transaction::{Error as TxError, LimitKind, SemanticLimits};
use crate::value::Scalar;
use crate::{Code, Error, NewNode, Placement, Result};
use litchi_core::selector::{Path, Predicate, Step};
use litchi_core::{FileFormat, Position};
use std::sync::Arc;

impl Pptx {
    // Admit the owner without promoting a source-backed presentation.  The
    // native source transaction retains the positional source and returns its
    // own exact-source proof.
    pub(super) fn admit_structural_owner(&self) -> Result<()> {
        if self.signature() == super::Signature::Signed {
            return Err(super::signature::refusal(FileFormat::Pptx));
        }
        if !self.0.retain_source {
            return Err(super::source_not_retained());
        }
        Ok(())
    }

    pub(super) fn commit_source_edit(
        &self,
        source: Editable,
        edit: litchi_pptx::source::Edit,
        operations: usize,
    ) -> Result<Commit> {
        let (target, patch) = edit.commit()?.into_parts();
        let after = if patch.is_noop() {
            self.clone()
        } else {
            self.adopt_source(target.clone())?
        };
        Ok(Commit::new(
            after,
            source,
            Editable::Source(target),
            Proof::Source(patch),
            operations,
        ))
    }

    pub(super) fn publish_opened(
        &self,
        source: Editable,
        commit: litchi_pptx::opened::Commit,
        operations: usize,
    ) -> Commit {
        let (target, patch) = commit.into_parts();
        let target = Arc::new(target);
        let after = if patch.is_noop() {
            self.clone()
        } else {
            self.adopt_eager(Arc::clone(&target))
        };
        Commit::new(
            after,
            source,
            Editable::Eager(target),
            Proof::Eager(patch),
            operations,
        )
    }

    #[cold]
    pub(super) fn layout_error(&self, cause: litchi_pptx::Error, key: &str) -> Error {
        let ambiguous = matches!(cause, litchi_pptx::Error::AmbiguousSlideLayoutName { .. });
        let err = match cause {
            litchi_pptx::Error::Refused(r) if r.operation() == "select_slide_layout" => {
                return error(Code::UnsupportedCapability, r.reason());
            },
            litchi_pptx::Error::SlideLayoutNameNotFound(_) => super::write::native_error(cause),
            litchi_pptx::Error::AmbiguousSlideLayoutName { .. } => {
                error(Code::InvalidValue, "ambiguous slide layout name")
            },
            _ => return super::write::native_error(cause),
        }
        .with_property_wire(key.to_owned());
        let mut names = Vec::new();
        match &self.0.owner {
            PptxOwner::Source(presentation) => {
                for master in 0..self.masters_in_catalog().unwrap_or_default() {
                    if let Ok(Some(layouts)) = presentation.layouts(Position::new(master)) {
                        names.extend(
                            layouts
                                .iter()
                                .map(|layout| layout.name().map(str::to_owned)),
                        );
                    }
                }
            },
            PptxOwner::Eager(package) => {
                if let Ok(layouts) = package.presentation().and_then(|p| p.slide_layouts()) {
                    names.extend(layouts.iter().map(|layout| layout.name().ok()));
                }
            },
        }
        let names = names
            .into_iter()
            .zip(1..)
            .filter_map(|(name, position)| {
                let name = name?;
                Some(if ambiguous {
                    format!("{position} ({name})")
                } else {
                    name
                })
            })
            .collect::<Vec<_>>()
            .join(", ");
        err.with_suggestion(if ambiguous {
            format!("use the position of a layout: {names}")
        } else {
            format!("available layouts are {names}")
        })
    }

    /// Whether this owner can add an empty slide through the source-native
    /// transaction.  Source owners retain the original package and can stage
    /// the presentation binding plus a fresh slide/layout relationship.
    pub(crate) fn supports_slide_add(&self) -> bool {
        self.0.retain_source
            && self.signature() != super::Signature::Signed
            && (matches!(self.0.owner, PptxOwner::Source(_))
                || self.signature() == super::Signature::RemovalAuthorized
                || matches!(self.0.owner, PptxOwner::Eager(_)))
    }

    /// Drawing insertion has separate admission rules from slide insertion.
    pub(crate) fn supports_shape_add(&self) -> bool {
        self.0.retain_source
            && self.signature() != super::Signature::Signed
            && (matches!(self.0.owner, PptxOwner::Source(_) | PptxOwner::Eager(_))
                || self.signature() == super::Signature::RemovalAuthorized)
    }
    pub(crate) fn add(
        &self,
        parent: PathArg<'_>,
        node: NewNode<'_>,
    ) -> Result<(Commit, Path<'static>)> {
        self.add_with_limits(parent, node, &SemanticLimits::default())
    }
    pub(crate) fn add_with_limits(
        &self,
        parent: PathArg<'_>,
        node: NewNode<'_>,
        limits: &SemanticLimits,
    ) -> Result<(Commit, Path<'static>)> {
        self.check_source()?;
        let result = self
            .add_across_slides(parent, node, limits)
            .and_then(|(commit, path)| {
                // Drawings already proved the exact native ID and kind while
                // assembling the private result. Verify the remaining paths
                // before exposing the revision to the caller or batch.
                if !path.last().is_some_and(|step| {
                    matches!(
                        step.name(),
                        "shape"
                            | "connector"
                            | "ole"
                            | "picture"
                            | "table"
                            | "chart"
                            | "smartart"
                            | "audio"
                            | "video"
                            | "media"
                    )
                }) {
                    crate::path::resolve::get(&Nav::new(&commit.after), &PathArg::from(&path))?;
                }
                Ok((commit, path))
            })
            .map_err(|e| e.with_format(FileFormat::Pptx));
        self.check_source()?;
        result
    }
    /// Resolve the public path against the private output. Only a verified
    /// identity may escape in an add result. The text-box fast path proves
    /// the same lookup from the exact revision's direct-shape index.
    pub(super) fn verify_inserted_drawing(
        &self,
        path: &Path<'_>,
        kind: Kind,
        id: u32,
        children: usize,
    ) -> Result<()> {
        let missing = || {
            error(
                Code::UnsupportedCapability,
                "the inserted drawing or its content is not addressable at the returned path",
            )
        };
        if kind == Kind::Shape
            && let Some(revision) = &self.0.revision
            && let [slide, shape] = path.steps()
            && slide.name() == "slide"
            && shape.name() == "shape"
            && let [Predicate::Index(s)] = slide.predicates()
            && let [Predicate::Index(n)] = shape.predicates()
            && revision
                .presentation()?
                .slide(s.get())?
                .proves_appended_shape(*n, id)?
        {
            return Ok(());
        }
        let nav = Nav::new(self);
        let resolved = crate::path::resolve::get(&nav, &PathArg::from(path))?;
        let Item::Tree(tree) = resolved.item() else {
            return Err(missing());
        };
        if tree.kind != kind
            || tree.handle.view().id() != Some(id)
            || tree.handle.parent().is_some()
        {
            return Err(missing());
        }
        let child = match kind {
            Kind::Chart => {
                if tree
                    .chart(self)?
                    .is_none_or(|chart| chart.series.len() != children)
                {
                    return Err(missing());
                }
                "series"
            },
            Kind::SmartArt => {
                if tree
                    .diagram(self)?
                    .is_none_or(|diagram| diagram.children(None).count() != children)
                {
                    return Err(missing());
                }
                "node"
            },
            _ => return Ok(()),
        };
        if let Some(last) = children.checked_sub(1) {
            let mut nested = path.clone();
            nested
                .push(Step::new(child).with(Predicate::Index(Position::new(last))))
                .map_err(|_| missing())?;
            let selected = crate::path::resolve::get(&nav, &PathArg::from(&nested))?;
            let owner = match selected.item() {
                Item::Series(item) => &item.chart,
                Item::DiagramNode(item) => &item.smartart,
                _ => return Err(missing()),
            };
            if owner.handle.view().id() != Some(id) {
                return Err(missing());
            }
        }
        Ok(())
    }

    pub(super) fn slide_placement(&self, placement: Option<&Placement<'_>>) -> Result<usize> {
        let nav = Nav::new(self);
        let count = self.slides_in_catalog()?;
        let relative = |path: &PathArg<'_>| -> Result<usize> {
            let node = crate::path::resolve::get(&nav, path)?;
            match node.item() {
                Item::Slide(slide) => Ok(slide.position as usize),
                _ => Err(error(
                    Code::UnsupportedType,
                    "slide placement requires a slide sibling",
                )),
            }
        };
        Ok(match placement {
            None | Some(Placement::End) => count,
            Some(Placement::Start) => 0,
            Some(Placement::Position(position)) => position.get(),
            Some(Placement::Before(path)) => relative(path)?,
            Some(Placement::After(path)) => relative(path)?
                .checked_add(1)
                .ok_or_else(|| error(Code::OutOfRange, "slide position overflow"))?,
            Some(Placement::Into(path, position)) => {
                if !matches!(
                    crate::path::resolve::get(&nav, path)?.item(),
                    Item::Presentation
                ) {
                    return Err(error(
                        Code::UnsupportedType,
                        "slide placement requires the presentation root",
                    ));
                }
                position.map_or(count, Position::get)
            },
        })
    }

    pub(super) fn add_inner(
        &self,
        parent: PathArg<'_>,
        node: NewNode<'_>,
        limits: &SemanticLimits,
    ) -> Result<(Commit, Path<'static>)> {
        // The element kind first: a kind the deck
        // cannot add is `unsupported_element` whatever its parent; an
        // addable kind under the wrong parent is `unsupported_type`.
        if crate::format::chart::series_kind(node.kind_name()) {
            return self.add_series(parent, node, limits);
        }
        if super::zoom::kind(node.kind_name()) {
            return self.add_frame(parent, node, limits);
        }
        if super::animation::kind(node.kind_name()) {
            return self.add_animation(parent, node, limits);
        }
        if ["ole", "embed", "object", "oleobject"]
            .iter()
            .any(|k| node.kind_name().eq_ignore_ascii_case(k))
        {
            return self.add_ole(parent, &node, limits);
        }
        if !ADDABLE
            .iter()
            .any(|kind| node.kind_name().eq_ignore_ascii_case(kind))
        {
            return Err(error(
                Code::UnsupportedElement,
                "this element kind cannot be added to a PPTX presentation yet",
            )
            .with_suggestion(
                "addable: slide, shape (textbox), group, animation, connector, picture, ole, chart, equation, table (and its rows and columns), smartart (and its nodes), hyperlink, media, comment, modernComment, placeholder, notes, paragraph and run; capabilities() lists the gaps",
            ));
        }
        if ["connector", "connection"]
            .iter()
            .any(|k| node.kind_name().eq_ignore_ascii_case(k))
        {
            return self
                .add_connector(parent, &node, limits, None)
                .map_err(|e| super::write::request::spelled(node.props(), e));
        }
        if node.kind_name().eq_ignore_ascii_case("group") {
            return self
                .add_group(parent, &node, limits)
                .map_err(|e| super::write::request::spelled(node.props(), e));
        }
        if ["picture", "image", "img"]
            .iter()
            .any(|kind| node.kind_name().eq_ignore_ascii_case(kind))
        {
            return self.add_picture(parent, node, limits);
        }
        if node.kind_name().eq_ignore_ascii_case("chart") {
            return self.add_chart(parent, node, limits);
        }
        if node.kind_name().eq_ignore_ascii_case("equation")
            || node.kind_name().eq_ignore_ascii_case("math")
        {
            return self.add_equation(parent, node, limits);
        }
        if node.kind_name().eq_ignore_ascii_case("smartart") {
            return self.add_smartart(parent, node, limits);
        }
        if node.kind_name().eq_ignore_ascii_case("node") {
            return self.add_smartart_node(parent, node, limits);
        }
        if ["video", "audio", "media"]
            .iter()
            .any(|kind| node.kind_name().eq_ignore_ascii_case(kind))
        {
            return self.add_media(parent, node, limits);
        }
        if node.kind_name().eq_ignore_ascii_case("hyperlink")
            || node.kind_name().eq_ignore_ascii_case("hlink")
        {
            return self.add_hyperlink(parent, node, limits);
        }
        if node.kind_name().eq_ignore_ascii_case("col")
            || node.kind_name().eq_ignore_ascii_case("column")
        {
            return self.add_column(parent, node, limits);
        }
        if node.kind_name().eq_ignore_ascii_case("comment") {
            return self.add_comment(parent, node, limits);
        }
        if MODERN_KINDS
            .iter()
            .any(|kind| node.kind_name().eq_ignore_ascii_case(kind))
        {
            return self.add_modern_comment(parent, node, limits);
        }
        // Placeholders and speaker notes.
        if node.kind_name().eq_ignore_ascii_case("placeholder")
            || node.kind_name().eq_ignore_ascii_case("ph")
        {
            return self.add_placeholder(parent, node, limits);
        }
        if node.kind_name().eq_ignore_ascii_case("notes") {
            return self.add_notes(parent, node, limits);
        }
        if node.kind_name().eq_ignore_ascii_case("tr")
            || node.kind_name().eq_ignore_ascii_case("row")
        {
            return self.add_row(parent, node, limits);
        }
        if node.kind_name().eq_ignore_ascii_case("table") {
            return self.add_table(parent, node, limits);
        }
        if ["paragraph", "p", "para"]
            .iter()
            .any(|kind| node.kind_name().eq_ignore_ascii_case(kind))
        {
            return self.add_paragraph(parent, node, limits);
        }
        if node.kind_name().eq_ignore_ascii_case("run")
            || node.kind_name().eq_ignore_ascii_case("r")
        {
            return self.add_run(parent, node, limits);
        }
        if node.kind_name().eq_ignore_ascii_case("shape")
            || node.kind_name().eq_ignore_ascii_case("textbox")
        {
            // `add_text_box` constructs its bounded native edit on every
            // success path, which performs strict admission once.
            let source = self.editable_owner()?;
            return self.add_text_box(parent, node, source, limits);
        }
        let nav = Nav::new(self);
        if !matches!(
            crate::path::resolve::get(&nav, &parent)?.item(),
            Item::Presentation
        ) {
            return Err(error(
                Code::UnsupportedType,
                "slides require the presentation root as parent",
            ));
        }
        debug_assert!(node.kind_name().eq_ignore_ascii_case("slide"));
        let mut layout = None;
        let mut layout_key = "layout";
        let mut name = None;
        let mut hidden = None;
        let mut background = None;
        let mut advance = super::advance::Advance::default();
        let mut transition = None;
        // OfficeCLI's title and body shorthand.
        let mut title = None;
        let mut body = None;
        let mut assigned = [false; super::spec::SLIDE_WRITE_COUNT];
        let mut staged_bytes = 0_usize;
        for (key, value) in node.props().iter() {
            let (index, entry) = SLIDE_WRITE_TABLE
                .resolve(key.as_str())
                .map_err(|e| e.with_property_wire(key.as_str().to_owned()))?;
            if std::mem::replace(&mut assigned[index], true) {
                return Err(error(
                    Code::InvalidArgument,
                    "slide property was assigned more than once",
                )
                .with_property_wire(entry.spec.name));
            }
            let prepared = entry.prepare(Operation::Add, value, |property, value| {
                match property {
                    SlideProperty::Layout
                    | SlideProperty::Name
                    | SlideProperty::Title
                    | SlideProperty::Text => {
                        let value = match value {
                            Some(Scalar::Text(value)) => value,
                            None => "",
                            _ => unreachable!("slide text property coercion"),
                        };
                        staged_bytes = staged_bytes.saturating_add(value.len());
                        bound(
                            LimitKind::StagedBytes,
                            staged_bytes,
                            limits.max_staged_bytes(),
                        )?;
                        if !matches!(property, SlideProperty::Layout) {
                            super::write::validate_text(value)
                                .map_err(|error| error.with_property_wire(entry.spec.name))?;
                        }
                        let mut owned = String::new();
                        owned
                            .try_reserve_exact(value.len())
                            .map_err(|source| Error::from(TxError::Allocation { source }))?;
                        owned.push_str(value);
                        match property {
                            SlideProperty::Layout => {
                                layout = Some(owned);
                                layout_key = key.as_str();
                            },
                            SlideProperty::Name => name = Some(owned),
                            SlideProperty::Title => title = Some(owned),
                            SlideProperty::Text => body = Some(owned),
                            SlideProperty::Hidden
                            | SlideProperty::Notes
                            | SlideProperty::Background
                            | SlideProperty::AdvanceClick
                            | SlideProperty::AdvanceTime
                            | SlideProperty::Transition => {
                                unreachable!("text property")
                            },
                        }
                    },
                    SlideProperty::Background => {
                        super::background::assign(&mut background, entry.spec.name, value, limits)?
                    },
                    SlideProperty::AdvanceClick | SlideProperty::AdvanceTime => {
                        advance.assign(property, value)
                    },
                    SlideProperty::Notes => unreachable!("notes are not an add setter"),
                    SlideProperty::Transition => {
                        transition = super::write::transition::assignment(value)?
                    },
                    SlideProperty::Hidden => {
                        let Some(Scalar::Bool(value)) = value else {
                            unreachable!("slide visibility coercion")
                        };
                        staged_bytes = staged_bytes.saturating_add(size_of::<bool>());
                        bound(
                            LimitKind::StagedBytes,
                            staged_bytes,
                            limits.max_staged_bytes(),
                        )?;
                        hidden = Some(value);
                    },
                }
                Ok(())
            });
            prepared.map_err(|e| e.with_property_wire(key.as_str()))?;
        }
        // A new slide has no transition that `none` could clear, so its
        // timing still applies.
        let transition = if advance.assigned() {
            advance.apply(transition)
        } else {
            transition
        };
        // Explicit empty values fail the registry's NotEmpty check.
        let layout = layout.unwrap_or_default();
        bound(LimitKind::ExpandedTargets, 1, limits.max_expanded_targets())?;
        let index = self.slide_placement(node.placement())?;
        let source = self.editable_owner()?;
        // Placeholder text is staged by the eager editor: a source owner is
        // promoted for a slide added with `title` or `text`, as comment and
        // notes writes promote it.
        let shorthand =
            title.is_some() || body.is_some() || transition.is_some() || background.is_some();
        let native_limit = native_snapshot_budget(limits);
        let (target, proof, after, inserted) = match &source {
            Editable::Source(_) | Editable::Eager(_) if shorthand => {
                let package = self.eager_base(&source)?;
                let mut edit = package
                    .edit_with_options(opened_edit_options(native_limit))
                    .map_err(super::write::native_error)?;
                let (_, inserted) = edit
                    .insert_slide_located(Position::new(index), &layout)
                    .map_err(|e| self.layout_error(e, layout_key))?;
                edit.set_slide_properties(inserted, name.as_deref(), hidden)?;
                if let Some(bg) = &background {
                    edit.set_slide_backgrounds(&[inserted], bg)?;
                }
                if let Some(transition) = transition {
                    edit.set_slide_transition(inserted, Some(&transition))?;
                }
                if let Some(title) = &title {
                    let _ = edit.put_placeholder_text(
                        inserted,
                        litchi_pptx::PlaceholderKind::Title,
                        None,
                        title,
                    )?;
                }
                if let Some(body) = &body {
                    // OfficeCLI's content slot: `type="body" idx="1"`.
                    let _ = edit.put_placeholder_text(
                        inserted,
                        litchi_pptx::PlaceholderKind::Body,
                        Some(1),
                        body,
                    )?;
                }
                let (target, patch) = edit.commit()?.into_parts();
                let target = Arc::new(target);
                let after = self.adopt_eager(Arc::clone(&target));
                (
                    Editable::Eager(target),
                    Proof::Eager(patch),
                    after,
                    inserted,
                )
            },
            Editable::Source(package) => {
                let mut edit = package
                    .edit_with_options(source_edit_options(native_limit))
                    .map_err(super::write::native_error)?;
                let (_, inserted) = edit
                    .insert_slide_located(Position::new(index), &layout)
                    .map_err(|e| self.layout_error(e, layout_key))?;
                edit.set_slide_properties(inserted, name.as_deref(), hidden)?;
                let (target, patch) = edit.commit()?.into_parts();
                let after = self.adopt_source(target.clone())?;
                (
                    Editable::Source(target),
                    Proof::Source(patch),
                    after,
                    inserted,
                )
            },
            Editable::Eager(package) => {
                let mut edit = package
                    .edit_with_options(opened_edit_options(native_limit))
                    .map_err(super::write::native_error)?;
                let (_, inserted) = edit
                    .insert_slide_located(Position::new(index), &layout)
                    .map_err(|e| self.layout_error(e, layout_key))?;
                edit.set_slide_properties(inserted, name.as_deref(), hidden)?;
                let (target, patch) = edit.commit()?.into_parts();
                let target = Arc::new(target);
                let after = self.adopt_eager(Arc::clone(&target));
                (
                    Editable::Eager(target),
                    Proof::Eager(patch),
                    after,
                    inserted,
                )
            },
        };
        let path = Path::from_steps([Step::new("slide").with(Predicate::Index(inserted))]);
        Ok((Commit::new(after, source, target, proof, 1), path))
    }
}
/// The modern comment kind and its aliases.
const MODERN_KINDS: &[&str] = &[
    "moderncomment",
    "modern-comment",
    "thread",
    "threadedcomment",
];

/// The element kinds a PPTX `add` creates (with their aliases).
const ADDABLE: &[&str] = &[
    "slide",
    "shape",
    "textbox",
    "group",
    "connector",
    "connection",
    "picture",
    "image",
    "img",
    "chart",
    "equation",
    "math",
    "comment",
    "moderncomment",
    "modern-comment",
    "thread",
    "threadedcomment",
    "placeholder",
    "ph",
    "notes",
    "smartart",
    "node",
    "col",
    "column",
    "tr",
    "row",
    "table",
    "hyperlink",
    "hlink",
    "video",
    "audio",
    "media",
    "paragraph",
    "p",
    "para",
    "run",
    "r",
];

pub(super) fn bound(kind: LimitKind, observed: usize, maximum: usize) -> Result<()> {
    if observed > maximum {
        return Err(TxError::Limit {
            kind,
            observed,
            maximum,
        }
        .into());
    }
    Ok(())
}
pub(super) fn error(code: Code, message: &'static str) -> Error {
    Error::new(code, message).with_format(FileFormat::Pptx)
}

pub(super) fn structural_error(cause: litchi_pptx::Error) -> Error {
    if let Some(refusal) = cause.refusal() {
        return error(crate::error::refusal_code(refusal.kind()), refusal.reason());
    }
    super::write::native_error(cause)
}
