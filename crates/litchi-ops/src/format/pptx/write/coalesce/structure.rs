//! Consecutive direct adds or removals. The caller retains the wire items
//! until publication so a declined splice can use ordinary item dispatch.
use super::{
    Commit, DirectKind, NativeEdit, Pptx, SemanticLimits, commit_native, direct_path, index_of,
    new_native_edit_with_snapshot_budget,
};
use crate::batch::{BatchItem, BatchOp};
use crate::format::pptx::shape_add::Addition;
use litchi_core::Position;
use litchi_core::selector::{Path, Predicate, Step};
use litchi_pptx::opened::{ShapeAddition, ShapeBatch, TextAssignment, TextTarget};

type Paths = Vec<Option<Box<Path<'static>>>>;

fn slide(op: &BatchOp<'_>) -> Option<usize> {
    match op {
        BatchOp::Add { parent, node }
            if parent.path().is_absolute()
                && ["shape", "textbox"]
                    .iter()
                    .any(|k| node.kind_name().eq_ignore_ascii_case(k)) =>
        {
            let [step] = parent.path().steps() else {
                return None;
            };
            index_of(step, &["slide"])
        },
        BatchOp::Remove { target } => Some(direct_path(target.path()?.path())?.0),
        _ => None,
    }
}

impl super::CachedScene {
    /// Resolve a missing ordinal through the ordinary navigator so the
    /// available children and path offset come from the very same scene.
    pub(super) fn missing_shape(
        &self,
        file: &Pptx,
        path: &crate::path::PathArg<'_>,
        slide: usize,
        kind: DirectKind,
        ordinal: usize,
    ) -> Option<crate::Error> {
        if super::direct_handle(self, kind, ordinal).ok()?.is_some() {
            return None;
        }
        let nav = crate::format::pptx::Nav::with_slide_scene(
            file,
            u32::try_from(slide).ok()?,
            self.scene.as_ref()?,
        );
        crate::path::resolve::get(&nav, path)
            .err()
            .filter(|e| e.code() == crate::Code::PathNotFound)
            .map(|e| e.with_format(litchi_core::FileFormat::Pptx))
    }
}

impl Pptx {
    /// A declined removal splice has not changed any ordinals. Only
    /// consecutive misses before the first possible removal share the scene.
    pub(crate) fn missing_removals(
        &self,
        items: &[BatchItem<'_>],
        report: &mut dyn FnMut(crate::Error),
    ) {
        if !self.supports_shape_removal() || self.check_source_for_write().is_err() {
            return;
        }
        let mut cached = None;
        let mut previous: Option<(&str, crate::Error)> = None;
        for item in items {
            let Ok(BatchOp::Remove { target }) = BatchOp::try_from(item) else {
                break;
            };
            let Some(path) = target.path() else { break };
            // Only identical spellings share the available-child diagnostic:
            // the offset is relative to the original path.
            if let Some((text, error)) = &previous
                && path.text() == Some(*text)
            {
                report(error.clone());
                continue;
            }
            let Some((slide, kind, ordinal, None)) = direct_path(path.path()) else {
                break;
            };
            if cached.is_none() {
                let Ok(Some(scene)) = super::coalescible_scene(self, slide) else {
                    break;
                };
                cached = Some((slide, scene));
            }
            let Some((position, scene)) = &cached else {
                break;
            };
            if slide != *position {
                break;
            }
            let Some(error) = scene.missing_shape(self, path, slide, kind, ordinal) else {
                break;
            };
            previous = path.text().map(|text| (text, error.clone()));
            report(error);
        }
    }

    // Appends cannot change slide ordinals. Other parents and existing
    // shape targets can depend on the preceding commands in the group.
    pub(crate) fn independent_shape_refusal(
        &self,
        op: &BatchOp<'_>,
        limits: &SemanticLimits,
    ) -> Option<crate::Error> {
        let missing = |pos| self.slides_in_catalog().is_ok_and(|count| pos >= count);
        let path = match op {
            BatchOp::Add { parent, node } => {
                if !missing(slide(op)?) {
                    return Addition::parse(node, limits).err();
                }
                parent
            },
            BatchOp::Set { target, props } => {
                let path = target.path()?;
                // Paragraph and run text have their own admission errors.
                // Resolve those commands in order through the ordinary writer.
                let (pos, DirectKind::Shape, _, None) = direct_path(path.path())? else {
                    return None;
                };
                if !missing(pos) {
                    return None;
                }
                super::admit_shape_props(props, limits).ok()?;
                path
            },
            _ => return None,
        };
        // Preserve the exact missing-child diagnostic without opening a shape edit.
        crate::path::resolve::get(&crate::format::pptx::Nav::new(self), path).err()
    }

    /// Decline an invalid first item before buffering the rest of a group.
    /// The ordinary command supplies its precise refusal or warning.
    pub(crate) fn starts_shape_group(&self, item: &BatchItem<'_>, limits: &SemanticLimits) -> bool {
        if crate::format::pptx::animation::candidate(item) {
            return true;
        }
        match BatchOp::try_from(item) {
            Ok(BatchOp::Add { node, .. }) => {
                crate::format::pptx::animation::kind(node.kind_name())
                    || crate::format::pptx::zoom::kind(node.kind_name())
                    || Addition::parse(&node, limits).is_ok()
            },
            Ok(BatchOp::Remove { target }) => {
                let Some((slide, DirectKind::Shape, ordinal, None)) =
                    target.path().and_then(|p| direct_path(p.path()))
                else {
                    return false;
                };
                if self.0.revision.is_none()
                    && let crate::format::pptx::PptxOwner::Source(owner) = &self.0.owner
                {
                    return owner.slide(slide).is_some_and(|s| {
                        s.may_have_shape(Position::new(ordinal)).unwrap_or(false)
                    });
                }
                true
            },
            _ => false,
        }
    }

    pub(crate) fn direct_shapes(
        &self,
        items: &[BatchItem<'_>],
        limits: &SemanticLimits,
    ) -> Option<(Commit, Paths)> {
        if items.first()?.from.is_some() && items.first()?.kind.is_none() {
            return self.append_copies(items, limits);
        }
        if !self.supports_shape_add() || !self.supports_shape_removal() {
            return None;
        }
        if items
            .first()?
            .kind
            .as_deref()
            .is_some_and(crate::format::pptx::zoom::kind)
        {
            return self.direct_zooms(items, limits);
        }
        if crate::format::pptx::animation::candidate(items.first()?) {
            return self.direct_animations(items, limits);
        }
        self.check_source_for_write().ok()?;
        if items
            .first()?
            .kind
            .as_deref()
            .is_some_and(|kind| kind.eq_ignore_ascii_case("run"))
        {
            let BatchOp::Add { parent, .. } = BatchOp::try_from(items.first()?).ok()? else {
                return None;
            };
            // A text predicate could stop matching after the first insertion.
            let (_, _, _, Some(super::TextStep::Paragraph(_))) = direct_path(parent.path())? else {
                return None;
            };
            return self.append_runs(items, limits);
        }
        let source = self.editable_owner().ok()?;
        // Custom names and filling a new, empty body use the eager editor.
        let paired = items
            .get(1)
            .is_some_and(|op| op.command.command() == Some(crate::batch::Command::Set));
        let mut ops = items.iter().map(BatchOp::try_from).peekable();
        let promoted;
        let owner = if paired
            || matches!(ops.peek()?.as_ref().ok()?, BatchOp::Add{node,..} if node.props().iter().any(|(key,_)| key.as_str().eq_ignore_ascii_case("name")))
        {
            promoted = super::Editable::Eager(
                crate::format::pptx::smartart::eager(&source, self.0.ooxml_limits).ok()?,
            );
            &promoted
        } else {
            &source
        };
        let mut edit =
            new_native_edit_with_snapshot_budget(self, owner, limits.max_snapshot_bytes()).ok()?;
        let mut paths = Vec::new();
        let mut operations = 0;
        let mut charge = 0usize;
        // Admit one slide at a time. On a malformed add, commit the
        // already admitted prefix before dispatching the bad item alone.
        let mut refused = false;
        while let Some(Ok(first)) = ops.peek() {
            let pos = Position::new(slide(first)?);
            let mut additions = Vec::new();
            let mut ordinals = Vec::new();
            let mut texts: Vec<(usize, String)> = Vec::new();
            while let Some(Ok(op)) =
                ops.next_if(|next| next.as_ref().is_ok_and(|op| slide(op) == Some(pos.get())))
            {
                match op {
                    BatchOp::Add { node, .. } => {
                        let Ok(add) = Addition::parse(&node, limits) else {
                            refused = true;
                            break;
                        };
                        if (add.name.is_some() && matches!(edit, NativeEdit::Source(_)))
                            || add
                                .click
                                .for_add(self.slides_in_catalog().ok()?)
                                .ok()?
                                .is_some()
                        {
                            return None;
                        }
                        charge = charge
                            .checked_add(add.name.as_ref().map_or(0, String::len))?
                            .checked_add(add.format.charge())?
                            .checked_add(add.text.as_ref().map_or(0, String::len))?;
                        if paired {
                            let BatchOp::Set { target, props } = ops.next()?.ok()? else {
                                return None;
                            };
                            let (slide, DirectKind::Shape, ordinal, None) =
                                direct_path(target.path()?.path())?
                            else {
                                return None;
                            };
                            if slide != pos.get()
                                || add.text.is_some()
                                || texts
                                    .last()
                                    .is_some_and(|(last, _)| last.checked_add(1) != Some(ordinal))
                            {
                                refused = true;
                                break;
                            }
                            super::super::Request::admit(super::Kind::Shape, &props, limits)
                                .ok()?;
                            let values = super::admit_shape_props(&props, limits).ok()?;
                            charge = charge.checked_add(values.charge())?;
                            texts.push((ordinal, values.text?));
                        }
                        if charge > limits.max_staged_bytes() {
                            return None;
                        }
                        additions.push(add);
                    },
                    BatchOp::Remove { target } => {
                        let (_, DirectKind::Shape, ordinal, None) =
                            direct_path(target.path()?.path())?
                        else {
                            return None;
                        };
                        ordinals.push(ordinal);
                    },
                    _ => return None,
                }
            }
            if additions.is_empty() && ordinals.is_empty() {
                break;
            }
            let mut shapes = Vec::new();
            for a in &mut additions {
                operations += usize::from(a.name.is_some());
                shapes.push(ShapeAddition {
                    name: a.name.as_deref(),
                    preset: a.format.take_geometry(),
                    text: a.text.as_deref().unwrap_or(""),
                    bounds: a.bounds,
                });
            }
            let batch = if shapes.is_empty() {
                ShapeBatch::Remove(&ordinals)
            } else {
                ShapeBatch::Append(&shapes)
            };
            let (scene, first) = match &mut edit {
                NativeEdit::Source(e) => match e.edit_direct_shapes(pos, batch) {
                    Ok(indices) => indices,
                    Err(error) => {
                        if !paths.is_empty() && super::super::capacity::slide_limit(&error.into()) {
                            break;
                        }
                        return None;
                    },
                },
                NativeEdit::Eager(e) => e.edit_direct_shapes(pos, batch).ok()?,
            };
            drop(shapes);
            paths.extend(ordinals.iter().map(|_| None));
            let mut formats = Vec::new();
            for (i, a) in additions.iter().enumerate() {
                let path = Path::from_steps([
                    Step::new("slide").with(Predicate::Index(pos)),
                    Step::new("shape").with(Predicate::Index(Position::new(first + i))),
                ]);
                paths.push(Some(Box::new(path)));
                if paired {
                    paths.push(None);
                }
                if !a.format.is_empty() {
                    formats.push(TextAssignment::new(
                        TextTarget::Shape {
                            shape: Position::new(scene + i),
                        },
                        a.format.properties(),
                    ));
                }
            }
            if !formats.is_empty() {
                operations += formats.len();
                let chunks: Vec<_> = formats
                    .chunks(litchi_pptx::opened::MAX_SHAPE_PROPERTIES_REPLACEMENTS)
                    .collect();
                match &mut edit {
                    NativeEdit::Source(e) => e.set_text_property_chunks(pos, &chunks),
                    NativeEdit::Eager(e) => e.set_text_property_chunks(pos.get(), &chunks),
                }
                .ok()?;
            }
            if !texts.is_empty() {
                drop(formats);
                drop(additions);
                // Only the newly appended shapes are independent. The slide
                // ordinal excludes other drawings, the native index includes them.
                let NativeEdit::Eager(edit) = &mut edit else {
                    return None;
                };
                let mut replacements = Vec::with_capacity(texts.len());
                for (i, (ordinal, text)) in texts.iter().enumerate() {
                    if *ordinal != first + i || text.is_empty() {
                        return None;
                    }
                    replacements.push(litchi_pptx::opened::ShapeTextReplacement::at(
                        scene + i,
                        text,
                    ));
                }
                let chunks: Vec<_> = replacements
                    .chunks(litchi_pptx::opened::MAX_SHAPE_TEXT_REPLACEMENTS)
                    .collect();
                if edit.set_shape_text_chunks(pos, &chunks).ok()? != texts.len() {
                    return None;
                }
            }
            if refused {
                break;
            }
        }
        if paths.is_empty() {
            return None;
        }
        let (_, commit) = commit_native(self, source, edit, operations + paths.len()).ok()?;
        self.check_source_for_write().ok()?;
        Some((commit, paths))
    }
}
