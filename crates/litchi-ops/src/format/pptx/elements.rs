//! The children a query walk lists beyond each node's main axis:
//! the presentation theme, a table's grid columns, a shape's or run's
//! hyperlink, a slide's media pictures and equations.
//!
//! The node view never lists these (`Children` with `Listing::View`), so a
//! view of an existing deck keeps its shape; paths and queries reach them.

use std::sync::Arc;

use super::Pptx;
use super::node::{Item, TreeContainer};
use super::spec::Kind;
use crate::Result;
use crate::path::navigate::KindSet;

/// The extra children of `parent` whose kinds are in `kinds`, in document
/// order after the main axis.
pub(super) fn walk_children(
    file: &Pptx,
    parent: &Item,
    kinds: KindSet<Kind>,
    equations: &mut Option<Arc<super::equations::ByShape>>,
) -> Result<Vec<Item>> {
    let mut out = Vec::new();
    // A walk that wants every kind (`*`) lists the main axes only, as it
    // did before these elements were readable.
    if Kind::ALL.iter().all(|kind| kinds.contains(*kind)) {
        return Ok(out);
    }
    if matches!(parent, Item::Presentation) && kinds.contains(Kind::Section) {
        out.extend(file.section_items()?);
    }
    if kinds.contains(Kind::Animation)
        && let Item::Slide(slide) = parent
    {
        out.extend(animation_items(file, slide.position, None)?);
    }
    if let Item::Presentation = parent
        && kinds.contains(Kind::Theme)
        && let Some(theme) = file.presentation_theme()?
    {
        out.push(Item::Theme(super::theme::ThemeItem {
            theme: Arc::clone(theme),
        }));
    }
    // `media` names both kinds; a walk that wants it lists each picture once.
    let media: &[Kind] = if kinds.contains(Kind::Media) {
        &[Kind::Media]
    } else {
        &[Kind::Video, Kind::Audio]
    };
    for &kind in media {
        if !kinds.contains(kind) {
            continue;
        }
        let container = match parent {
            Item::Slide(slide) => Some((
                TreeContainer::Slide(slide.position),
                slide.scene(file)?.roots(),
            )),
            Item::Tree(tree) if tree.kind == Kind::Group => {
                Some((tree.container, tree.handle.children()))
            },
            _ => None,
        };
        if let Some((container, handles)) = container {
            out.extend(super::media::items(container, handles, kind)?);
        }
    }
    if let Item::Tree(tree) = parent {
        if tree.kind == Kind::Table && kinds.contains(Kind::Col) {
            out.extend(super::columns::children(tree)?);
        }
        if tree.kind == Kind::Shape && kinds.contains(Kind::Hyperlink) {
            out.extend(super::links::children(file, parent)?);
        }
        if kinds.contains(Kind::Equation)
            && let Some(slide) = tree.container.slide()
            && matches!(tree.kind, Kind::Group | Kind::Shape)
        {
            if let Some(Ok(Some(super::node::FramePart::Equations(index)))) = tree.frame.get() {
                if tree.kind == Kind::Group {
                    *equations = Some(index.clone());
                } else {
                    index.append(slide, tree, &mut out);
                }
            } else if tree.kind == Kind::Shape {
                // The query scope can be a shape reached by a direct path.
                out.extend(super::equations::items(file, slide, Some(tree))?);
            }
        }
    }
    if let Item::Run(_) = parent
        && kinds.contains(Kind::Hyperlink)
    {
        out.extend(super::links::children(file, parent)?);
    }
    // Equations outside a shape (OLE equation objects, and Office Math
    // outside shapes, which PowerPoint does not write) are listed under
    // their slide.
    if let Item::Slide(slide) = parent
        && kinds.contains(Kind::Equation)
    {
        *equations = Some(Arc::new(super::equations::ByShape::read(
            file,
            slide.position,
            &mut out,
        )?));
    }
    Ok(out)
}

pub(super) fn animation_items(
    file: &Pptx,
    slide: u32,
    tree: Option<&super::node::TreeItem>,
) -> Result<Vec<Item>> {
    let effects = file.animation_effects(slide as usize)?;
    let mut out = Vec::new();
    for (effect, value) in effects.iter().enumerate() {
        if tree.is_some_and(|t| t.handle.view().id() != Some(value.timing.shape_id)) {
            continue;
        }
        out.push(Item::Animation(Box::new(super::node::AnimationItem {
            slide,
            shape: tree.cloned(),
            index: out.len() as u32,
            effects: effects.clone(),
            effect,
        })));
    }
    Ok(out)
}
