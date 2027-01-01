//! A dumped slide names its parent before the boxes that belong to it.
//! Buffer that prefix in both replay modes, stopping at the first command
//! that would need a different view of the new pages.
use super::super::{Kind, NewPage, admit, new_text_box};
use super::{Append, Change, Run, SemanticLimits};
use crate::path::{Path, PathArg, Predicate, Step};
use litchi_core::Position;

/// The shape subset whose creation does not depend on sibling drawings
/// or allocate a fill resource. The dump budget and replay use the same keys.
#[inline(never)]
pub(crate) fn slide_box(props: &crate::Props<'_>) -> bool {
    props.iter().all(|(key, v)| {
        matches!(
            key.as_str(),
            "x" | "y" | "width" | "height" | "text" | "name"
        ) || matches!(key.as_str(), "fill" | "line") && v.as_text() == Some("none")
    })
}

impl Run {
    #[inline(never)]
    pub(super) fn append_slide(
        &mut self,
        parent: &PathArg<'_>,
        node: &crate::NewNode<'_>,
        limits: &SemanticLimits,
        index: usize,
    ) -> Option<Path<'static>> {
        if node.copy_source().is_some() {
            return None;
        }
        let page_step = |page| Step::new("slide").with(Predicate::Index(Position::new(page)));
        let steps = parent.path().steps();
        let props = node.props();
        if node.kind_name() == "slide" {
            if !steps.is_empty()
                || props.len() != 1
                || props.get(crate::Key::wire("name")).is_none()
            {
                return None;
            }
            let name = admit(&self.base, None, Kind::Slide, props, limits)
                .ok()?
                .name?;
            let pages = self.base.scene().ok()?.pages();
            let page = match self.append {
                None => {
                    pages.last()?.master_page()?;
                    pages.len()
                },
                Some((last, Append::Slides(_))) => last + 1,
                _ => return None,
            };
            if pages.iter().any(|p| p.name() == Some(&name))
                || !self.index.names.insert(name.clone())
            {
                return None;
            }
            self.first_index.get_or_insert(index);
            self.changes.push(Change::InsertSlide {
                index: pages.len(),
                page: NewPage {
                    name: Some(name),
                    ..Default::default()
                },
                // An open page can receive several boxes at one insertion point.
                content: Default::default(),
            });
            self.append = Some((page, Append::Slides(0)));
            return Some(Path::from_steps([page_step(page)]));
        }
        let (page, Append::Slides(ordinal)) = self.append? else {
            return None;
        };
        let [slide] = steps else { return None };
        if node.kind_name() != "shape"
            || slide.name() != "slide"
            || slide.predicates() != [Predicate::Index(Position::new(page))]
            || !slide_box(props)
        {
            return None;
        }
        let v = admit(&self.base, None, Kind::Shape, props, limits).ok()?;
        if v.area.is_some() {
            return None;
        }
        let text_box = new_text_box(v.geometry, v.name, v.text.unwrap_or_default()).ok()?;
        let staged = self.staged.checked_add(text_box.text.len())?;
        if staged > limits.max_staged_bytes() {
            return None;
        }
        self.staged = staged;
        self.changes.push(Change::InsertStyledTextBox {
            page,
            text_box: Box::new(text_box),
            properties: v.graphic,
            format: v.format,
            z_index: None,
            transform: None,
        });
        self.append = Some((page, Append::Slides(ordinal + 1)));
        Some(Path::from_steps([
            page_step(page),
            Step::new("shape").with(Predicate::Index(Position::new(ordinal))),
        ]))
    }
}
