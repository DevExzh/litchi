//! Resolve a drawing owner once and use it for relationships, native edits and paths.
use super::Pptx;
use super::node::{Item, TreeContainer};
use super::stacking::{numbered, push};
use super::structure::error;
use crate::{Code, Result};
use litchi_core::{Position, selector::Path};
use litchi_pptx::shape::owned::Scene;

impl TreeContainer {
    pub(super) fn drawing_parent(item: &Item) -> Result<Self> {
        match item {
            Item::Slide(s) => Ok(Self::Slide(s.position)),
            Item::Master(m) => Ok(Self::Master(m.position)),
            Item::Layout(l) => Ok(Self::Layout {
                master: l.master,
                position: l.position,
            }),
            _ => Err(error(
                Code::UnsupportedType,
                "drawings require a slide, group, master or layout parent",
            )),
        }
    }

    pub(super) fn scene(self, file: &Pptx) -> Result<Scene> {
        match self {
            Self::Slide(s) => file.slide_scene(s as usize)?,
            Self::Master(m) => file.master_scene(m as usize)?,
            Self::Layout { master, position } => {
                file.layout_scene(master as usize, position as usize)?
            },
            Self::Notes(_) => None,
        }
        .ok_or_else(|| error(Code::PathNotFound, "the drawing parent is missing"))
    }

    pub(super) fn select(self, edit: &mut litchi_pptx::opened::Edit) -> Result<usize> {
        let (master, layout) = match self {
            Self::Slide(s) => return Ok(s as usize),
            Self::Master(m) => (m, None),
            Self::Layout { master, position } => (master, Some(Position::new(position as usize))),
            Self::Notes(_) => {
                return Err(error(
                    Code::UnsupportedType,
                    "drawings cannot be added to speaker notes",
                ));
            },
        };
        Ok(edit.master_drawings(Position::new(master as usize), layout)?)
    }

    pub(super) fn path(self) -> Result<Path<'static>> {
        let path = match self {
            Self::Slide(s) => Path::from_steps([numbered("slide", s as usize)]),
            Self::Master(m) => Path::from_steps([numbered("slidemaster", m as usize)]),
            Self::Layout { master, position } => Path::from_steps([
                numbered("slidemaster", master as usize),
                numbered("slidelayout", position as usize),
            ]),
            Self::Notes(_) => {
                return Err(error(Code::UnsupportedType, "expected a drawing parent"));
            },
        };
        Ok(path)
    }

    pub(super) fn drawing(self, kind: &'static str, n: Position) -> Result<Path<'static>> {
        let mut path = self.path()?;
        push(&mut path, numbered(kind, n.get()))?;
        Ok(path)
    }
}

impl super::Node<'_> {
    /// Replay creates the destination's masters and layouts. Look only for
    /// added drawings and customized placeholder trees without parsing scenes.
    pub(crate) fn has_design_drawings(&self) -> bool {
        use litchi_opc::constants::content_type::{PML_SLIDE_LAYOUT, PML_SLIDE_MASTER};
        let design = |ty: &str| matches!(ty, PML_SLIDE_MASTER | PML_SLIDE_LAYOUT);
        fn extra(xml: &[u8]) -> bool {
            use litchi_pptx::presentation_properties::metadata::template;
            use memchr::memmem::{find, find_iter, rfind};
            // Compare only the drawing tree. Renaming a layout or changing
            // its background does not change any placeholder.
            fn tree(xml: &[u8]) -> Option<&[u8]> {
                let start = find(xml, b"<p:spTree")?;
                xml.get(start..rfind(xml, b"</p:spTree>")?)
            }
            static TREES: std::sync::LazyLock<Vec<&[u8]>> = std::sync::LazyLock::new(|| {
                template::all_slide_layouts()
                    .into_iter()
                    .chain([template::default_slide_master_xml()])
                    .filter_map(|part| tree(part.as_bytes()))
                    .collect()
            });
            if tree(xml).is_some_and(|shapes| TREES.contains(&shapes)) {
                return false;
            }
            if [
                b"nvPicPr".as_slice(),
                b"nvCxnSpPr",
                b"nvGraphicFramePr",
                b"grpSp>",
            ]
            .iter()
            .any(|tag| find(xml, tag).is_some())
            {
                return true;
            }
            // The enclosing tree can have a different ID, whitespace or
            // other metadata without changing a single placeholder frame.
            // Compare the text bodies themselves on that slower path.
            static BODIES: std::sync::LazyLock<Vec<&[u8]>> = std::sync::LazyLock::new(|| {
                TREES
                    .iter()
                    .flat_map(|tree| {
                        find_iter(tree, b"<p:txBody").filter_map(|at| body(&tree[at..]))
                    })
                    .collect()
            });
            fn body(xml: &[u8]) -> Option<&[u8]> {
                let end = b"</p:txBody>";
                xml.get(..find(xml, end)? + end.len())
            }
            let mut tags = find_iter(xml, b"nvSpPr").peekable();
            while let Some(start) = tags.next() {
                let Some(end) = tags.next() else {
                    return true;
                };
                let nv = &xml[start..end];
                if find(nv, b":ph").is_none() && find(nv, b"<ph").is_none() {
                    return true;
                }
                let shape = &xml[end..tags.peek().copied().unwrap_or(xml.len())];
                if find(shape, b"bodyPr").is_some() {
                    let frame = find(shape, b"<p:txBody").and_then(|at| body(&shape[at..]));
                    if !frame.is_some_and(|frame| BODIES.contains(&frame)) {
                        return true;
                    }
                }
            }
            false
        }
        match &self.file().0.owner {
            super::PptxOwner::Eager(pkg) => pkg.opc().is_ok_and(|pkg| {
                pkg.iter_parts().any(|p| {
                    design(p.content_type())
                        && pkg.get_part(p.partname()).is_ok_and(|p| extra(p.blob()))
                })
            }),
            super::PptxOwner::Source(p) => p.source_backed_package().iter_parts().any(|p| {
                design(p.content_type()) && p.data().is_ok_and(|data| extra(data.as_bytes()))
            }),
        }
    }
}
