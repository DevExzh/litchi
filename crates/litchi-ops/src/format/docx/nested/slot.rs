//! A visible position can belong to a custom XML wrapper. Resolve the
//! physical owner together with the anchor so an ordinal is never reused
//! under a different parent.

use super::{
    Docx, ElementAnchor, ElementPath, ElementStep, Kind, Node, Placement, Position, Result,
    container_of, container_path, element_path, parent_node, path_with, raw_position, refusal,
    resolve_path,
};
use litchi_docx::BlockKind;

pub(super) struct Slot {
    pub owner: ElementPath,
    pub anchor: ElementAnchor,
    pub paragraph: Option<Position>,
}

impl Slot {
    // Tables, equations and objects need an anchor directly in their owner.
    pub(super) fn direct(self, container: &ElementPath) -> Result<ElementAnchor> {
        if self.owner != *container {
            return Err(refusal(
                "the placement is inside custom XML. Choose an unwrapped sibling or append to the parent",
            ));
        }
        Ok(self.anchor)
    }
}

pub(super) fn resolve(
    docx: &Docx,
    parent: &Node<'_>,
    container: &ElementPath,
    placement: Option<&Placement<'_>>,
    moving: Option<&Node<'_>>,
) -> Result<Slot> {
    let direct = |anchor| Slot {
        owner: container.clone(),
        anchor,
        paragraph: None,
    };
    let at = match placement {
        None | Some(Placement::End) => return Ok(direct(ElementAnchor::End)),
        Some(Placement::Start) => return Ok(direct(ElementAnchor::Start)),
        Some(Placement::Position(at)) => *at,
        Some(Placement::Into(path, index)) => {
            if container_path(&resolve_path(docx, path)?)? != *container {
                return Err(refusal("the placement parent must match the add parent"));
            }
            let Some(at) = index else {
                return Ok(direct(ElementAnchor::End));
            };
            *at
        },
        Some(Placement::Before(path) | Placement::After(path)) => {
            let sibling = resolve_path(docx, path)?;
            let (owner, step) = element_path(&sibling)?
                .split_last()
                .ok_or_else(|| refusal("the placement target is the body"))?;
            let after = matches!(placement, Some(Placement::After(_)));
            let anchor = if after {
                ElementAnchor::After(step)
            } else {
                ElementAnchor::Before(step)
            };
            if owner == *container {
                return Ok(direct(anchor));
            }
            if path_with(&parent_node(docx, &sibling)?, None) != path_with(parent, None) {
                return Err(refusal(
                    "a placement target must be a child of the same container",
                ));
            }
            let block = sibling
                .block()?
                .filter(|block| block.is_wrapped())
                .ok_or_else(|| refusal("select a wrapped paragraph, table or content control"))?;
            let blocks =
                container_of(parent)?.ok_or_else(|| refusal("the DOCX parent holds no blocks"))?;
            let count = blocks
                .iter()
                .take(block.position().get() + usize::from(after))
                .filter(|b| b.kind() == BlockKind::Paragraph)
                .count();
            return Ok(Slot {
                owner,
                anchor,
                paragraph: Some(Position::new(count)),
            });
        },
    };
    let blocks = container_of(parent)?.ok_or_else(|| refusal("the DOCX parent holds no blocks"))?;
    let skip = match moving {
        Some(node) => Some(
            node.block()?
                .ok_or_else(|| refusal("select a block to move"))?
                .position(),
        ),
        None => None,
    };
    let mut index = 0;
    let mut paragraphs = 0;
    for block in blocks.iter() {
        if Some(block.position()) == skip
            || !matches!(
                Kind::of_block(block.kind()),
                Some(Kind::Paragraph | Kind::Table | Kind::Sdt | Kind::Equation)
            )
        {
            continue;
        }
        if index == at.get() {
            let (owner, position, paragraph) = if block.is_wrapped() {
                let mut path = container.steps().to_vec();
                let position = super::super::element::wrapped_position(docx, &block, &mut path)?;
                (
                    ElementPath::new(path),
                    position,
                    Some(Position::new(paragraphs)),
                )
            } else {
                (container.clone(), raw_position(docx, &block)?, None)
            };
            let anchor = ElementAnchor::Before(match block.kind() {
                BlockKind::Paragraph | BlockKind::Equation => ElementStep::Paragraph(position),
                BlockKind::Table => ElementStep::Table(position),
                BlockKind::ContentControl => ElementStep::ContentControl(position),
                _ => return Err(refusal("the DOCX block is not an anchor")),
            });
            return Ok(Slot {
                owner,
                anchor,
                paragraph,
            });
        }
        index += 1;
        paragraphs += usize::from(block.kind() == BlockKind::Paragraph);
    }
    if index == at.get() {
        return Ok(direct(ElementAnchor::End));
    }
    Err(crate::Error::new(
        crate::Code::OutOfRange,
        if moving.is_some() {
            "the DOCX move destination is outside its container"
        } else {
            "the DOCX insertion position is outside its container"
        },
    )
    .with_format(litchi_core::FileFormat::Docx))
}

/// Resolve the named run itself. A wrapper, field or range marker may
/// occupy the space between this run and the next direct one.
pub(in crate::format::docx) fn inline_anchor(
    doc: &Docx,
    parent: &Node<'_>,
    placement: Option<&Placement<'_>>,
) -> Result<(litchi_docx::document::RunAnchor, usize)> {
    use litchi_docx::{document::RunAnchor, paragraph::RunLocation};
    let super::Value::Paragraph { paragraph, .. } = &parent.value else {
        return Err(refusal("select a paragraph for an inline insertion"));
    };
    if let Some(Placement::Before(path) | Placement::After(path)) = placement {
        let index = super::sibling_ordinal(doc, parent, Kind::Run, path)?;
        if let Some(RunLocation::Direct(run)) = paragraph.run_location(Position::new(index))? {
            return Ok(if matches!(placement, Some(Placement::After(_))) {
                let at = RunAnchor::After(run);
                (at, paragraph.run_anchor_ordinal(at)?.get())
            } else {
                (RunAnchor::Before(run), index)
            });
        }
    }
    let locations = super::run_locations(doc, paragraph)?;
    let index = super::sibling_position(doc, parent, Kind::Run, locations.len(), placement)?
        .unwrap_or(locations.len());
    let anchor = match locations.get(index).map(Vec::as_slice) {
        None => RunAnchor::End,
        Some([ElementStep::Run(run)]) => RunAnchor::Before(*run),
        _ => {
            return Err(refusal(
                "choose a direct run of the paragraph for this insertion",
            ));
        },
    };
    Ok((anchor, index))
}
