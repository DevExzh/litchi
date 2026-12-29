//! A flattened block has two parents. The visible one owns the path while
//! the innermost XML wrapper owns the physical insertion slot.

use super::{
    Docx, ElementAnchor, ElementPath, ElementStep, Kind, Node, Placement, Position, Result,
    block_anchor, container_of, container_path, parent_node, path_with, raw_step, refusal,
    resolve_path,
};
use litchi_docx::{BlockKind, IndexedBlock};

pub(super) fn paragraph(
    docx: &Docx,
    parent: &Node<'_>,
    placement: Option<&Placement<'_>>,
) -> Result<(ElementPath, ElementAnchor, Option<Position>)> {
    let container = container_path(parent)?;
    let ordinary = block_anchor(docx, parent, &container, placement, None);
    let error = match ordinary {
        Ok(anchor) => return Ok((container, anchor, None)),
        Err(e) if e.code() == crate::Code::UnsupportedCapability => e,
        Err(e) => return Err(e),
    };
    let blocks = container_of(parent)?.ok_or_else(|| refusal("select a block container"))?;
    let (block, after) = match placement {
        Some(Placement::Before(at) | Placement::After(at)) => {
            let sibling = resolve_path(docx, at)?;
            if path_with(&parent_node(docx, &sibling)?, None) != path_with(parent, None) {
                return Err(error);
            }
            (
                sibling.block()?,
                matches!(placement, Some(Placement::After(_))),
            )
        },
        Some(Placement::Start) => (blocks.iter().find(addressable), false),
        Some(Placement::Position(at)) => (blocks.iter().filter(addressable).nth(at.get()), false),
        Some(Placement::Into(owner, Some(at)))
            if container_path(&resolve_path(docx, owner)?)? == container =>
        {
            (blocks.iter().filter(addressable).nth(at.get()), false)
        },
        _ => return Err(error),
    };
    let block = block.filter(IndexedBlock::is_wrapped).ok_or(error)?;
    let ordinal = blocks
        .iter()
        .take(block.position().get() + usize::from(after))
        .filter(|b| b.kind() == BlockKind::Paragraph)
        .count();
    let (owner, step) = physical(docx, container, &block)?;
    let anchor = if after {
        ElementAnchor::After(step)
    } else {
        ElementAnchor::Before(step)
    };
    Ok((owner, anchor, Some(Position::new(ordinal))))
}

fn physical(
    docx: &Docx,
    owner: ElementPath,
    block: &IndexedBlock,
) -> Result<(ElementPath, ElementStep)> {
    if !block.is_wrapped() {
        return Ok((owner, raw_step(docx, block)?));
    }
    let mut path = owner.steps().to_vec();
    let position = super::super::element::wrapped_position(docx, block, &mut path)?;
    let step = match block.kind() {
        BlockKind::Paragraph | BlockKind::Equation => ElementStep::Paragraph(position),
        BlockKind::Table => ElementStep::Table(position),
        BlockKind::ContentControl => ElementStep::ContentControl(position),
        _ => return Err(refusal("select a paragraph, table or content control")),
    };
    Ok((ElementPath::new(path), step))
}

pub(super) fn moved(
    docx: &Docx,
    parent: &Node<'_>,
    node: &Node<'_>,
    at: Position,
) -> Result<(ElementPath, ElementAnchor)> {
    let blocks = container_of(parent)?.ok_or_else(|| refusal("select a block container"))?;
    let container = container_path(parent)?;
    let source = node
        .block()?
        .ok_or_else(|| refusal("select a paragraph to move"))?;
    let mut remaining = blocks
        .iter()
        .filter(addressable)
        .filter(|block| block.position() != source.position());
    for _ in 0..at.get() {
        remaining.next().ok_or_else(|| {
            crate::Error::new(
                crate::Code::OutOfRange,
                "the DOCX move destination is outside its container",
            )
            .with_format(litchi_core::FileFormat::Docx)
        })?;
    }
    let Some(block) = remaining.next() else {
        return Ok((container, ElementAnchor::End));
    };
    let (owner, step) = physical(docx, container, &block)?;
    Ok((owner, ElementAnchor::Before(step)))
}

pub(super) fn addressable(block: &IndexedBlock) -> bool {
    matches!(
        Kind::of_block(block.kind()),
        Some(Kind::Paragraph | Kind::Table | Kind::Sdt | Kind::Equation)
    )
}
