//! Remove behaviours whose text was deleted, pruning empty groups up to
//! the root of their timeline. Unrelated records keep their exact bytes.
use super::{BTreeSet, Result, T, unsafe_range, wire};

pub(super) fn effects(slide: &[u8], removed: &BTreeSet<usize>) -> Result<Vec<u8>> {
    prune(slide, 0, removed, 0)
}

fn prune(record: &[u8], at: usize, removed: &BTreeSet<usize>, depth: usize) -> Result<Vec<u8>> {
    if depth > 128 {
        return Err(unsafe_range());
    }
    let kind = T::from(wire::record_type(record)?);
    if kind == T::VisualShapeAtom {
        return Ok(Vec::new());
    }

    let mut payload = Vec::new();
    let mut offset = at + wire::HEADER_LEN;
    let (mut lost, mut retained) = (false, false);
    for child in wire::children(record)? {
        let child = child?;
        let end = offset + child.len();
        let ty = T::from(wire::record_type(child)?);
        let effect = matches!(
            ty,
            T::VisualShapeAtom
                | T::ExtTimeNode
                | T::TimeSubEffectContainer
                | T::TimeClientVisualElement
                | T::TimeBehaviorContainer
                | T::TimeAnimateBehaviorContainer
                | T::TimeColorBehaviorContainer
                | T::TimeEffectBehaviorContainer
                | T::TimeMotionBehaviorContainer
                | T::TimeRotationBehaviorContainer
                | T::TimeScaleBehaviorContainer
                | T::TimeSetBehaviorContainer
                | T::TimeCommandBehaviorContainer
        );
        let updated;
        let bytes = if removed.range(offset..end).next().is_some() {
            updated = prune(child, offset, removed, depth + 1)?;
            updated.as_slice()
        } else {
            child
        };
        if effect {
            lost |= bytes.is_empty();
            retained |= !bytes.is_empty();
        }
        payload.extend_from_slice(bytes);
        offset = end;
    }
    if lost && !retained && kind != T::BinaryTagData {
        return Ok(Vec::new());
    }
    Ok(wire::rebuild(record, &payload)?)
}
