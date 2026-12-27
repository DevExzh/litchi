//! Placement of slides and drawing objects.
use super::{
    Change, Code, Error, FileFormat, Item, Nav, Odp, PathArg, Placement, Position, Result, Scope,
    SemanticLimits, WriteCommit, commit_changes, out_of_range, unsupported_target,
};

/// Move a slide, or a top-level object within its slide's z-order.
pub(crate) fn move_to_with_limits<'p, 'q>(
    file: &Odp,
    path: PathArg<'p>,
    placement: Placement<'q>,
    limits: &SemanticLimits,
) -> Result<WriteCommit> {
    file.package()?;
    let nav = Nav::new(file);
    let node = crate::path::resolve::get(&nav, &path)?;
    let scene = file.scene()?;
    let change = match node.item() {
        Item::Slide(page) => {
            let count = scene.pages().len();
            let to = destination(file, *page, count, &placement, None)?;
            Change::MovePage { page: *page, to }
        },
        Item::Object(object, _) if object.scope == Scope::Page && object.path.len() == 1 => {
            let objects = scene.pages()[object.page].objects();
            let from = object.path[0];
            let to = destination(file, from, objects.len(), &placement, Some(object.page))?;
            let movement = Change::MoveObject {
                object: object.clone(),
                to,
            };
            // Impress honors explicit z-indices ahead of XML order. Apply the
            // new indices after relocation so both representations agree.
            if from != to && objects.iter().any(|o| o.z_index().is_some()) {
                let mut indices = Vec::new();
                for (i, item) in objects.iter().enumerate() {
                    let slot = if i == from {
                        to
                    } else if (from..=to).contains(&i) {
                        i - 1
                    } else if (to..from).contains(&i) {
                        i + 1
                    } else {
                        i
                    };
                    if item.z_index().and_then(|s| s.parse::<usize>().ok()) != Some(slot) {
                        indices.push(super::connector::stack(object.page, slot, slot as u32));
                    }
                }
                return super::commit_scene(file, &[movement], &indices, limits);
            }
            movement
        },
        _ => {
            return Err(unsupported_target(
                "ODP move supports slides and top-level slide objects",
            ));
        },
    };
    commit_changes(file, &[change], limits)
}

fn destination(
    file: &Odp,
    from: usize,
    count: usize,
    placement: &Placement<'_>,
    page: Option<usize>,
) -> Result<usize> {
    let last = count.saturating_sub(1);
    let anchor = |path: &PathArg<'_>| -> Result<usize> {
        let node = crate::path::resolve::get(&Nav::new(file), path)?;
        match (node.item(), page) {
            (Item::Slide(page), None) => Ok(*page),
            (Item::Object(object, _), Some(page))
                if object.page == page && object.scope == Scope::Page && object.path.len() == 1 =>
            {
                Ok(object.path[0])
            },
            _ => Err(Error::new(
                Code::UnsupportedType,
                "the ODP move anchor is not a sibling of the moved element",
            )
            .with_format(FileFormat::Odp)),
        }
    };
    let to = match placement {
        Placement::Start => 0,
        Placement::End => last,
        Placement::Position(position) => position.get(),
        Placement::Before(path) => {
            let anchor = anchor(path)?;
            if from < anchor { anchor - 1 } else { anchor }
        },
        Placement::After(path) => {
            let anchor = anchor(path)?;
            if from <= anchor { anchor } else { anchor + 1 }
        },
        Placement::Into(_, position) => position.map_or(last, Position::get),
    };
    if to >= count {
        return Err(out_of_range("the ODP move position is outside its parent"));
    }
    Ok(to)
}
