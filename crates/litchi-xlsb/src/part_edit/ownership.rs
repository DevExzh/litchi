//! Workbook ownership and renderability of linked parts.

use super::{OpcPackage, PackURI, Result};

// Compare resolved OPC targets, never the relative spelling on the wire.
// Include package relationships as well as relationships from other parts.
fn internal_links(package: &OpcPackage) -> impl Iterator<Item = &litchi_opc::Relationship> {
    package
        .rels()
        .iter()
        .chain(package.iter_parts().flat_map(|owner| owner.rels().iter()))
        .filter(|link| !link.is_external())
}

pub(crate) fn is_referenced(package: &OpcPackage, target: &PackURI) -> bool {
    package.inbound(target).any()
}

// Ownership uses OPC equivalence. Separately, Calc may show an empty
// frame or omit the object when a directory name changes case or the
// relationship includes a literal current-directory component.
fn renderable_link(
    package: &OpcPackage,
    link: &litchi_opc::Relationship,
    target: &PackURI,
) -> bool {
    use litchi_opc::constants::relationship_type as rt;
    if !matches!(
        link.reltype(),
        rt::DRAWING
            | rt::STRICT_DRAWING
            | rt::CHART
            | rt::STRICT_CHART
            | rt::COMMENTS
            | rt::STRICT_COMMENTS
    ) {
        return true;
    }
    if link.target_path().split('/').any(|segment| segment == ".") {
        return false;
    }
    let Some(stored) = package.part_metadata(target) else {
        return false;
    };
    // Calc also requires the exact filename of the binary comments stream.
    if matches!(link.reltype(), rt::COMMENTS | rt::STRICT_COMMENTS) {
        return stored.partname().as_str() == target.as_str();
    }
    stored.partname().base_uri() == target.base_uri()
}

/// Existing chart edits operate on the uniquely resolved OPC member. The
/// additional appearance setters also require a link Calc can render.
#[derive(Clone, Copy, PartialEq, Eq)]
pub(crate) enum LinkPolicy {
    Exclusive,
    Renderable,
}

/// Count incoming links from every owner, even for unloaded worksheets.
pub(crate) fn exclusively_owned<const N: usize>(
    package: &OpcPackage,
    targets: [&PackURI; N],
    policy: LinkPolicy,
) -> Result<bool> {
    let mut seen = [false; N];
    for link in internal_links(package) {
        let target = link.target_partname()?;
        for (index, expected) in targets.iter().enumerate() {
            if target.is_equivalent_to(expected)
                && (std::mem::replace(&mut seen[index], true)
                    || (policy == LinkPolicy::Renderable
                        && !renderable_link(package, link, &target)))
            {
                return Ok(false);
            }
        }
    }
    Ok(seen.into_iter().all(|found| found))
}
