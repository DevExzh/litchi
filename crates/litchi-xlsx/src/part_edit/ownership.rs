//! Incoming relationships used to establish exclusive ownership of edited parts.

use super::{OpcPackage, PackURI, Result, internal_links};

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
    stored.partname().base_uri() == target.base_uri()
}

/// An in-place edit requires one renderable link per part. Count incoming
/// links from every owner, including worksheets that have not been loaded.
pub(crate) fn exclusively_owned<const N: usize>(
    package: &OpcPackage,
    targets: [&PackURI; N],
) -> Result<bool> {
    let mut seen = [false; N];
    for link in internal_links(package) {
        let target = link.target_partname()?;
        for (index, expected) in targets.iter().enumerate() {
            if target.is_equivalent_to(expected)
                && (std::mem::replace(&mut seen[index], true)
                    || !renderable_link(package, link, &target))
            {
                return Ok(false);
            }
        }
    }
    Ok(seen.into_iter().all(|found| found))
}
