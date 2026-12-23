//! Incoming relationships used to establish exclusive ownership of edited parts.

use super::{OpcPackage, PackURI, Result, internal_links};
use litchi_opc::constants::relationship_type as rt;

// Ownership uses OPC equivalence. Separately, Calc may show an empty
// frame or omit the object when a directory name changes case or the
// relationship includes a literal current-directory component.
fn renderable_link(
    package: &OpcPackage,
    link: &litchi_opc::Relationship,
    target: &PackURI,
) -> bool {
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
    count_owners(package, targets, &[])
}

/// A click can navigate to its own drawing or worksheet without rendering it.
/// Only the worksheet/drawing pair uses this exception. In particular it does
/// not apply to ownership of a chart part or to deletion of unreferenced parts.
pub(crate) fn exclusively_owned_drawing(
    package: &OpcPackage,
    worksheet: &PackURI,
    drawing: &PackURI,
) -> Result<bool> {
    count_owners(
        package,
        [worksheet, drawing],
        &[rt::HYPERLINK, rt::STRICT_HYPERLINK],
    )
}

fn count_owners<const N: usize>(
    package: &OpcPackage,
    targets: [&PackURI; N],
    ignored: &[&str],
) -> Result<bool> {
    let mut seen = [false; N];
    for link in internal_links(package) {
        if ignored.contains(&link.reltype()) {
            continue;
        }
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

#[cfg(test)]
mod tests {
    use super::{OpcPackage, PackURI, exclusively_owned, exclusively_owned_drawing, rt};
    use litchi_opc::BlobPart;

    #[test]
    fn only_drawing_ownership_ignores_navigation() {
        let mut pkg = OpcPackage::new();
        let sheet = PackURI::new("/xl/worksheets/sheet1.xml").unwrap();
        let drawing = PackURI::new("/xl/drawings/drawing1.xml").unwrap();
        for part in [&sheet, &drawing] {
            pkg.add_part(Box::new(BlobPart::new(
                part.clone(),
                "application/xml".into(),
                vec![],
            )));
        }
        pkg.rels_mut()
            .get_or_add(rt::WORKSHEET, "xl/worksheets/sheet1.xml");
        pkg.get_part_mut(&sheet)
            .unwrap()
            .relate_to("../drawings/drawing1.xml", rt::DRAWING);
        assert!(exclusively_owned(&pkg, [&sheet, &drawing]).unwrap());
        for kind in [rt::HYPERLINK, rt::STRICT_HYPERLINK] {
            let part = pkg.get_part_mut(&drawing).unwrap();
            part.relate_to("#Tab!A1", kind);
            part.relate_to("../worksheets/sheet1.xml#A1", kind);
            assert!(exclusively_owned_drawing(&pkg, &sheet, &drawing).unwrap());
            assert!(!exclusively_owned(&pkg, [&sheet]).unwrap());
            assert!(!exclusively_owned(&pkg, [&drawing]).unwrap());
        }
        for kind in [rt::DRAWING, rt::STRICT_DRAWING, "urn:foreign/hyperlink"] {
            let mut shared = pkg.clone();
            shared
                .rels_mut()
                .get_or_add(kind, "xl/drawings/DRAWING1.xml");
            assert!(!exclusively_owned_drawing(&shared, &sheet, &drawing).unwrap());
        }
    }
}
