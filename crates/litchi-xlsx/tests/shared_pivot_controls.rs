//! Workbook and worksheet removals can leave an opaque owner of a control part.

use litchi_opc::{OpcPackage, PackURI};
use litchi_xlsx::Package;

#[test]
fn detached_slicer_and_timeline_parts_remain_readable_under_another_owner() {
    let source = std::path::Path::new(env!("CARGO_MANIFEST_DIR"))
        .join("../../test-data/microsoft-office/excel/excel-pivot-controls.xlsx");
    let sheet = PackURI::new("/xl/worksheets/sheet1.xml").unwrap();
    let targets = [
        "/xl/slicerCaches/slicerCache1.xml",
        "/xl/timelines/timeline1.xml",
        "/xl/timelineCaches/timelineCache1.xml",
    ]
    .map(|name| PackURI::new(name).unwrap());
    for alias in [false, true] {
        let mut raw = OpcPackage::open(&source, Default::default()).unwrap();
        for name in &targets {
            let mut target = name.relative_ref("/");
            if alias {
                target.make_ascii_uppercase();
            }
            raw.relate_to(&target, "urn:keep");
        }
        let source = Package::from_opc(raw.clone()).unwrap();
        let mut slicers = source.edit_slicers().unwrap();
        assert!(slicers.remove_view(&sheet, "Region").unwrap());
        assert!(slicers.remove_cache("Slicer_Region").unwrap());
        let next = slicers.commit().unwrap().into_package();
        let mut timelines = next.edit_timelines().unwrap();
        assert!(timelines.remove_view(&sheet, "Date").unwrap());
        assert!(timelines.remove_cache("NativeTimeline_Date").unwrap());
        let saved = timelines
            .commit()
            .unwrap()
            .into_package()
            .to_bytes()
            .unwrap();
        let reopened = Package::from_bytes(&saved).unwrap();
        assert!(
            reopened
                .edit_slicers()
                .unwrap()
                .cache("Slicer_Region")
                .unwrap()
                .is_none()
        );
        let timelines = reopened.edit_timelines().unwrap();
        assert!(timelines.view(&sheet, "Date").unwrap().is_none());
        assert!(timelines.cache("NativeTimeline_Date").unwrap().is_none());
        for name in &targets {
            assert_eq!(
                timelines.opc().get_part(name).unwrap().blob(),
                raw.get_part(name).unwrap().blob()
            );
        }
    }
}

#[test]
fn aliased_slicer_and_timeline_targets_are_removed_and_restored_exactly() {
    let source = std::path::Path::new(env!("CARGO_MANIFEST_DIR"))
        .join("../../test-data/microsoft-office/excel/excel-pivot-controls.xlsx");
    let mut raw = OpcPackage::open(source, Default::default()).unwrap();
    let sheet = PackURI::new("/xl/worksheets/sheet1.xml").unwrap();
    for owner in [
        raw.main_document_part().unwrap().partname().clone(),
        sheet.clone(),
    ] {
        let links = raw.get_part_mut(&owner).unwrap().rels_mut();
        let aliases: Vec<_> = links
            .iter()
            .filter_map(|r| {
                let (dir, file) = r.target_ref().rsplit_once('/')?;
                if !(dir.contains("slicer") || dir.contains("timeline")) {
                    return None;
                }
                let stem = file.strip_suffix(".xml")?;
                Some((
                    r.r_id().to_owned(),
                    format!("{dir}/{}.xml", stem.to_ascii_uppercase()),
                ))
            })
            .collect();
        assert!(!aliases.is_empty());
        for (id, target) in aliases {
            links.retarget(&id, target).unwrap();
        }
    }
    let source = Package::from_bytes(&litchi_opc::PackageWriter::to_bytes(&raw).unwrap()).unwrap();
    let before = source.to_bytes().unwrap();
    let mut slicers = source.edit_slicers().unwrap();
    assert!(slicers.remove_view(&sheet, "Region").unwrap());
    assert!(slicers.remove_cache("Slicer_Region").unwrap());
    assert!(!slicers.remove_cache("Slicer_Region").unwrap());
    let slicers = slicers.commit().unwrap();
    let next = slicers.package();
    let mut timelines = next.edit_timelines().unwrap();
    assert!(timelines.remove_view(&sheet, "Date").unwrap());
    assert!(timelines.remove_cache("NativeTimeline_Date").unwrap());
    let timelines = timelines.commit().unwrap();
    let saved = timelines.package().to_bytes().unwrap();
    let reopened = Package::from_bytes(&saved).unwrap();
    let remaining = reopened.edit_slicers().unwrap();
    assert!(remaining.cache("Slicer_Product").unwrap().is_some());
    for name in [
        "/xl/slicerCaches/slicerCache1.xml",
        "/xl/timelines/timeline1.xml",
        "/xl/timelineCaches/timelineCache1.xml",
    ] {
        let uri = PackURI::new(name).unwrap();
        assert!(remaining.opc().part_metadata(&uri).is_none());
        assert!(!remaining.opc().inbound(&uri).any());
    }
    let restored = timelines
        .package()
        .apply_timelines(&timelines.patch().inverse())
        .unwrap()
        .into_package()
        .apply_slicers(&slicers.patch().inverse())
        .unwrap()
        .into_package();
    assert!(restored.to_bytes().unwrap() == before);
}
