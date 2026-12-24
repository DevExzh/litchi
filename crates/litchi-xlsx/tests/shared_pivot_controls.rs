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
