use litchi_opc::{OpcPackage, PackURI, constants::relationship_type as rt};
use litchi_pptx::Package;

#[test]
fn duplicate_layout_precedes_invalid_jump() {
    let source = include_bytes!("../../../test-data/ooxml/pptx/shape-soft-edges.pptx");
    let slide = PackURI::new("/ppt/slides/slide1.xml").unwrap();
    for _ in 0..32 {
        let mut opc = OpcPackage::from_bytes(source, Default::default()).unwrap();
        let rels = opc.get_part_mut(&slide).unwrap().rels_mut();
        rels.add_relationship(
            rt::SLIDE_LAYOUT.into(),
            "../slideLayouts/slideLayout1.xml".into(),
            "layout".into(),
            false,
        );
        rels.add_relationship(
            rt::SLIDE.into(),
            "slide1.xml#bad".into(),
            "jump".into(),
            false,
        );
        let doc = Package::from_opc_package(opc).unwrap();
        let snapshot = doc.opened_presentation().unwrap();
        let error = snapshot.plan_slide_removal(0).unwrap_err();
        assert!(
            error.to_string().contains("unsupported relationship"),
            "{error}"
        );
    }
}
