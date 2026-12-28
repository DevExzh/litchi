//! Ambiguous layout links cannot select an arbitrary missing target.
use super::*;

#[test]
fn duplicate_layout_links_report_the_same_refusal() {
    let mut previous = None;
    for _ in 0..32 {
        let mut slide = BlobPart::new(
            PackURI::new("/ppt/slides/slide1.xml").unwrap(),
            ct::PML_SLIDE.into(),
            Vec::new(),
        );
        for id in ["a", "z"] {
            slide.rels_mut().add_relationship(
                rt::SLIDE_LAYOUT.into(),
                format!("../slideLayouts/{id}.xml"),
                id.into(),
                false,
            );
        }
        let message = selected_layout(&OpcPackage::new(), &slide)
            .unwrap_err()
            .to_string();
        if let Some(old) = previous.replace(message.clone()) {
            assert_eq!(old, message);
        }
    }
}

#[test]
fn conflicting_inheritance_edges_have_one_refusal() {
    for _ in 0..24 {
        let mut package = OpcPackage::new();
        let name = PackURI::new("/ppt/slideLayouts/slideLayout1.xml").unwrap();
        let mut layout = BlobPart::new(
            name.clone(),
            ct::PML_SLIDE_LAYOUT.into(),
            b"<layout/>".to_vec(),
        );
        layout.rels_mut().add_relationship(
            "urn:other".into(),
            "../other.xml".into(),
            "z".into(),
            false,
        );
        layout.rels_mut().add_relationship(
            rt::SLIDE_MASTER.into(),
            "https://example.invalid/".into(),
            "a".into(),
            true,
        );
        package.add_part(Box::new(layout));
        let error = prove_inherited_part(
            &package,
            &name,
            &package,
            &name,
            "layout",
            InheritanceSurface::Layout,
            &mut HashSet::new(),
            &mut 0,
            10,
        )
        .unwrap_err();
        assert_eq!(
            error.to_string(),
            Error::slide_copy_refused(SlideCopyRefusal::AmbiguousTopology).to_string()
        );
    }
}
