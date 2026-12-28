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

#[test]
fn replay_a_cross_deck_patch_that_canonicalized_the_destination() -> Result<()> {
    use crate::Package;
    let mut builder = crate::builder::Builder::new()?;
    builder.presentation()?.add_slide()?;
    let source = Package::from_reader(builder.build()?.to_bytes()?.as_slice())?;
    let mut edit = source.edit()?;
    edit.set_slide_name(0, "Destination")?;
    let destination = edit.commit()?.into_package();
    let mut graph = OpcPackage::from_bytes(&destination.to_bytes()?, Default::default())?;
    let owner = graph.main_document_part()?.partname().clone();
    let limits = graph.read_limits();
    let links = graph.source_relationships(&owner, limits)?;
    let xml = std::str::from_utf8(links.bytes())
        .unwrap()
        .replace("</Relationships>", "<!--keep--></Relationships>");
    graph.try_replace_relationships_bytes(&links, Arc::new(xml.into_bytes()), true, limits)?;
    let input = litchi_opc::PackageWriter::to_bytes(&graph)?;
    let destination = Package::from_reader(input.as_slice())?;
    let src = source.opened_presentation()?;
    let dest = destination.opened_presentation()?;
    let legacy = plan_cross_slide_copy_for_slides(
        &src,
        &dest,
        src.slides()[0].clone(),
        dest.slides()[0].clone(),
        1,
        CandidateBuild {
            archive: CandidateArchive::RebuildCanonical,
            media: MediaPolicy::Classify,
        },
    )?;
    let patch = Patch::from_bytes(&legacy.patch().to_bytes()?, Limits::default())?;
    let after = destination.apply_cross_slide_copy(&source, &patch)?;
    let restored = after
        .package()
        .apply_cross_slide_copy(&source, &patch.inverse())?;
    assert!(restored.package().to_bytes()? == input);
    Ok(())
}
