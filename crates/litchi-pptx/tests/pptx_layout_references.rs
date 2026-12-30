use litchi_opc::{OpcPackage, PackURI};
use litchi_pptx::Package;

const MASTER_XML: &[u8] =
    include_bytes!("../../../test-data/ooxml/pptx/layout-references/master.xml");

#[test]
fn master_layout_relationships_keep_stable_ids() {
    let package = package_with_master_xml();
    let presentation = package.presentation().unwrap();
    let slide = presentation.slides().unwrap().remove(0);
    let master = slide.layout().unwrap().unwrap().master().unwrap();

    let relationship = master
        .part()
        .part()
        .rels()
        .get("rId1")
        .expect("layout relationship");
    assert_eq!(relationship.r_id(), "rId1");
    assert_eq!(
        relationship.target_partname().unwrap().as_str(),
        "/ppt/slideLayouts/slideLayout1.xml"
    );
    assert_eq!(master.layouts().unwrap().len(), 1);
}

fn package_with_master_xml() -> Package {
    let mut builder = litchi_pptx::builder::Builder::new().unwrap();
    builder.presentation().unwrap().add_slide().unwrap();
    let package = builder.build().unwrap();
    let package_bytes = package.to_bytes().unwrap();
    let mut opc =
        OpcPackage::from_bytes(&package_bytes, litchi_opc::SourceLimits::default()).unwrap();
    let part_name = PackURI::new("/ppt/slideMasters/slideMaster1.xml").unwrap();
    opc.get_part_mut(&part_name)
        .unwrap()
        .set_blob(MASTER_XML.to_vec());
    Package::from_opc_package(opc).unwrap()
}

#[test]
fn removing_layout_releases_its_picture_but_keeps_shared_media() {
    use litchi_opc::{BlobPart, TargetMode};
    use litchi_pptx::{
        master_layout::SlideLayoutKind,
        slide::{LayoutId, MasterId},
    };

    let package = Package::new().unwrap();
    let mut edit = package.edit_master_layout().unwrap();
    let master = MasterId(edit.add_slide_master().unwrap().master_id);
    let layout = edit
        .add_slide_layout(master, SlideLayoutKind::Blank, "Remove", &[])
        .unwrap();
    let keep = edit
        .add_slide_layout(master, SlideLayoutKind::Blank, "Keep", &[])
        .unwrap();
    let mut graph = edit.commit().unwrap().package().opc().unwrap().clone();
    let image = |id| PackURI::new(format!("/ppt/media/{id}.png")).unwrap();
    for id in ["private", "shared", "logo", "icon"] {
        graph.add_part(Box::new(BlobPart::new(
            image(id),
            "image/png".into(),
            id.as_bytes().to_vec(),
        )));
        for owner in [&layout.part_name, &keep.part_name] {
            if id != "shared" && owner == &keep.part_name {
                continue;
            }
            graph
                .get_part_mut(owner)
                .unwrap()
                .rels_mut()
                .try_add_relationship(
                    litchi_opc::constants::relationship_type::IMAGE.into(),
                    format!("../media/{id}.png"),
                    id.into(),
                    TargetMode::Internal,
                )
                .unwrap();
        }
    }
    let source = Package::from_opc_package(graph).unwrap();
    let mut edit = source.edit_master_layout().unwrap();
    edit.remove_slide_layout(LayoutId(layout.layout_id))
        .unwrap();
    let commit = edit.commit().unwrap();
    let result = commit.package().opc().unwrap();
    assert!(result.part_metadata(&image("private")).is_none());
    assert_eq!(result.get_part(&image("shared")).unwrap().blob(), b"shared");
    let replay = source.apply_master_layout(commit.patch()).unwrap();
    let revisions = replay.package().opc().unwrap().package_revision()
        - source.opc().unwrap().package_revision();
    // One cleanup of all four detached parts, plus the master change and
    // the relationship and content type manifests.
    assert!(
        revisions <= 5,
        "layout replay revoked the source {revisions} times"
    );
    let undo = commit
        .package()
        .apply_master_layout(&commit.patch().inverse())
        .unwrap();
    assert_eq!(
        undo.package().to_bytes().unwrap(),
        source.to_bytes().unwrap()
    );
}
