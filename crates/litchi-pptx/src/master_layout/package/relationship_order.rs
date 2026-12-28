use super::*;

#[test]
fn unlinked_themes_and_duplicate_layout_targets_choose_the_smallest_name() {
    let target = "../slideLayouts/slideLayout1.xml";
    for _ in 0..24 {
        let mut package = OpcPackage::new();
        package.add_part(Box::new(BlobPart::new(
            PackURI::new("/ppt/presentation.xml").unwrap(),
            ct::PML_PRESENTATION_MAIN.to_owned(),
            format!(r#"<p:presentation xmlns:p="{P_NS}"/>"#).into_bytes(),
        )));
        package.relate_to("ppt/presentation.xml", rt::OFFICE_DOCUMENT);
        let mut master = BlobPart::new(
            PackURI::new("/ppt/slideMasters/master.xml").unwrap(),
            ct::PML_SLIDE_MASTER.to_owned(),
            Vec::new(),
        );
        for suffix in ["z", "a"] {
            package.add_part(Box::new(BlobPart::new(
                PackURI::new(format!("/ppt/theme/{suffix}.xml")).unwrap(),
                ct::OFC_THEME.to_owned(),
                Vec::new(),
            )));
            master.rels_mut().add_relationship(
                rt::SLIDE_LAYOUT.into(),
                target.into(),
                suffix.into(),
                false,
            );
        }
        assert_eq!(
            theme_target_for_new_master(&package, "/ppt/slideMasters/")
                .unwrap()
                .0,
            "../theme/a.xml"
        );
        assert_eq!(layout_relationship_id(&master, target), "a");
    }
}
