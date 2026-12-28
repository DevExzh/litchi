//! Order-sensitive decisions in source-backed slide copy plans.
use super::*;

#[test]
fn source_copy_plan_uses_stable_relationship_order() {
    let bytes = include_bytes!(
        "../../../../../test-data/microsoft-office/powerpoint/powerpoint-visual-objects.pptx"
    );
    let destination = SourceBackedPresentationEditor::from_read_at(Arc::new(
        litchi_core::OwnedSource::new(bytes.to_vec()),
    ))
    .unwrap();
    let mut expected = None;
    for _ in 0..16 {
        let source = SourceBackedPresentation::from_reader(bytes.as_slice()).unwrap();
        let plan = destination.plan_cross_slide_copy(&source, 1, 1, 0).unwrap();
        if let Some(previous) = expected.replace(plan.touched_digest) {
            assert_eq!(plan.touched_digest, previous);
        }
    }
}

#[test]
fn source_copy_invalid_edges_do_not_compete_with_duplicates() {
    for _ in 0..24 {
        let mut links = Relationships::new("/ppt/slideMasters".into());
        for id in ["z", "a", "b"] {
            links.add_relationship(
                rt::THEME.into(),
                "../theme/theme1.xml".into(),
                id.into(),
                id == "a",
            );
        }
        let expected =
            Error::slide_copy_refused(SlideCopyRefusal::UnsupportedRelationship).to_string();
        assert_eq!(
            single_theme_relationship(&links, Dialect::Transitional, None)
                .unwrap_err()
                .to_string(),
            expected
        );
        assert_eq!(
            single_relationship(
                &links,
                Dialect::Transitional,
                rt::THEME,
                STRICT_THEME_REL,
                "theme",
                None
            )
            .unwrap_err()
            .to_string(),
            expected
        );
    }
}
