use litchi_pptx::comments::{Author, Comment, Comments, Conformance, List};

#[test]
fn author_destination_is_checked_before_slide_destinations() {
    let bytes = include_bytes!("../../../test-data/ooxml/pptx/shape-soft-edges.pptx");
    let doc = litchi_pptx::Package::from_bytes(bytes).unwrap();
    let graph = Comments {
        author_part_name: "/ppt/theme/theme2.xml".into(),
        author_relationship_id: "auth".into(),
        authors: vec![Author {
            id: 7,
            name: "Reviewer".into(),
            initials: "R".into(),
            last_index: 1,
            color_index: 2,
        }],
        slides: vec![List {
            slide_part_name: "/ppt/slides/slide1.xml".into(),
            part_name: "/ppt/theme/theme1.xml".into(),
            relationship_id: "comm".into(),
            comments: vec![Comment::new(7, "Test", 10, 20)],
        }],
    };
    for _ in 0..24 {
        let mut edit = doc.edit_comments().unwrap();
        let error = edit.set(&graph, Conformance::Transitional).err().unwrap();
        assert!(error.to_string().contains("theme2.xml"), "{error}");
    }
}
