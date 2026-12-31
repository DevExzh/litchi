//! Native slide layouts, inherited shapes and master identities.
use litchi_core::Position;
use litchi_ppt::{Package, writer::spec::SlideLayoutType as Layout};
const MASTERS: &[u8] =
    include_bytes!("../../../test-data/poi/test-data/slideshow/slide_master.ppt");
const SHAPES: &[u8] = include_bytes!("../../../test-data/ole/ppt/text_shapes.ppt");

#[test]
fn master_rebinding_tracks_the_persisted_slide_and_remaps_inherited_shapes() {
    let source = Package::from_bytes(MASTERS).unwrap();
    let reader = source.presentation().unwrap();
    let masters = reader.masters().unwrap();
    let id = masters.main()[1].identity().master_id();
    assert_eq!(masters.title()[0].based_on().master_id(), id);
    assert!(!masters.main()[0].text_styles().unwrap().is_empty());
    let mut edit = source.edit().unwrap();
    edit.move_slide(Position::new(0), Position::new(1)).unwrap();
    edit.set_slide_layout(Position::new(1), None, Some(id))
        .unwrap();
    let commit = edit.commit().unwrap();
    let result = Package::from_bytes(commit.patch().after()).unwrap();
    let reader = result.presentation().unwrap();
    let slide = reader.slide_at(1).unwrap().unwrap();
    assert_eq!(slide.slide_id(), 257);
    assert_eq!(slide.layout().unwrap().master_id, id);
    let drawing = &slide
        .record()
        .find_child(litchi_ppt::RecordType::PPDrawing)
        .unwrap()
        .data;
    for (old, new) in [(8194u32, 14338u32), (8195, 14339)] {
        assert!(
            drawing
                .windows(6)
                .any(|w| w[..2] == [1, 3] && w[2..] == new.to_le_bytes())
        );
        assert!(
            !drawing
                .windows(6)
                .any(|w| w[..2] == [1, 3] && w[2..] == old.to_le_bytes())
        );
    }
    assert_eq!(
        result
            .apply(&commit.patch().inverse())
            .unwrap()
            .patch()
            .after(),
        MASTERS
    );
}

#[test]
fn layout_keeps_the_title_when_its_slot_is_removed_and_refuses_unknown_masters() {
    let source = Package::from_bytes(SHAPES).unwrap();
    let pos = Position::new(0);
    let mut edit = source.edit().unwrap();
    edit.set_slide_layout(pos, Some(Layout::TitleOnly), None)
        .unwrap();
    assert!(edit.set_slide_layout(pos, None, Some(0x8000_4444)).is_err());
    assert_eq!(edit.commit().unwrap().patch().after(), SHAPES);

    let mut edit = source.edit().unwrap();
    edit.set_slide_layout(pos, Some(Layout::Blank), None)
        .unwrap();
    let blank = edit.commit().unwrap();
    let reader = blank.package().presentation().unwrap();
    let page = reader.slide_at(0).unwrap().unwrap();
    let original = source.presentation().unwrap();
    let old = original.slide_at(0).unwrap().unwrap();
    assert_eq!(page.layout().unwrap().geometry, Layout::Blank);
    let mut expected = old.placeholder_atoms().unwrap();
    expected[0].placeholder.position = -1;
    assert_eq!(page.placeholder_atoms().unwrap(), expected);
    assert_eq!(page.text().unwrap(), old.text().unwrap());
    assert_eq!(
        blank
            .package()
            .apply(&blank.patch().inverse())
            .unwrap()
            .patch()
            .after(),
        SHAPES
    );

    let mut edit = source.edit().unwrap();
    edit.set_slide_layout(pos, Some(Layout::TitleBody), None)
        .unwrap();
    let result = edit.commit().unwrap().into_package();
    let reader = result.presentation().unwrap();
    let slide = reader.slide_at(0).unwrap().unwrap();
    let layout = slide.layout().unwrap();
    assert_eq!(layout.geometry, Layout::TitleBody);
    assert_eq!(layout.placeholders, [13, 14, 0, 0, 0, 0, 0, 0]);
    assert_eq!(slide.placeholder_atoms().unwrap().len(), 1);
    let mut edit = result.edit().unwrap();
    edit.set_slide_layout(pos, Some(Layout::TitleBody), Some(layout.master_id))
        .unwrap();
    assert!(edit.commit().unwrap().patch().is_noop());
}
