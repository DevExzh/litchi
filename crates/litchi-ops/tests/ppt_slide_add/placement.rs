//! Check the records PowerPoint uses, independently of the get projection.
use super::{File, NewNode, Placement, eager, fixture};
use litchi_ops::{Key, props::wire_entries};
use litchi_ppt::{
    Package,
    odraw::{self, ShapeExt, prop::Id},
};

type Rect = [i32; 4];

fn verify(file: &File, index: usize, master: u32, slots: &[(u16, i32, Rect)], vertical: bool) {
    let pkg = Package::from_bytes(&file.to_bytes().unwrap()).unwrap();
    let ppt = pkg.presentation().unwrap();
    let slide = ppt.slide_at(index).unwrap().unwrap();
    assert_eq!(slide.layout().unwrap().master_id, master);
    let drawing = slide.officeart_drawing().unwrap().unwrap();
    let shapes = drawing
        .shapes()
        .iter()
        .filter(|s| s.placeholder().unwrap().is_some())
        .collect::<Vec<_>>();
    assert_eq!(shapes.len(), slots.len());
    assert_eq!(slide.outline_text_bodies().len(), slots.len());
    for (n, (&(slot, owner, expected), s)) in slots.iter().zip(shapes).enumerate() {
        assert_eq!(s.placeholder().unwrap().unwrap().position, Some(slot));
        assert_eq!(s.props().get_int(Id::ShapeMaster), Some(owner));
        assert_eq!(s.props().get_int(Id::TextFlow), vertical.then_some(1));
        let a = odraw::anchor(s).unwrap().unwrap();
        assert_eq!([a.left(), a.top(), a.right(), a.bottom()], expected);
        let tb = s.textbox().unwrap().data();
        assert_eq!(&tb[..8], &[0, 0, 0x9e, 0xf, 4, 0, 0, 0]);
        assert_eq!(tb[8..], (n as u32).to_le_bytes());
        assert_eq!(
            slide.outline_text_bodies()[n].text_header_instance(),
            n as u16
        );
    }
}

fn slide(layout: &str) -> NewNode<'_> {
    NewNode::wire("slide")
        .prop(Key::wire("layout"), layout)
        .prop(Key::wire("title"), "Head")
        .prop(Key::wire("text"), "Body")
}

#[test]
fn content_fits_the_layout_and_stays_editable() {
    let source = litchi_ops::create(litchi_core::FileFormat::Ppt).unwrap();
    let title = [288, 173, 5472, 893];
    let body = [288, 1008, 5472, 3859];
    let vertical = [4752, 173, 5472, 3859];
    for (layout, head, pos, content) in [
        ("0", [432, 1342, 5328, 2268], 1, [864, 2448, 4896, 3552]),
        ("1", title, 1, body),
        ("8", title, 1, [288, 1008, 2832, 3859]),
        ("9", title, 1, [288, 1008, 5472, 2385]),
        ("10", title, 1, [288, 1008, 2832, 3859]),
        ("11", title, 3, [2928, 1008, 5472, 3859]),
        ("13", title, 3, [288, 2481, 5472, 3859]),
        ("16", title, 1, body),
        ("17", vertical, 1, [288, 173, 4637, 3859]),
        ("18", vertical, 1, [2510, 173, 4637, 3859]),
    ] {
        let file = source.add("/", slide(layout)).unwrap().file;
        let mut slots = vec![(0, 1026, head), (pos, 1027, content)];
        if layout == "8" {
            slots.push((2, 1027, [2928, 1008, 5472, 3859]));
        }
        verify(&file, 0, 0x80000000, &slots, head == vertical);
        let changed = file
            .set("/slide[1]", wire_entries(&["title=New"][..]))
            .unwrap()
            .set("/slide[1]/shape[2]", wire_entries(&["text=Changed"][..]))
            .unwrap();
        assert!(changed.text().unwrap().contains("Changed"));
    }
}

#[test]
fn titles_follow_the_selected_pair_at_any_position() {
    let source = eager(&fixture("govdocs1/ppt/213579.ppt"));
    let count = source.query("slide").unwrap().count();
    for i in [0, 1, 2, count] {
        let added = source
            .add(
                "/",
                slide("titleSlide").at(Placement::Position(litchi_core::Position::new(i))),
            )
            .unwrap();
        verify(
            &added.file,
            i,
            0x80000001,
            &[
                (0, 3076, [432, 1440, 5328, 2160]),
                (1, 3077, [1296, 2592, 5328, 3696]),
            ],
            false,
        );
    }
}
