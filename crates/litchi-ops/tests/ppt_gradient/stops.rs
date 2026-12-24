//! Opacity edits preserve the complete OfficeArt stop array.
use super::{File, RECT, SHADE, gradient, wire_entries};
use litchi_ops::{
    BatchMode, ItemResult,
    batch::{self, Options, Unsupported},
};

fn three_stops() -> File {
    // Replace the rectangle's 60-byte property table in place. Five
    // descriptors and three MSOSHADECOLOR elements occupy the same space.
    let mut bytes = include_bytes!("../../../../test-data/ole/ppt/text_shapes.ppt").to_vec();
    let header = [
        0xa3, 0, 11, 240, 60, 0, 0, 0, 127, 0, 0, 0, 4, 0, 128, 0, 164, 118, 92, 1,
    ];
    let at = bytes
        .windows(header.len())
        .position(|w| w == header)
        .unwrap();
    bytes[at] = 0x53;
    let mut body = Vec::new();
    for (id, n) in [
        (0x180u16, 7u32),
        (0x181, 255),
        (0x183, 0xff0000),
        (0xc197, 30),
        (0x1bf, 0x100010),
    ] {
        body.extend(id.to_le_bytes());
        body.extend(n.to_le_bytes());
    }
    body.extend([3, 0, 3, 0, 8, 0]);
    for n in [255u32, 0, 0xff00, 32768, 0xff0000, 65536] {
        body.extend(n.to_le_bytes());
    }
    bytes[at + 8..at + 68].copy_from_slice(&body);
    litchi_ops::open_bytes(bytes).unwrap()
}

fn stops(file: &File, percent: &str) -> Vec<u8> {
    assert_eq!(
        gradient(file, RECT).as_deref(),
        Some("linear;0000FF;00FF00;FF0000;90")
    );
    let node = file.get(RECT).unwrap();
    assert!(
        node.view()
            .format()
            .unwrap()
            .any(|p| p.key() == "opacity" && p.value().to_string() == percent)
    );
    let id = node.as_ppt().unwrap().shape().unwrap().id();
    let pkg = litchi_ppt::Package::from_bytes(&file.to_bytes().unwrap()).unwrap();
    let reader = pkg.presentation().unwrap();
    let slide = reader.slide_at(0).unwrap().unwrap();
    let drawing = slide.officeart_drawing().unwrap().unwrap();
    let props = drawing
        .shapes()
        .iter()
        .find(|shape| shape.id() == id)
        .unwrap()
        .props();
    let list = props.gradient_stops().unwrap().unwrap();
    assert_eq!(list.len(), 3);
    list.payload().to_vec()
}

#[test]
fn opacity_is_independent_of_color_stops() {
    let file = three_stops();
    let original = file.to_bytes().unwrap();
    let colors = stops(&file, "100%");
    assert!(
        file.set(RECT, wire_entries(&["opacity=100%"][..]))
            .unwrap()
            .to_bytes()
            .unwrap()
            == original
    );
    let replaced = file.set(RECT, wire_entries(&[SHADE][..])).unwrap();
    assert_eq!(
        gradient(&replaced, RECT).as_deref(),
        Some("linear;F01852;041BD3;45")
    );
    for fields in [["opacity=50%", "name=Tint"], ["name=Tint", "opacity=50%"]] {
        let change = file
            .edit(|edit| edit.set(RECT, wire_entries(&fields[..])))
            .unwrap();
        let after = change.file();
        assert_eq!(stops(after, "50%"), colors);
        assert_eq!(
            after.get(RECT).unwrap().as_ppt().unwrap().shape_name(),
            Some("Tint")
        );
        assert!(
            after
                .set(RECT, wire_entries(&fields[..]))
                .unwrap()
                .to_bytes()
                .unwrap()
                == after.to_bytes().unwrap()
        );
        assert!(
            change
                .patch()
                .inverse()
                .apply(after)
                .unwrap()
                .to_bytes()
                .unwrap()
                == original
        );
    }
}

#[test]
fn warning_mode_skips_only_the_unrepresentable_gradient() {
    let file = three_stops();
    let colors = stops(&file, "100%");
    let items = batch::from_bytes(
        br#"[{"command":"set","path":"/slide[1]/shape[3]",
           "props":{"GrADient":"radial:112233-445566","OPACITY":"50%"}}]"#,
        &batch::SourceLimits::default(),
    )
    .unwrap();
    for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
        let edit = file
            .batch_with(
                &items,
                &Options::new().mode(mode).unsupported(Unsupported::Warn),
            )
            .unwrap();
        let ItemResult::Applied(applied) = &edit.value()[0] else {
            panic!("opacity edit should have succeeded")
        };
        assert_eq!(applied.warnings.len(), 1);
        assert_eq!(applied.warnings[0].property_wire(), Some("GrADient"));
        assert_eq!(stops(edit.file(), "50%"), colors);
    }
}
