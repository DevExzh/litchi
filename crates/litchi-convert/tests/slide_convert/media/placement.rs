use super::*;

#[test]
fn media_precedes_a_later_shape_and_uses_the_parent_transform() {
    let mut child = audio(3, WAV, None);
    child.xfrm.as_mut().unwrap().x = 200 * 12700;
    child.xfrm.as_mut().unwrap().y = 120 * 12700;
    let mut group = Shape::new(
        2,
        ShapeKind::Group {
            children: vec![child],
            child: (0, 0, 300 * 12700, 200 * 12700),
        },
    );
    group.xfrm = Some(Xfrm {
        x: 100 * 12700,
        y: 200 * 12700,
        cx: 300 * 12700,
        cy: 200 * 12700,
        ..Default::default()
    });
    let mut other = Shape::new(4, ShapeKind::Shape { text_box: true });
    other.xfrm = group.xfrm;
    other.text = Some(authoring::TextBody::plain("Above"));
    let ppt = convert_ok(&authored(vec![group, other]), FileFormat::Ppt, "group");
    let back = convert_ok(&ppt.output, FileFormat::Pptx, "placement");
    let xml = slide_xml(&back.output, 1);
    assert!(xml.contains(r#"<a:off x="3810000" y="4064000"/>"#), "{xml}");
    assert!(xml.find("<a:audioFile").unwrap() < xml.find("Above").unwrap());
}
