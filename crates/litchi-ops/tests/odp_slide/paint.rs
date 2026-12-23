//! Impress duplicates area paint in the shape's paragraph style.
use super::{FLAT, check, presentations, xml};
use litchi_ops::{Key, props};

const A: &str = "/slide[1]/shape[1]";
const B: &str = "/slide[1]/shape[2]";

#[test]
fn repair_each_copy_and_keep_the_other_shape_and_paragraph_intact() {
    for prefix in ["ext", "style"] {
        let paint = format!(
            r##"<{prefix}:graphic-properties d:fill="solid" d:fill-color="#abcdef" d:opacity="65.0%" d:stroke="none"/>"##
        );
        let source = FLAT
            .replace("office:version", r#"xmlns:ext="urn:org:documentfoundation:names:experimental:office:xmlns:loext:1.0" office:version"#)
            .replace("</office:automatic-styles>", &format!(r##"
            <style:style style:name="g" style:family="graphic"><style:graphic-properties d:fill="none" d:opacity="50%" d:stroke="solid" svg:stroke-color="#123456"/></style:style>
            <style:style style:name="para" style:family="paragraph">{paint}<style:paragraph-properties fo:text-align="center"/></style:style>
            </office:automatic-styles>"##))
            .replace(r#"<d:frame p:class="title">"#, r#"<d:rect d:style-name="g" d:text-style-name="para"/><d:frame d:style-name="g" d:text-style-name="para">"#);
        for file in presentations(&source) {
            check(&file, A, "fill", "#ABCDEF");
            check(&file, A, "opacity", "0.65");
            check(&file, A, "line", "#123456");
            for color in ["#ABCDEF", "#123456", "none"] {
                let edit = file
                    .edit(|tx| {
                        tx.set(
                            A,
                            props! {Key::wire("fill")=>color, Key::wire("opacity")=>0.5},
                        )?;
                        Ok(())
                    })
                    .unwrap();
                let next = edit.file();
                check(next, A, "fill", color);
                check(next, A, "opacity", "0.5");
                check(next, B, "fill", "#ABCDEF");
                check(next, B, "opacity", "0.65");
                let content = xml(next);
                assert!(content.contains(&paint));
                assert_eq!(
                    content.matches("d:opacity=\"50%\"").count(),
                    if color == "none" { 2 } else { 3 }
                );
                assert_eq!(content.matches("fo:text-align=\"center\"").count(), 2);
                let again = next
                    .set(
                        A,
                        props! {Key::wire("opacity")=>0.5, Key::wire("fill")=>color},
                    )
                    .unwrap();
                assert_eq!(again.to_bytes().unwrap(), next.to_bytes().unwrap());
                assert_eq!(
                    file.to_bytes().unwrap(),
                    edit.patch()
                        .inverse()
                        .apply(next)
                        .unwrap()
                        .to_bytes()
                        .unwrap()
                );
            }
        }
    }
}

#[test]
fn paragraph_paint_respects_local_extension_bindings() {
    let source = FLAT
        .replace("office:version", r#"xmlns:ext="urn:org:documentfoundation:names:experimental:office:xmlns:loext:1.0" office:version"#)
        .replace("</office:automatic-styles>", r##"
          <style:style style:name="g" style:family="graphic"><style:graphic-properties d:fill="none"/></style:style>
          <style:style style:name="a" style:family="paragraph"><local:graphic-properties xmlns:local="urn:org:documentfoundation:names:experimental:office:xmlns:loext:1.0" d:fill="solid" d:fill-color="#aabbcc"/></style:style>
          <style:style style:name="b" style:family="paragraph"><ext:graphic-properties xmlns:ext="urn:foreign" d:fill="solid" d:fill-color="#ff0000"/></style:style>
          </office:automatic-styles>"##)
        .replace(r#"<d:frame p:class="title">"#, r#"<d:rect d:text-style-name="a"/><d:frame d:style-name="g" d:text-style-name="b">"#);
    for file in presentations(&source) {
        check(&file, A, "fill", "#AABBCC");
        check(&file, B, "fill", "none");
        let same = file.set(A, props! {Key::wire("fill")=>"#AABBCC"}).unwrap();
        assert_eq!(file.to_bytes().unwrap(), same.to_bytes().unwrap());
        let changed = file.set(A, props! {Key::wire("fill")=>"334455"}).unwrap();
        check(&changed, A, "fill", "#334455");
        check(&changed, B, "fill", "none");
        assert!(
            xml(&changed)
                .contains(r##"xmlns:ext="urn:foreign" d:fill="solid" d:fill-color="#ff0000""##)
        );
    }
}

#[test]
fn scalar_opacity_replaces_transparency_gradients_on_both_styles() {
    let source = FLAT
        .replace("</office:automatic-styles>", r#"
          <style:style style:name="g" style:family="graphic"><style:graphic-properties d:opacity="100%" d:opacity-name="fade"/></style:style>
          <style:style style:name="p" style:family="paragraph"><style:graphic-properties d:opacity-name="fade"/></style:style>
          </office:automatic-styles>"#)
        .replace(r#"<d:frame p:class="title">"#, r#"<d:rect d:style-name="g" d:text-style-name="p"/><d:frame d:style-name="g" d:text-style-name="p">"#);
    for file in presentations(&source) {
        let next = file.set(A, props! {Key::wire("opacity")=>1.0}).unwrap();
        let content = xml(&next);
        assert_eq!(content.matches("d:opacity-name=").count(), 2);
        assert_eq!(content.matches("d:opacity=").count(), 2);
        assert!(content.contains(r#"<d:frame d:style-name="g" d:text-style-name="p">"#));
        let again = next.set(A, props! {Key::wire("opacity")=>1.0}).unwrap();
        assert_eq!(next.to_bytes().unwrap(), again.to_bytes().unwrap());
    }
}
