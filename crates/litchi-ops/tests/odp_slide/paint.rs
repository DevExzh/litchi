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
