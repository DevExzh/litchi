use super::Tree;

thread_local! {
 pub(super) static VISITS:std::cell::Cell<usize>=const{std::cell::Cell::new(0)};
}

#[test]
fn repeated_reads_do_not_walk_a_chain_twice() {
    for cyclic in [true, false] {
        let root = r#"xmlns:office="urn:oasis:names:tc:opendocument:xmlns:office:1.0" xmlns:style="urn:oasis:names:tc:opendocument:xmlns:style:1.0" xmlns:fo="urn:oasis:names:tc:opendocument:xmlns:xsl-fo-compatible:1.0""#;
        let content = format!(
            r#"<office:document-content {root}><office:body><office:text/></office:body></office:document-content>"#
        );
        let mut styles = format!(r#"<office:document-styles {root}><office:styles>"#);
        for i in 0..4000 {
            use std::fmt::Write;
            let parent = if i == 0 {
                if cyclic {
                    "S1".to_owned()
                } else {
                    String::new()
                }
            } else {
                format!("S{}", i - 1)
            };
            let prop = match i {
                0 => r#"<style:text-properties fo:font-weight="bold"/>"#,
                1 => r#"<style:text-properties fo:font-style="italic"/>"#,
                _ => "",
            };
            write!(styles,r#"<style:style style:name="S{i}" style:family="paragraph" style:parent-style-name="{parent}">{prop}</style:style>"#).unwrap();
        }
        styles.push_str("</office:styles></office:document-styles>");
        let tree = Tree::build(&content, Some(&styles)).unwrap();
        let b = tree.view(&content, Some(&styles));
        VISITS.set(0);
        if cyclic {
            let head = b.common_style("S0").unwrap().inherited_text_properties();
            assert_eq!(head.italic(), Some(true));
            assert!(
                VISITS.get() <= 2,
                "two-style cycle visited {} times",
                VISITS.get()
            );
        }
        for id in ["S3999", "S2000", "S1", "S3999"] {
            let style = b.common_style(id).unwrap();
            assert_eq!(style.inherited_text_properties().bold(), Some(true));
            assert_eq!(style.inherited_paragraph_properties().align(), None);
        }
        assert!(VISITS.get() <= 4000, "{} visits", VISITS.get());
    }
}
