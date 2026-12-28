//! Ambiguous invalid page layouts must give repeatable diagnostics.
use litchi_odp::model::page_layout;

#[test]
fn unsupported_layout_attributes_name_the_smallest_key() {
    let xml = r#"<office:styles xmlns:office="urn:oasis:names:tc:opendocument:xmlns:office:1.0"
        xmlns:style="urn:oasis:names:tc:opendocument:xmlns:style:1.0">
        <style:presentation-page-layout style:name="Title" style:zzz="1" style:aaa="2"/>
    </office:styles>"#;
    for _ in 0..24 {
        let error = page_layout::parse(xml).unwrap_err();
        assert!(error.to_string().contains("Style:aaa"), "{error}");
    }
}
