use litchi_odp::Builder;

#[test]
fn whitespace_only_slide_content_is_publishable() {
    for text in ["\t \t", "\t x", "x \t", " \t ", "\t \r"] {
        let mut builder = Builder::new();
        builder.add_slide(text).unwrap();
        builder.add_slide_with_title(text, "Body").unwrap();
        builder.build().unwrap();
    }
}
