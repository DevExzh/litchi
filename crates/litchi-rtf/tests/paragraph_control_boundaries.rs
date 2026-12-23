use litchi_rtf::{Paragraph, raw::Tree, read::OpenOptions};

#[test]
fn the_paragraph_mark_keeps_its_original_properties() {
    for words in [
        r"\s1",
        r"\rtlpar",
        r"\ltrpar",
        r"\tx700",
        r"\tqr\tldot\tx850",
        r"\tb600",
        r"\brdrt\brdrs\brdrw10",
        r"\box\brdrdb",
        r"\ls1",
        r"\ilvl2",
        r"\outlinelevel2",
        r"\hyphpar1",
        r"\nowwrap",
        r"\absw450",
        r"\noline",
        r"\notabind",
        r"\pararsid123",
    ] {
        let source =
            format!(r"{{\rtf1{{\stylesheet{{\s1 Heading;}}}}\pard first\par {words} second\par}}");
        let tree = Tree::parse(&source, OpenOptions::default()).unwrap();
        let mark = tree
            .blocks()
            .iter()
            .find(|block| block.text.contains('\n'))
            .unwrap();
        let second = tree
            .blocks()
            .iter()
            .find(|block| block.text.contains("second"))
            .unwrap();
        assert_eq!(mark.paragraph, Paragraph::default(), "{words}");
        assert_ne!(second.paragraph, Paragraph::default(), "{words}");
    }
}

#[test]
fn trailing_revision_metadata_applies_to_the_current_paragraph_only() {
    let tree = Tree::parse(
        r"{\rtf1\pard first\par second\pararsid45\par}",
        OpenOptions::default(),
    )
    .unwrap();
    let mark = tree
        .blocks()
        .iter()
        .find(|b| b.text.contains('\n'))
        .unwrap();
    let text = tree
        .blocks()
        .iter()
        .find(|b| b.text.contains("second"))
        .unwrap();
    assert_eq!(mark.paragraph.paragraph_rsid, None);
    assert_eq!(text.paragraph.paragraph_rsid, Some(45));
}

#[test]
fn repeating_the_current_style_does_not_allocate_extra_mark_blocks() {
    let parse = |s| Tree::parse(s, OpenOptions::default()).unwrap();
    let repeated = parse(r"{\rtf1\s1 one\par\s1 two\par\s2 three\par}");
    let inherited = parse(r"{\rtf1\s1 one\par two\par\s2 three\par}");
    assert_eq!(repeated.blocks().len(), inherited.blocks().len());
    for (actual, expected) in repeated.blocks().iter().zip(inherited.blocks()) {
        assert_eq!(actual.text, expected.text);
        assert_eq!(actual.paragraph, expected.paragraph);
    }
}
