use super::{blank, modify, parts, replay};

#[test]
fn relationship_names_do_not_collide_with_the_replay_prefix() {
    let file = modify(&blank(), "word/document.xml", |s| {
        s.replace("<w:body>",r#"<w:body><w:p><w:hyperlink r:id="a"><w:r><w:t>A</w:t></w:r></w:hyperlink><w:hyperlink r:id="storya"><w:r><w:t>B</w:t></w:r></w:hyperlink></w:p>"#)
    });
    let file = modify(&file, "word/_rels/document.xml.rels", |s| {
        s.replace("</Relationships>",&format!("{}</Relationships>",["a","storya"].map(|id|format!(r#"<Relationship Id="{id}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink" TargetMode="External" Target="https://example.org/{id}"/>"#)).join("")))
    });
    let copy = replay(&file);
    let rels =
        String::from_utf8(parts(&copy, "word/_rels/document.xml.rels").pop().unwrap()).unwrap();
    assert_eq!(rels.matches("https://example.org/").count(), 2);
    assert_eq!(
        file.dump().unwrap().items().last(),
        copy.dump().unwrap().items().last()
    );
}
