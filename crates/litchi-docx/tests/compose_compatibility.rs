use litchi_docx::compose::{Document, Picture};
#[test]
fn composition_literals_remain_exhaustive() {
    let _p = Picture {
        image: 0,
        width: 914400,
        height: 914400,
        floating: None,
        description: Some("Pear".into()),
        props: Default::default(),
    };
    let Document {
        metadata: _,
        defaults: _,
        styles: _,
        numbering: _,
        body: _,
        sections: _,
        footnotes: _,
        endnotes: _,
        comments: _,
        images: _,
        settings: _,
        vba_project: _,
        custom_props: _,
    } = Document::default();
}
